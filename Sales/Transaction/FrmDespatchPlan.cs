using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.OleDb;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using System.Configuration;
using System.Reflection;
using System.Resources;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmDespatchPlan : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtInsert = new DataTable();
        DataSet dt=new DataSet();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        DataRow DRow1;
        int IncNo;
        String UplodeFile = "";
        string FileExtension = "";
        SaveFileDialog sfd = new SaveFileDialog();
        String StrAction, ErrorResult;
        Double FIStk = 0.00;
        Double WIPStk = 0.00;
        Double SCStk = 0.00;

        DataTable planDT;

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

        public FrmDespatchPlan()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            int currenrow = GrdPlan.Row;
            GrdPlan[currenrow, 11] = Color.Blue;
        }

        private void FrmDespatchPlan_Load(object sender, EventArgs e)
        {
            try
            {
                TxtPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                SW.SWRowHeaderNocomp(GrdType); SW.SWRowHeaderNocomp(GrdPlan);
                SW.SWGridColor(GrdPack);
                SW.SWRowHeaderNo(GrdPack);
                SW.SetFunctionalrights("Marketing", "Despatch Plan");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtCustCode.Focus();
                SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP4);
               // WaterMark();
                new FormBorderizer(this.Controls);
                
                //CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                if (MdlAuto.CompanyName == "Sri Ganeshraam Enterprises")
                {
                    BtnAutoGen.Visible = true;
                    TxtFilePath1.Visible = true;
                }
                else
                {
                    BtnAutoGen.Visible = false;
                    TxtFilePath1.Visible = false;
                }
                //FillGrid("FillGrid1");
                TxtPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                DtData1.Columns.Add(new DataColumn("PlanNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SchNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PONo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("NoPack", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Pack", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Qty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData1.Columns.Add(new DataColumn("PoLineNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
                int currenrow = GrdPlan.Row;
                GrdPlan.Cols[10].Editor = this.textBox1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void Digit()
        {
            if (TxtFindPartNo.Text == "") TxtFindPartNo.Text = "";
        }

        private void FrmDespatchPlan_KeyPress(object sender, KeyPressEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDespatchPlan_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Despatch Plan");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        protected void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                IncNo = SW.SWGetMaxCode("Tbl_DespatchPlanHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtPlanNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtPlanDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }

        public void ChangeRecord(String StrAction)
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

        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            String com = TxtLocationCode.Text+TxtPlanNo.Text + "/" + TxtAccYear.Text;            
            if (StrAction == "Update")
            {
                com = TxtLocationCode.Text + TxtPlanNo.Text + "/" + TxtAccYear.Text;
            }

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PlanNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ScheduleNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ScheduleDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("WoNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("WoDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerOrderNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerOrderDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("ScheduleQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("PlanQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("FinishedQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("WIPQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("SCQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("DeliveryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("PoLineNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Urgent", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdPlan.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                if (Convert.ToDouble(GrdPlan[i + 1, 11]) > 0)
                {
                    DRow["PlanNo"] = Convert.ToString(com);
                    DRow["ScheduleNo"] = Convert.ToString(GrdPlan[i + 1, 1]);
                    DRow["ScheduleDate"] = Convert.ToString(GrdPlan[i + 1, 2]);
                    DRow["WoNo"] = Convert.ToString(GrdPlan[i + 1, 3]);
                    DRow["Wodate"] = Convert.ToString(GrdPlan[i + 1, 4]);
                    DRow["CustomerOrderNo"] = Convert.ToString(GrdPlan[i + 1, 5]);
                    DRow["CustomerOrderDate"] = Convert.ToString(GrdPlan[i + 1, 6]);
                    DRow["PartNo"] = Convert.ToString(GrdPlan[i + 1, 7]);
                    DRow["PartName"] = Convert.ToString(GrdPlan[i + 1, 8]);
                   
                        DRow["ScheduleQuantity"] = Convert.ToString(GrdPlan[i + 1, 10]);
                   
                    DRow["PlanQuantity"] = Convert.ToString(GrdPlan[i + 1, 11]);
                    DRow["FinishedQuantity"] = Convert.ToString(GrdPlan[i + 1, 13]);
                    DRow["WIPQuantity"] = Convert.ToString(GrdPlan[i + 1, 14]);
                    DRow["SCQuantity"] = Convert.ToString(GrdPlan[i + 1, 15]);
                    DRow["DeliveryDate"] = Convert.ToString(GrdPlan[i + 1, 16]);
                    DRow["PoLineNo"] = Convert.ToString(GrdPlan[i + 1, 17]);
                    if (Convert.ToBoolean(GrdPlan[i + 1, 18]) == true)
                    {
                        DRow["Urgent"] = "1";
                    }
                    else
                    {
                        DRow["Urgent"] = "0";
                    }
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }

            String Semi = "0";
            if (ChkSemiFinished.Checked == true)
            {
                Semi = "1";
            }
            else
            {
                Semi = "0";
            }
            DtAllocate1 = DtData1;

            DtInsert = BL.DespatchPlan(com.ToString(), TxtPlanDate.Text, TxtPlanNo.Text, TxtAccYear.Text, TxtCustCode.Text, TxtCustName.Text,
            TxtFromDate.Text, TxtToDate.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            Type, DtAllocate, DtAllocate1,TxtLocationCode.Text,Semi);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData1.Rows.Clear();
                DtData.Rows.Clear();
                GrdPack.Rows.Clear();
                GrdPlan.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Despatch Plan");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("FillGrid");
                SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                TxtPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                GrdPlan.Rows.Count = 2;
                TxtCustCode.Focus();
                int currenrow = GrdPlan.Row;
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
                    case "Location":
                        SW.SWComSearch("MarketingCallsearch", "LocationMaster", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "WoNo":
                        String Semi = "0";
                        if (ChkSemiFinished.Checked == true)
                        {
                            Semi = "1";
                        }
                        else
                        {
                            Semi = "0";
                        }
                        SW.SWComSearch("MarketingCallsearch", "DespatchPlanWoNo", "WoNo", TxtLocationCode.Text, TxtCustCode.Text, TxtItemCode.Text, Semi, "", "", "", "", "");
                        break;
                    case "Schedule":
                        SW.SWComSearch("MarketingCallsearch", "DespatchPlanSchedule", "Schedule", TxtLocationCode.Text, TxtCustCode.Text, TxtFromDate.Text, TxtToDate.Text, "", "", "", "", "");
                        break;
                    case "Customer":
                        SW.SWComSearch("MarketingCallsearch", "DESPATCHCUST", "Customer", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
                        break;
                    case "Filter1":
                        SW.SWComSearch("MarketingCallsearch", "DESPATCHFILTER1", "Filter1", MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                        break;
                    case "Filter2":
                        SW.SWComSearch("MarketingCallsearch", "DESPATCHFILTER2", "Filter2", MdlAuto.StrAccYear, TxtSPlan.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                        break;
                    case "Item":
                        SW.SWComSearch("MarketingCallsearch", "DESPATCHITEM", "Item", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Plan":
                    TxtSPlan.Text = FrmViewNew.listvar;
                    break;
                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    break;
                case "Customer":
                    TxtCustCode.Text = FrmViewNew.listvar;
                    TxtCustName.Text = FrmViewNew.ListSubVar;
                    GrdPlan.Rows.Count = 2;
                    TxtFromDate.Focus();
                    break;
                case "Item":
                    TxtItemCode.Text = FrmViewNew.listvar;             
                    break;
                case "Filter1":
                    TxtSPlan.Text = FrmViewNew.listvar;
                    TxtSPlan.ForeColor = Color.Black;
                    break;
                case "Filter2":
                    TxtSCustCode.Text = FrmViewNew.listvar;
                    TxtSCustCode.ForeColor = Color.Black;
                    break;
                case "WoNo":
                   // if (ChkSemiFinished.Checked == false)
                    {
                        if (SW.SWFlexGridCheckReaptedTwo(GrdPlan, FrmViewNew.listvar, FrmViewNew.ListSubVar1, 3, 7))
                        {
                            int RowCount = GrdPlan.Rows.Count;
                            GrdPlan[RowCount - 1, 3] = FrmViewNew.listvar;
                            GrdPlan[RowCount - 1, 4] = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                            GrdPlan[RowCount - 1, 7] = FrmViewNew.ListSubVar1;
                            GrdPlan[RowCount - 1, 5] = SW.SWGet_Name("CustPoNo", "tbl_CustPo1hd", "WoNo", FrmViewNew.listvar);
                            GrdPlan[RowCount - 1, 6] = SW.SWGet_Name("CustPoDate", "tbl_CustPo1hd", "WoNo", FrmViewNew.listvar);
                            GrdPlan[RowCount - 1, 8] = FrmViewNew.ListSubVar2;
                            GrdPlan[RowCount - 1, 9] = FrmViewNew.ListSubVar3;
                            GrdPlan[RowCount - 1, 10] = FrmViewNew.ListSubVar4;
                            GrdPlan[RowCount - 1, 17] = FrmViewNew.ListSubVar5;
                        }
                        else
                        {
                            MessageBox.Show("Wo No & Part No Already Exists", SW.strCompanyName);
                        }
                    }
                    //else
                    //{
                    //    if (SW.SWFlexGridCheckReapted(GrdPlan, FrmViewNew.listvar, 3))
                    //    {
                    //        int RowCount = GrdPlan.Rows.Count;
                    //        DataTable Dt = new DataTable();
                    //        Dt = BL.DeleteDespatchPlan(FrmViewNew.ListSubVar1, "SemiItem", "", "", "", "", "", "");
                    //        if (Dt.Rows.Count > 0)
                    //        {
                    //            for (int i = 0; i < Dt.Rows.Count; i++)
                    //            {
                    //                GrdPlan.Rows.Add();
                    //                GrdPlan[RowCount - 1 + i, 3] = FrmViewNew.listvar;
                    //                GrdPlan[RowCount - 1 + i, 4] = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    //                GrdPlan[RowCount - 1 + i, 7] = Dt.Rows[i]["RetItemCode"].ToString();
                    //                GrdPlan[RowCount - 1 + i, 8] = Dt.Rows[i]["RetItemName"].ToString();
                    //                GrdPlan[RowCount - 1 + i, 5] = SW.SWGet_Name("CustPoNo", "tbl_CustPo1hd", "WoNo", FrmViewNew.listvar);
                    //                GrdPlan[RowCount - 1 + i, 6] = Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "tbl_CustPo1hd", "WoNo", FrmViewNew.listvar)).ToString("dd/MM/yyyy");
                    //                GrdPlan[RowCount - 1 + i, 9] = FrmViewNew.ListSubVar3;
                    //                GrdPlan[RowCount - 1 + i, 10] = Dt.Rows[i]["Quantity"].ToString();
                    //            }
                    //        }
                    //        SW.SWRowHeaderNoComp(GrdPlan);
                    //        //GrdPlan[RowCount - 1, 3] = FrmViewNew.listvar;
                    //        //GrdPlan[RowCount - 1, 4] = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    //        //GrdPlan[RowCount - 1, 7] = FrmViewNew.ListSubVar1;
                    //        //GrdPlan[RowCount - 1, 5] = SW.SWGet_Name("CustPoNo", "tbl_CustPo1hd", "WoNo", FrmViewNew.listvar);
                    //        //GrdPlan[RowCount - 1, 6] = SW.SWGet_Name("CustPoDate", "tbl_CustPo1hd", "WoNo", FrmViewNew.listvar);
                    //        //GrdPlan[RowCount - 1, 8] = FrmViewNew.ListSubVar2;
                    //        //GrdPlan[RowCount - 1, 9] = FrmViewNew.ListSubVar3;
                    //        //GrdPlan[RowCount - 1, 10] = FrmViewNew.ListSubVar4;
                    //    }
                    //    else
                    //    {
                    //        MessageBox.Show("Wo No  Already Exists", SW.strCompanyName);
                    //    }
                   // }
                   break;
                case "Schedule":
                  
                           int RowCount232 = GrdPlan.Rows.Count;
                           GrdPlan[RowCount232 - 1, 1] = FrmViewNew.listvar;
                           GrdPlan[RowCount232 - 1, 2] = FrmViewNew.ListSubVar;
                           GrdPlan[RowCount232 - 1, 3] = FrmViewNew.ListSubVar1;
                           GrdPlan[RowCount232 - 1, 4] = Convert.ToDateTime(FrmViewNew.ListSubVar2).ToString("dd/MM/yyyy");

                           GrdPlan[RowCount232 - 1, 5] = FrmViewNew.ListSubVar3;
                           GrdPlan[RowCount232 - 1, 6] = FrmViewNew.ListSubVar4;
                           GrdPlan[RowCount232 - 1, 7] = FrmViewNew.ListSubVar5;
                           GrdPlan[RowCount232 - 1, 8] = SW.SWGet_Name("ItemName", "Tbl_itemhd", "ItemCode", FrmViewNew.ListSubVar5);
                           GrdPlan[RowCount232 - 1, 9] = FrmViewNew.ListSubVar7;
                           GrdPlan[RowCount232 - 1, 10] = FrmViewNew.ListSubVar6;
                           GrdPlan[RowCount232 - 1, 17] = "";
                           DataSet DS2 = new DataSet();
                                    DataTable Found = new DataTable();
                           DS2 = BL.selectDespatchPlan("", "FinalStock", "", TxtLocationCode.Text, "", "", "", ""); ///
                           if (DS2.Tables[0].Rows.Count > 0)
                           {
                               var Results = from row in DS2.Tables[0].AsEnumerable()
                                             where ((row.Field<string>("Itemcode") == FrmViewNew.ListSubVar5.ToString()))
                                             select row;
                               Found.Rows.Clear();
                               if (Results.Any())
                               {
                                   Found = Results.CopyToDataTable();
                               }

                               if (Found.Rows.Count > 0)
                               {
                                   GrdPlan[RowCount232 - 1, 13] = Found.Rows[0]["Qty"];
                               }
                           } 
                      
              
                   
                   break;
            }
        }

        public void DisplayHeaderTable(String PlanNo)
        {
            DataSet DS = new DataSet();
            DS = BL.selectDespatchPlan(PlanNo, "SelectHd","","","","","","");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["PlanDate"]) == "")
                {
                    TxtPlanDate.Text = "";
                }
                else
                {
                    TxtPlanDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["PlanDate"]).ToString("dd/MM/yyyy"));
                }
                TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                if (Convert.ToString(DS.Tables[0].Rows[0]["FromDate"]) == "")
                {
                    TxtFromDate.Text = "";
                }
                else
                {
                    TxtFromDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["FromDate"]).ToString("dd/MM/yyyy"));
                }
                if (Convert.ToString(DS.Tables[0].Rows[0]["ToDate"]) == "")
                {
                    TxtToDate.Text = "";
                }
                else
                {
                    TxtToDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ToDate"]).ToString("dd/MM/yyyy"));
                }
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                if (DS.Tables[0].Rows[0]["SemiFinished"].ToString() == "1")
                {
                    ChkSemiFinished.Checked = true;
                }
                else
                {
                    ChkSemiFinished.Checked = false;
                }
            }
        }

        public void DisplayDtTable(String PlanNo)
        {
            DataSet DS = new DataSet();
            DS = BL.selectDespatchPlan(PlanNo, "SelectDt","","","","","","");
            int row = DS.Tables[0].Rows.Count;
            GrdPlan.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdPlan.Rows.Add();
                    GrdPlan[i + 1, 1] = DS.Tables[0].Rows[i]["ScheduleNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[i]["ScheduleDate"]) == "")
                    {
                        GrdPlan[i + 1, 2] = "";
                    }
                    else
                    {
                        GrdPlan[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdPlan[i + 1, 3] = DS.Tables[0].Rows[i]["WoNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[i]["WoDate"]) == "")
                    {
                        GrdPlan[i + 1, 4] = "";
                    }
                    else
                    {
                        GrdPlan[i + 1, 4] = Convert.ToDateTime(DS.Tables[0].Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdPlan[i + 1, 5] = DS.Tables[0].Rows[i]["CustomerOrderNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[i]["CustomerOrderDate"]) == "")
                    {
                        GrdPlan[i + 1, 6] = "";
                    }
                    else
                    {
                        GrdPlan[i + 1, 6] = Convert.ToDateTime(DS.Tables[0].Rows[i]["CustomerOrderDate"]).ToString("dd/MM/yyyy");
                    }
                    string Item = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
                    if (Item == "")
                    {
                        Item = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    }
                    
                    GrdPlan[i + 1, 7] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdPlan[i + 1, 8] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Item);
                    GrdPlan[i + 1, 9] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Item);
                    GrdPlan[i + 1, 10] = DS.Tables[0].Rows[i]["ScheduleQuantity"].ToString();
                    GrdPlan[i + 1, 11] = DS.Tables[0].Rows[i]["PlanQuantity"].ToString();
                    GrdPlan[i + 1, 13] = DS.Tables[0].Rows[i]["FinishedQuantity"].ToString();
                    GrdPlan[i + 1, 14] = DS.Tables[0].Rows[i]["WIPQuantity"].ToString();
                    GrdPlan[i + 1, 15] = DS.Tables[0].Rows[i]["SCQuantity"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[i]["DeliveryDate"]) == "")
                    {
                        GrdPlan[i + 1, 16] = "";
                    }
                    else
                    {
                        GrdPlan[i + 1, 16] = Convert.ToDateTime(DS.Tables[0].Rows[i]["DeliveryDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdPlan[i + 1, 17] = DS.Tables[0].Rows[i]["PoLineNo"].ToString();
                    if (DS.Tables[0].Rows[i]["Urgent"].ToString() == "1")
                    {
                        GrdPlan[i + 1, 18] = true;
                    }
                    else
                    {
                        GrdPlan[i + 1, 18] = false;
                    }
                    //String WoType = "";
                    //WoType = SW.SWGet_Name("PoType", "Tbl_CustPoHd", "WoNo", DS.Tables[0].Rows[i]["OrderNo"].ToString());
                    //if (WoType == "Manufacturing")
                    //{
                    //    GrdPlan[i+1,].BackColor = Color.LightGreen;
                    //}
                }
                SW.SWRowHeaderNocomp(GrdPlan);
            }
        }

        public void DisplayPack(String DCNo, String Type)
        {
            try
            {
                string com = TxtLocationCode.Text +TxtPlanNo.Text + "/" + TxtAccYear.Text;
                DtData1 = BL.DeleteDespatchPlan(com, Type,"","","","","","");
                FillInnerGrid(DtData1, "DtData1");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPlanNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtPlanNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtPlanNo.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_DespatchPlanHd", "PlanNo", TxtLocationCode.Text+TxtPlanNo.Text + "/" + TxtAccYear.Text) == false)
                        {
                            TxtPlanNo.Text = "";
                            TxtPlanNo.Focus();
                        }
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
            try
            {
                e.Handled = true;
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPlanDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPlanDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtPlanDate);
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

        private void TxtPlanDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtPlanDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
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
            try
            {
                LblHelp.Visible = true;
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
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtCustName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtFromDate_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(LblS5, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFromDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtFromDate.Text != "")
                {
                    if (TxtFromDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtFromDate.Text);
                        TxtFromDate.Clear();
                        TxtFromDate.Focus();
                    }
                    else if (TxtFromDate.Text != "")
                    {
                        if (TxtToDate.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                            {
                                TxtFromDate.Text = "";
                                TxtFromDate.Focus();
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFromDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                        {
                            TxtFromDate.Text = "";
                            TxtFromDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToDate_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(LblS6, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtToDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtToDate.Text != "")
                {
                    if (TxtToDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtToDate.Text);
                        TxtToDate.Clear();
                        TxtToDate.Focus();
                    }
                    else if (TxtToDate.Text != "")
                    {
                        if (TxtFromDate.Text != "")
                        {
                            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                            {
                                TxtToDate.Text = "";
                                TxtToDate.Focus();
                            }
                            else if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtPlanDate.Text), Convert.ToDateTime(TxtToDate.Text), "Plan Date") == false)
                            {
                                TxtToDate.Text = "";
                                TxtToDate.Focus();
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtToDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDate.Text != "")
                {
                    if (TxtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = "";
                            TxtToDate.Focus();
                        }
                        else if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtPlanDate.Text), Convert.ToDateTime(TxtToDate.Text), "Plan Date") == false)
                        {
                            TxtToDate.Text = "";
                            TxtToDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFindPartNo_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    String PartNo, Partno1,OrderNo;
            //    int count = 0;
            //    for (int i = 0; i < GrdPlan.Rows.Count - 1; i++)
            //    {
            //        PartNo = Convert.ToString(GrdPlan[i + 1, 9]);
            //        Partno1 = Convert.ToString(GrdPlan[i + 1, 7]);
            //        OrderNo = Convert.ToString(GrdPlan[i + 1, 5]);
            //        if ((PartNo).ToUpper() == (TxtFindPartNo.Text).ToUpper())
            //        {
            //            GrdPlan.Select(i + 1, 9);
            //            count = count + 1;
            //            return;
            //        }
            //        else if ((Partno1).ToUpper() == (TxtFindPartNo.Text).ToUpper())
            //        {
            //            GrdPlan.Select(i + 1, 7);
            //            count = count + 1;
            //            return;
            //        }
            //        else if ((OrderNo).ToUpper() == (TxtFindPartNo.Text).ToUpper())
            //        {
            //            GrdPlan.Select(i + 1, 5);
            //            count = count + 1;
            //            return;
            //        }

            //    }
            //    //if (count == 0)
            //    //{
            //    //    MessageBox.Show("Enter Text not in Despatch Plan");
            //    //    return;
            //    //}
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}

            try
            {
                string itemCodeInput = TxtFindPartNo.Text.Trim().ToUpper();

                // Create or get highlight style
                CellStyle cs = GrdPlan.Styles["Highlight"];
                if (cs == null)
                {
                    cs = GrdPlan.Styles.Add("Highlight");
                    cs.BackColor = Color.LightGreen;
                    cs.ForeColor = Color.Black;
                }

                // Clear previous highlights
                for (int row = GrdPlan.Rows.Fixed; row < GrdPlan.Rows.Count; row++)
                {
                    for (int col = GrdPlan.Cols.Fixed; col < GrdPlan.Cols.Count; col++)
                    {
                        GrdPlan.SetCellStyle(row, col, (string)null); // remove highlight
                    }
                }

                // Skip matching if no input
                if (string.IsNullOrWhiteSpace(itemCodeInput))
                    return;

                int firstMatchRow = -1;

                // Highlight matching rows
                for (int row = GrdPlan.Rows.Fixed; row < GrdPlan.Rows.Count; row++)
                {
                    string cellItem = Convert.ToString(GrdPlan[row, 7]).Trim().ToUpper();
                    string cellCustPartNo = Convert.ToString(GrdPlan[row, 9]).Trim().ToUpper();
                    string cellOrderNo = Convert.ToString(GrdPlan[row, 5]).Trim().ToUpper();

                    if (cellItem.Contains(itemCodeInput) || cellCustPartNo.Contains(itemCodeInput) || cellOrderNo.Contains(itemCodeInput))
                    {
                        for (int col = GrdPlan.Cols.Fixed; col < GrdPlan.Cols.Count; col++)
                        {
                            GrdPlan.SetCellStyle(row, col, cs);
                        }

                        if (firstMatchRow == -1)
                            firstMatchRow = row;
                    }
                }

                // Scroll to the first match
                if (firstMatchRow != -1)
                {
                    GrdPlan.Select(firstMatchRow, 9);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

        }

        private void GrdPlan_KeyDown(object sender, KeyEventArgs e)
        {
             int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
          
            if (e.KeyCode == Keys.F2)
            {
                if (GrdPlan.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdPlan);
                    SW.SWRowHeaderNocomp(GrdPlan);
                }
            }
            if (GrdPlan.ColSel == 16)
            {
                if (e.KeyCode == Keys.Delete)
                {
                    int Row = GrdPlan.RowSel;
                    int Col = GrdPlan.ColSel;

                    GrdPlan.Clear(ClearFlags.Content, Row, Col);

                }
            }

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdPlan);
                SW.SWRowHeaderNocomp(GrdPlan);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdPlan, GrdPlan.Cols.Count, 13);
            }
        }


        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (ChkSemiFinished.Checked == false)
                {
                    if (TxtCustCode.Text != "")
                    {
                        if (ChkWith.Checked == false)
                        {
                            if (TxtFromDate.Text != "")
                            {
                                if (TxtToDate.Text != "")
                                {
                                    GrdPlan.Rows.Count = 1;

                                    DataSet DS = new DataSet();
                                    DataSet DS2 = new DataSet();
                                    DataTable Found = new DataTable();
                                    DS = BL.selectDespatchPlan("", "Despatch ItemDetails", TxtLocationCode.Text, TxtCustCode.Text, TxtFromDate.Text, TxtToDate.Text, "", "");

                                    int row2 = DS.Tables[0].Rows.Count;
                                    planDT = DS.Tables[0];
                                    if (row2 > 0)
                                    {
                                        DS2 = BL.selectDespatchPlan("", "FinalStock", "", TxtLocationCode.Text, "", "", "", ""); ///
                                        for (int i = 0; i < row2; i++)
                                        {
                                            GrdPlan.Rows.Add();
                                            GrdPlan[i + 1, 1] = DS.Tables[0].Rows[i]["MonthSchNo"].ToString();
                                            if (DS.Tables[0].Rows[i]["ScheduleDate"] == DBNull.Value)
                                            {
                                                GrdPlan[i + 1, 2] = "";
                                            }
                                            else
                                            {
                                                GrdPlan[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                                            }
                                            GrdPlan[i + 1, 3] = DS.Tables[0].Rows[i]["WoNo"].ToString();
                                            if (DS.Tables[0].Rows[i]["WoDate"] == DBNull.Value)
                                            {
                                                GrdPlan[i + 1, 4] = "";
                                            }
                                            else
                                            {
                                                GrdPlan[i + 1, 4] = Convert.ToDateTime(DS.Tables[0].Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                                            }
                                            GrdPlan[i + 1, 5] = DS.Tables[0].Rows[i]["CustPoNo"].ToString();
                                            if (DS.Tables[0].Rows[i]["CustPoDate"] == DBNull.Value)
                                            {
                                                GrdPlan[i + 1, 6] = "";
                                            }
                                            else
                                            {
                                                GrdPlan[i + 1, 6] = Convert.ToDateTime(DS.Tables[0].Rows[i]["CustPoDate"]).ToString("dd/MM/yyyy");
                                            }
                                            GrdPlan[i + 1, 7] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                                            GrdPlan[i + 1, 8] = DS.Tables[0].Rows[i]["PartName"].ToString();
                                            GrdPlan[i + 1, 9] = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();

                                            GrdPlan[i + 1, 10] = DS.Tables[0].Rows[i]["Qty"].ToString();
                                            GrdPlan[i + 1, 13] = 0.00;
                                            GrdPlan[i + 1, 14] = 0.00;
                                            GrdPlan[i + 1, 15] = 0.00;
                                            if (DS.Tables[0].Rows[i]["ScheduleDate"] == DBNull.Value)
                                            {
                                                GrdPlan[i + 1, 16] = "";
                                            }
                                            else
                                            {
                                                GrdPlan[i + 1, 16] = Convert.ToDateTime(DS.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                                            }
                                            int currenrow = GrdPlan.Row;
                                            GrdPlan[i + 1, 17] = DS.Tables[0].Rows[i]["PoLineNo"].ToString();
                                            /*  */
                                            GrdPlan[i + 1, 13] = "0.0";
                                            if (DS2.Tables[0].Rows.Count > 0)
                                            {
                                                var Results = from row in DS2.Tables[0].AsEnumerable()
                                                              where ((row.Field<string>("Itemcode") == DS.Tables[0].Rows[i]["PartNo"].ToString()))
                                                              select row;
                                                Found.Rows.Clear();
                                                if (Results.Any())
                                                {
                                                    Found = Results.CopyToDataTable();
                                                }

                                                if (Found.Rows.Count > 0)
                                                {
                                                    GrdPlan[i + 1, 13] = Found.Rows[0]["Qty"];
                                                }
                                            }   /*   */

                                        }
                                        SW.SWRowHeaderNoComp(GrdPlan);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Enter To Date", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                MessageBox.Show("Enter From Date", SW.strCompanyName);
                            }
                        }


                        /*  else
                         {
                             GrdPlan.Rows.Count = 1;
                             SqlConnection con;
                             con = SW.SwotConnection();
                             DataSet DS = new DataSet();
                             SqlDataAdapter SDA = new SqlDataAdapter("select distinct * from ViwSChPlanPnd where SchNo=''", con);
                             SDA.Fill(DS, "ViwSChPlanPnd");
                             int row = DS.Tables[0].Rows.Count;
                             if (row > 0)
                             {
                                 for (int i = 0; i < row; i++)
                                 {
                                     GrdPlan.Rows.Add();
                                     GrdPlan[i + 1, 1] = DS.Tables[0].Rows[i]["SchNo"].ToString();
                                     GrdPlan[i + 1, 2] = "";
                                     GrdPlan[i + 1, 3] = DS.Tables[0].Rows[i]["Pono"].ToString();
                                     if (DS.Tables[0].Rows[i]["PoDt"] == DBNull.Value)
                                     {
                                         GrdPlan[i + 1, 4] = "";
                                     }
                                     else
                                     {
                                         GrdPlan[i + 1, 4] = Convert.ToDateTime(DS.Tables[0].Rows[i]["PoDt"]).ToString("dd/MM/yyyy");
                                     }
                                     GrdPlan[i + 1, 5] = DS.Tables[0].Rows[i]["CustWoNo"].ToString();
                                     if (DS.Tables[0].Rows[i]["CustWoDate"] == DBNull.Value)
                                     {
                                         GrdPlan[i + 1, 6] = "";
                                     }
                                     else
                                     {
                                         GrdPlan[i + 1, 6] = Convert.ToDateTime(DS.Tables[0].Rows[i]["CustWoDate"]).ToString("dd/MM/yyyy");
                                     }
                                     GrdPlan[i + 1, 7] = DS.Tables[0].Rows[i]["PartCode"].ToString();
                                     GrdPlan[i + 1, 8] = DS.Tables[0].Rows[i]["PartName"].ToString();
                                     GrdPlan[i + 1, 9] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(DS.Tables[0].Rows[i]["PartNo"]));
                                     GrdPlan[i + 1, 10] = DS.Tables[0].Rows[i]["Qty"].ToString();
                                     FIStk = 0.00;
                                     FinalStock(DS.Tables[0].Rows[i]["SchNo"].ToString(), DS.Tables[0].Rows[i]["WoNo"].ToString(), DS.Tables[0].Rows[i]["PartNo"].ToString());
                                     GrdPlan[i + 1, 13] = FIStk.ToString();
                                     WIPStk = 0.00;
                                     WIPStock(DS.Tables[0].Rows[i]["SchNo"].ToString(), DS.Tables[0].Rows[i]["Pono"].ToString(), DS.Tables[0].Rows[i]["PartCode"].ToString());
                                     GrdPlan[i + 1, 14] = WIPStk.ToString();
                                     SCStk = 0.00;
                                     SCStock(DS.Tables[0].Rows[i]["SchNo"].ToString(), DS.Tables[0].Rows[i]["Pono"].ToString(), DS.Tables[0].Rows[i]["PartCode"].ToString());
                                     GrdPlan[i + 1, 15] = SCStk.ToString();
                                     if (DS.Tables[0].Rows[i]["SchDt"] == DBNull.Value)
                                     {
                                         GrdPlan[i + 1, 16] = "";
                                     }
                                     else
                                     {
                                         GrdPlan[i + 1, 16] = Convert.ToDateTime(DS.Tables[0].Rows[i]["SchDt"]).ToString("dd/MM/yyyy");
                                     }
                                     //String WoType = "";
                                     //WoType = SW.SWGet_Name("PoType", "Tbl_CustPoHd", "WoNo", DS.Tables[0].Rows[i]["Pono"].ToString());
                                     //if (WoType == "Manufacturing")
                                     //{
                                     //    GrdPlan.Rows[row].DefaultCellStyle.BackColor = Color.LightGreen;
                                     //}
                                 }
                             }
                         } */
                    }

                    else
                    {
                        MessageBox.Show("Select Customer Code", SW.strCompanyName);
                    }
                }
                else
                {
                    if (TxtCustCode.Text != "")
                    {
                        if (ChkWith.Checked == false)
                        {
                            if (TxtFromDate.Text != "")
                            {
                                if (TxtToDate.Text != "")
                                {
                                    GrdPlan.Rows.Count = 1;

                                    DataSet DS = new DataSet();
                                    DataSet DS2 = new DataSet();
                                    DataTable Found = new DataTable();
                                    DS = BL.selectDespatchPlan("", "Despatch semifinisheditem", "", TxtCustCode.Text, TxtFromDate.Text, TxtToDate.Text, "", "");

                                    int row2 = DS.Tables[0].Rows.Count;
                                    planDT = DS.Tables[0];
                                    if (row2 > 0)
                                    {
                                        DS2 = BL.selectDespatchPlan("", "FinalStock", "", TxtLocationCode.Text, "", "", "", ""); ///
                                        for (int i = 0; i < row2; i++)
                                        {
                                            GrdPlan.Rows.Add();
                                            GrdPlan[i + 1, 1] = DS.Tables[0].Rows[i]["MonthSchNo"].ToString();
                                            if (DS.Tables[0].Rows[i]["ScheduleDate"] == DBNull.Value)
                                            {
                                                GrdPlan[i + 1, 2] = "";
                                            }
                                            else
                                            {
                                                GrdPlan[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                                            }
                                            GrdPlan[i + 1, 3] = DS.Tables[0].Rows[i]["WoNo"].ToString();
                                            if (DS.Tables[0].Rows[i]["WoDate"] == DBNull.Value)
                                            {
                                                GrdPlan[i + 1, 4] = "";
                                            }
                                            else
                                            {
                                                GrdPlan[i + 1, 4] = Convert.ToDateTime(DS.Tables[0].Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                                            }
                                            GrdPlan[i + 1, 5] = DS.Tables[0].Rows[i]["CustPoNo"].ToString();
                                            if (DS.Tables[0].Rows[i]["CustPoDate"] == DBNull.Value)
                                            {
                                                GrdPlan[i + 1, 6] = "";
                                            }
                                            else
                                            {
                                                GrdPlan[i + 1, 6] = Convert.ToDateTime(DS.Tables[0].Rows[i]["CustPoDate"]).ToString("dd/MM/yyyy");
                                            }
                                            GrdPlan[i + 1, 7] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                                            GrdPlan[i + 1, 8] = DS.Tables[0].Rows[i]["PartName"].ToString();
                                            GrdPlan[i + 1, 9] = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();

                                            GrdPlan[i + 1, 10] = DS.Tables[0].Rows[i]["Qty"].ToString();
                                            GrdPlan[i + 1, 13] = 0.00;
                                            GrdPlan[i + 1, 14] = 0.00;
                                            GrdPlan[i + 1, 15] = 0.00;
                                            if (DS.Tables[0].Rows[i]["ScheduleDate"] == DBNull.Value)
                                            {
                                                GrdPlan[i + 1, 16] = "";
                                            }
                                            else
                                            {
                                                GrdPlan[i + 1, 16] = Convert.ToDateTime(DS.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                                            }
                                            int currenrow = GrdPlan.Row;

                                            /*  */
                                            GrdPlan[i + 1, 13] = "0.0";
                                            if (DS2.Tables[0].Rows.Count > 0)
                                            {
                                                var Results = from row in DS2.Tables[0].AsEnumerable()
                                                              where ((row.Field<string>("Itemcode") == DS.Tables[0].Rows[i]["PartNo"].ToString()))
                                                              select row;
                                                Found.Rows.Clear();
                                                if (Results.Any())
                                                {
                                                    Found = Results.CopyToDataTable();
                                                }

                                                if (Found.Rows.Count > 0)
                                                {
                                                    GrdPlan[i + 1, 13] = Found.Rows[0]["Qty"];
                                                }
                                            }   /*   */

                                        }
                                        SW.SWRowHeaderNoComp(GrdPlan);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Enter To Date", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                MessageBox.Show("Enter From Date", SW.strCompanyName);
                            }
                        }
                     
                    }

                    else
                    {
                        MessageBox.Show("Select Customer Code", SW.strCompanyName);
                    }
                }

                     
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FinalStock(String SchNo, String PONo, String PartCode)
        {
            DataTable FIData = new DataTable();
            DataTable FIAllocate = new DataTable();
            DataRow FIDRow;
            FIData.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
            String JobCardNo;
            SqlConnection con;
            con = SW.SwotConnection();
            String StrSql1 = "select * from Tbl_JobCardNew where PartCode='" + PartCode + "'";
            DataSet DS = new DataSet();
            SqlDataAdapter SDA = new SqlDataAdapter(StrSql1, con);
            SDA.Fill(DS, "Tbl_JobCardNew");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (DS.Tables[0].Rows[0]["JobCardNo"] == DBNull.Value)
                {
                    JobCardNo = "";
                }
                else
                {
                    JobCardNo = Convert.ToString(DS.Tables[0].Rows[0]["JobCardNo"].ToString());
                }
                FIDRow = FIData.NewRow();
                FIDRow["JobCardNo"] = JobCardNo;
                FIData.Rows.Add(FIDRow);
                FIAllocate = FIData;
            }

            StrSql1 = "select SUM(Quantity) Qty from Tbl_FinalStock where  ItemCode='" + PartCode + "' and Quantity>0";
            DS = new DataSet();
            SDA = new SqlDataAdapter(StrSql1, con);
            SDA.Fill(DS, "Tbl_FinalStock");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                {
                    FIStk = FIStk + 0;
                }
                else
                {
                    FIStk = FIStk + Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                }
            }
        }

        private void WIPStock(String SchNo, String PONo, String PartCode)
        {
            DataTable SFData = new DataTable();
            DataTable SFAllocate = new DataTable();
            DataRow SFDRow;
            SFData.Columns.Add(new DataColumn("ReturnItemCode", typeof(String)));
            String ReturnItemCode;
            SqlConnection con;
            con = SW.SwotConnection();
            String StrSql1 = "select * from Tbl_FlowProcessDt where ItemCode='" + PartCode + "' and Location!='SubContractor'";
            DataSet DS = new DataSet();
            SqlDataAdapter SDA = new SqlDataAdapter(StrSql1, con);
            SDA.Fill(DS, "Tbl_FlowProcessDt");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (DS.Tables[0].Rows[0]["RetItemCode"] == DBNull.Value)
                {
                    ReturnItemCode = "";
                }
                else
                {
                    ReturnItemCode = Convert.ToString(DS.Tables[0].Rows[0]["RetItemCode"].ToString());
                }
                SFDRow = SFData.NewRow();
                SFDRow["ReturnItemCode"] = ReturnItemCode;
                SFData.Rows.Add(SFDRow);
                SFAllocate = SFData;
            }

            DataTable JobData = new DataTable();
            DataTable JobAllocate = new DataTable();
            DataRow JobDRow;
            JobData.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
            String JobCardNo;
            con = SW.SwotConnection();
            StrSql1 = "select * from Tbl_JobCardNew where WoNo='" + PONo + "' and ScheduleNo='" + SchNo + "' and PartCode='" + PartCode + "'";
            DS = new DataSet();
            SDA = new SqlDataAdapter(StrSql1, con);
            SDA.Fill(DS, "Tbl_JobCardNew");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (DS.Tables[0].Rows[0]["JobCardNo"] == DBNull.Value)
                {
                    JobCardNo = "";
                }
                else
                {
                    JobCardNo = Convert.ToString(DS.Tables[0].Rows[0]["JobCardNo"].ToString());
                }
                JobDRow = JobData.NewRow();
                JobDRow["JobCardNo"] = JobCardNo;
                JobData.Rows.Add(JobDRow);
                JobAllocate = JobData;
            }

            for (int i = 0; i < JobData.Rows.Count; i++)
            {
                for (int j = 0; j < SFData.Rows.Count; j++)
                {
                    StrSql1 = "select Qty from Tbl_PartStock where JobCardNo='" + JobData.Rows[i]["JobCardNo"].ToString() + "' and PartCode='" + SFData.Rows[j]["ReturnItemCode"].ToString() + "' and Qty>0";
                    DS = new DataSet();
                    SDA = new SqlDataAdapter(StrSql1, con);
                    SDA.Fill(DS, "Tbl_PartStock");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                        {
                            WIPStk = WIPStk + 0;
                        }
                        else
                        {
                            WIPStk = WIPStk + Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                        }
                    }
                }
            }
        }

        private void SCStock(String SchNo, String PONo, String PartCode)
        {
            DataTable SCData = new DataTable();
            DataTable SCAllocate = new DataTable();
            DataRow SCDRow;
            SCData.Columns.Add(new DataColumn("ReturnItemCode", typeof(String)));
            String ReturnItemCode;
            SqlConnection con;
            con = SW.SwotConnection();
            String StrSql1 = "select * from Tbl_FlowProcessDt where PartCode='" + PartCode + "' and Location!='Inhouse'";
            DataSet DS = new DataSet();
            SqlDataAdapter SDA = new SqlDataAdapter(StrSql1, con);
            SDA.Fill(DS, "Tbl_FlowProcessDt");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (DS.Tables[0].Rows[0]["RetItemCode"] == DBNull.Value)
                {
                    ReturnItemCode = "";
                }
                else
                {
                    ReturnItemCode = Convert.ToString(DS.Tables[0].Rows[0]["RetItemCode"].ToString());
                }
                SCDRow = SCData.NewRow();
                SCDRow["ReturnItemCode"] = ReturnItemCode;
                SCData.Rows.Add(SCDRow);
                SCAllocate = SCData;
            }

            DataTable JobData = new DataTable();
            DataTable JobAllocate = new DataTable();
            DataRow JobDRow;
            JobData.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
            String JobCardNo;
            con = SW.SwotConnection();
            con.Open();
            StrSql1 = "select * from Tbl_JobCard where WoNo='" + PONo + "' and ScheduleNo='" + SchNo + "' and PartCode='" + PartCode + "'";
            DS = new DataSet();
            SDA = new SqlDataAdapter(StrSql1, con);
            SDA.Fill(DS, "Tbl_JobCard");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (DS.Tables[0].Rows[0]["JobCardNo"] == DBNull.Value)
                {
                    JobCardNo = "";
                }
                else
                {
                    JobCardNo = Convert.ToString(DS.Tables[0].Rows[0]["JobCardNo"].ToString());
                }
                JobDRow = JobData.NewRow();
                JobDRow["JobCardNo"] = JobCardNo;
                JobData.Rows.Add(JobDRow);
                JobAllocate = JobData;
            }
            for (int i = 0; i < JobData.Rows.Count; i++)
            {
                for (int j = 0; j < SCData.Rows.Count; j++)
                {
                    StrSql1 = "select Qty from Tbl_SCStock where JobCardNo='" + JobData.Rows[i]["JobCardNo"].ToString() + "' and MaterialCode='" + SCData.Rows[j]["ReturnItemCode"].ToString() + "' and Qty>0";
                    DS = new DataSet();
                    SDA = new SqlDataAdapter(StrSql1, con);
                    SDA.Fill(DS, "Tbl_SCStock");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        if (DS.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                        {
                            SCStk = SCStk + 0;
                        }
                        else
                        {
                            SCStk = SCStk + Convert.ToDouble(DS.Tables[0].Rows[0]["Qty"].ToString());
                        }
                    }
                }
            }
        }

        private void GrdPlan_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdPlan_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
          
        }

     

        private void TxtSSLNO_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtSPlan_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Filter1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPlan_Enter(object sender, EventArgs e)
        {
            if (TxtSPlan.Text == "Press F1 For Choose")
            {
                TxtSPlan.Text = "";
                TxtSPlan.ForeColor = Color.Black;
            }    
        }

        private void TxtSPlan_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPlan_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPlan_Leave(object sender, EventArgs e)
        {
            if (TxtSPlan.Text.Length == 0)
            {
                TxtSPlan.Text = "Press F1 For Choose";
                TxtSPlan.ForeColor = Color.LightGray;
            }
        }

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                //SW.SWRowHeaderNo(GrdType);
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
                FillGrid("FillGrid");
                SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
               // WaterMark();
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
                }
                else
                {
                    StrAction = "Update";
                    if (SW.ChkReverseData("This Plan No", "Tbl_InvoiceDt1", "PlanNo", Convert.ToString(TxtLocationCode.Text + TxtPlanNo.Text + '/' + TxtAccYear.Text), "", "", "Invoice"))
                    {
                        StrAction = "Update";
                    }
                    else
                    {
                        return;
                    }
                }
                if (ChkSemiFinished.Checked == true)
                {
                    TxtFromDate.Tag = "";
                    TxtToDate.Tag = "";
                }
                else
                {
                    TxtFromDate.Tag = "D From Date";
                    TxtToDate.Tag = "D To Date";
                }

                if (SW.ValidateForm(this))
                {
                    int RowCount = GrdPlan.Rows.Count;
                    int i = 1;
                    while (i < RowCount)
                    {
                        if (Convert.ToDouble(GrdPlan[i, 11]) == 0)
                        {
                            GrdPlan.Rows.Remove(GrdPlan.Rows[i]);
                            RowCount = GrdPlan.Rows.Count;
                        }
                        else
                        {
                            i++;
                        }
                    }
                      String YettoReceive;

                      for (int j = 0; j < GrdPlan.Rows.Count - 1; j++)
                      {
                          YettoReceive = SW.SWGet_Name("ChkReceive", "tbl_CustPo1hd", "WoNo", Convert.ToString(GrdPlan[j + 1, 3]));

                          if (Convert.ToString(YettoReceive) == "1")
                          {
                              GrdPlan.Tag = "OOSSOOSSOOOOOOOOOOO";
                          }
                          else
                          {
                              GrdPlan.Tag = "OOSSSSSSOOOOOOOOOOO";
                          }
                      }
                    if (GrdPlan.Rows.Count >= 1)
                    {
                        if (SW.SWFlxGridValidate(GrdPlan))
                        {
                            //if (GrdPlan.Rows.Count >= 2)
                            //{
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                            //else
                            //{
                            //    MessageBox.Show("Check the Stock Qty");
                            //}
                            //}
                            //else
                            //{
                            //    MessageBox.Show("This Date  Does Not Schedule From selected Customer");
                            //}
                        }
                    }
                }
            }
            catch (Exception ex)
            {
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
                    SW.SWCntrlsClear(this);
                    GrdPlan.Rows.Count = 1;
                    GrdPlan.Rows.Count = 1;
                    SW.SetFunctionalrights("Marketing", "Despatch Plan");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                    GrdPlan.Rows.Count = 2;
                    BtnSubmit.Enabled = true;
                    TxtPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtCustCode.Focus();
                    int currenrow = GrdPlan.Row;
                    GrdPlan[currenrow, 11] = Color.Blue;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDespatchPlan_Activated(object sender, EventArgs e)
        {
            try
            {
                try
                {
                    MdlAuto.StrUpate = "1";
                    MdlAuto.StrDelete = "1";
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkWith_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkWith.Checked == false)
                {
                    TxtFromDate.Tag = "D From Date";
                    TxtToDate.Tag = "D To Date";
                    LblFromDate.Visible = true;
                    LblToDate.Visible = true;
                    TxtFromDate.Enabled = true;
                    TxtToDate.Enabled = true;
                    DTP2.Enabled = true;
                    DTP3.Enabled = true;
                    TxtFromDate.Text = "";
                    TxtToDate.Text = "";
                    GrdPlan.Rows.Count = 1;
                    GrdPlan.Rows.Count = 2;
                }
                else
                {
                    TxtFromDate.Tag = "";
                    TxtToDate.Tag = "";
                    LblFromDate.Visible = false;
                    LblToDate.Visible = false;
                    TxtFromDate.Enabled = false;
                    TxtToDate.Enabled = false;
                    DTP2.Enabled = false;
                    DTP3.Enabled = false;
                    TxtFromDate.Text = "";
                    TxtToDate.Text = "";
                    GrdPlan.Rows.Count = 1;
                    GrdPlan.Rows.Count = 2;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlDespatchPlan_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlDespatchPlan.SelectedTab.Text == "Edit")
                {
                    if (GrdType.Rows.Count > 1)
                    {
                        DtData1.Rows.Clear();
                        GrdPlan.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                       // WaterMark();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustCode.Enabled = false;
                        }

                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        FillGrid("FillGrid1");
                        GrdPlan.Rows.Count = 2;
                        int currenrow = GrdPlan.Row;
                        GrdPlan[currenrow, 11] = Color.Blue;
                    }
                    else
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustCode.Enabled = false;
                        }

                        FillGrid("FillGrid1");
                        TxtPageNo.ReadOnly = true;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                        int currenrow = GrdPlan.Row;
                        GrdPlan[currenrow, 11] = Color.Blue;
                    }
                }

                else
                {
                    int currenrow = GrdPlan.Row;
                    GrdPlan[currenrow, 11] = Color.Blue;
                    //TxtPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        GrdPlan.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdPlan.Rows.Count = 2;
                        TxtPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtCustCode.Focus();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustCode.Enabled = false;
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {

        }

        private void TxtUnit_KeyPress(object sender, KeyPressEventArgs e)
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

        private void MainVisibleStatus(String Status, Form Frm)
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
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is CheckBox)
                        ((CheckBox)ReadOblyFl).Visible = false;
                }
                groupBox1.Visible = false;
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
                foreach (Control ReadOblyFl in Frm.Controls)
                {
                    if (ReadOblyFl is CheckBox)
                        ((CheckBox)ReadOblyFl).Visible = false;
                }
                groupBox1.Visible = true;
            }
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                int SelectedRow = GrdPlan.Row;
                if (!string.IsNullOrEmpty(Convert.ToString(GrdPlan[SelectedRow, 1])))
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdPack.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["PlanNo"].ToString() == TxtLocationCode.Text+TxtPlanNo.Text + "/" + TxtAccYear.Text.Trim()) 
                                & (DtData1.Rows[inti]["PONo"].ToString() == Convert.ToString(GrdPlan[SelectedRow, 3])
                                & (DtData1.Rows[inti]["PartCode"].ToString() == Convert.ToString(GrdPlan[SelectedRow, 7]))
                                & (DtData1.Rows[inti]["PoLineNo"].ToString() == Convert.ToString(GrdPlan[SelectedRow, 17]))))
                            {
                                GrdPack.Rows.Add();
                                GrdPack.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["NoPack"].ToString();
                                //GrdPack.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Pack"].ToString();
                                GrdPack.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Qty"].ToString();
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

        private void TotalPackQty()
        {
            Double NoOfPack, PackQty, Qty, SumQty, TotQty;
            TotQty = 0;
            for (int i = 0; i < GrdPack.RowCount - 1; i++)
            {
                NoOfPack = Convert.ToDouble(GrdPack.Rows[i].Cells[0].Value);
                //PackQty = Convert.ToDouble(GrdPack.Rows[i].Cells[1].Value);
                //Qty = Convert.ToDouble(NoOfPack * PackQty);
                //Qty=GrdPack.Rows[i].Cells[2].Value = Convert.ToDouble(Qty);
                SumQty = Convert.ToDouble(GrdPack.Rows[i].Cells[2].Value);
                TotQty = TotQty + SumQty;
                TxtTotal.Text = TotQty.ToString();
                // GrdPlan.CurrentRow.Cells[9].Value = Convert.ToDouble(TotQty);
            }
        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                int SelectedRow = GrdPlan.Row;
                string PlanNo = Convert.ToString(TxtLocationCode.Text+TxtPlanNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string SchNo = Convert.ToString(GrdPlan[SelectedRow, 1]);
                        string PONo = Convert.ToString(GrdPlan[SelectedRow, 3]);
                        string PolineNo = Convert.ToString(GrdPlan[SelectedRow, 17]);
                        string PartCode = Convert.ToString(GrdPlan[SelectedRow, 7]);
                        if ((DtData1.Rows[j - 1]["PlanNo"].ToString() == PlanNo & DtData1.Rows[j - 1]["PONo"].ToString() == PONo
                            & DtData1.Rows[j - 1]["PartCode"].ToString() == PartCode & DtData1.Rows[j - 1]["PoLineNo"].ToString() == PolineNo))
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

        private void InnerDataDelF2(DataTable DT1, String PartCode, String PONo, String PlanNo)
        {
            try
            {
                string VntPlanNo = Convert.ToString(TxtLocationCode.Text+TxtPlanNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntPlanNo & (DtData1.Rows[j - 1][1].ToString() == PlanNo)) && (DtData1.Rows[j - 1][0].ToString() == VntPlanNo & (DtData1.Rows[j - 1][2].ToString() == PONo)) && (DtData1.Rows[j - 1][0].ToString() == VntPlanNo & (DtData1.Rows[j - 1][3].ToString() == PartCode)))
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

        private void GrdPlan_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                int selectedRow = GrdPlan.Row;
                for (int i = 0; i < GrdPack.RowCount; i++)
                {
                    if (Convert.ToDouble(GrdPack.Rows[i].Cells[0].Value) > 0)
                    {
                        if (Convert.ToDouble(GrdPack.Rows[i].Cells[2].Value) == 0.00)
                        {
                            MessageBox.Show("Quantity should not be empty in Row No::" + (i + 1), SW.strCompanyName);
                            return;
                        }
                    }
                }
                Double Qty = Convert.ToDouble(GrdPlan[selectedRow, 11]);
                TotalPackQty();
                if (Convert.ToDouble(TxtTotal.Text)>0)
                {
                    if (Qty == Convert.ToDouble(TxtTotal.Text))
                    {
                        InnerDataDel(DtData1);
                        for (int i = 0; i < GrdPack.RowCount - 1; i++)
                        {
                            //string com = 
                            DRow1 = DtData1.NewRow();
                            DRow1["PlanNo"] = TxtLocationCode.Text+TxtPlanNo.Text + "/" + TxtAccYear.Text;
                            DRow1["PONo"] = Convert.ToString(GrdPlan[selectedRow, 3]);
                            DRow1["PartCode"] = Convert.ToString(GrdPlan[selectedRow, 7]);
                            DRow1["PoLineNo"] = Convert.ToString(GrdPlan[selectedRow, 17]);
                            DRow1["NoPack"] = Convert.ToDouble(GrdPack.Rows[i].Cells[0].Value);
                            DRow1["Pack"] = Convert.ToDouble(GrdPack.Rows[i].Cells[1].Value);
                            DRow1["Qty"] = Convert.ToDouble(GrdPack.Rows[i].Cells[2].Value);
                            DRow1["SINO"] = Convert.ToInt32(i + 1);
                            DRow1["RowNo"] = Convert.ToInt32(GrdPlan.Rows.Count.ToString());
                            DtData1.Rows.Add(DRow1);
                            DtAllocate1 = DtData1;
                        }

                        GrpPack.Visible = false;
                        groupBox1.Visible = true;
                        MainVisibleStatus("Enable", this);
                    }

                    else
                    {

                        MessageBox.Show("Total Quantity mismatch with Plan Quantity::" + Qty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            //Skip:karthi 21042017
                return;
            }

            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnCan_Click(object sender, EventArgs e)
        {
            try
            {
                GrpPack.Visible = false;
                DtData1.Rows.Clear();
                GrdPack.Rows.Clear();
                TxtSchNo.Clear();
                TxtPartNo.Clear();
                TxtPlanQty.Clear();
                TxtPartName.Clear();
                TxtTotal.Clear();
                groupBox1.Visible = true;
                MainVisibleStatus("Enable", this);
                int currenrow = GrdPlan.Row;
                GrdPlan[currenrow, 11] = Color.Blue;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdPack_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                check();
                if (GrdPack.CurrentCell.ColumnIndex == 0 || GrdPack.CurrentCell.ColumnIndex == 1 || GrdPack.CurrentCell.ColumnIndex == 2)
                {
                    TotalPackQty();
                }
                if (GrdPack.RowCount > 1)
                {
                    LblPackRowDel.Visible = true;
                }
                else
                {
                    LblPackRowDel.Visible = false;
                }
                if (Convert.ToString(GrdPack.CurrentRow.Cells[0].Value) != "")
                {
                    GrdPack.CurrentRow.Cells[0].ReadOnly = false;
                    GrdPack.CurrentRow.Cells[1].ReadOnly = false;
                    GrdPack.CurrentRow.Cells[2].ReadOnly = false;
                }
                else
                {
                    GrdPack.CurrentRow.Cells[1].ReadOnly = true;
                    GrdPack.CurrentRow.Cells[2].ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                check();
                if (GrdPack.CurrentCell.ColumnIndex == 0 || GrdPack.CurrentCell.ColumnIndex == 1 || GrdPack.CurrentCell.ColumnIndex == 2)
                {
                    TotalPackQty();
                }
                if (GrdPack.RowCount > 1)
                {
                    LblPackRowDel.Visible = true;
                }
                else
                {
                    LblPackRowDel.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int SelectedRow = GrdPlan.Row;
                if (e.KeyCode == Keys.F2)
                {
                    String SchNo, PoNo, PartCode;
                    SchNo = Convert.ToString(GrdPlan[SelectedRow, 1]);
                    PoNo = Convert.ToString(GrdPlan[SelectedRow, 3]);
                    PartCode = Convert.ToString(GrdPlan[SelectedRow, 7]);
                    SW.STRowDelete(GrdPack);
                    InnerDataDelF2(DtData1, PartCode, PoNo, SchNo);
                }
                SW.SWRowHeaderNo(GrdPack);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdPack_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPack);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPack);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPack_Validated(object sender, EventArgs e)
        {
            try
            {
                TotalPackQty();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPlan_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {

        }

        private void GrdPlan_EnterCell(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdPlan.Rows.Count - 1; i++)
                {
                    Double SchQty = Convert.ToDouble(GrdPlan[i + 1, 10]);
                    Double PlanQty = Convert.ToDouble(GrdPlan[i + 1, 11]);
                    if (SchQty < PlanQty && SchQty > 0)
                    {
                        MessageBox.Show("Plan Quantity can not be greater then Schedule quantity", SW.strCompanyName);
                        GrdPlan[i + 1, 11] = "0.00";
                    }
                }
                //if (Convert.ToString(GrdPlan.CurrentRow.Cells[2].Value) == "")
                //{
                //    GrdPlan.CurrentRow.Cells[9].ReadOnly = true;
                //}
                //else
                //{
                //    GrdPlan.CurrentRow.Cells[9].ReadOnly = false;
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPlan_Click(object sender, EventArgs e)
        {
            try
            {
                if (GrdPlan.RowSel >= 1)
                {
                    if (GrdPlan.MouseRow > 0)
                    {
                        int SelectedRow = GrdPlan.Row;
                        if (!string.IsNullOrEmpty(Convert.ToString(GrdPlan[SelectedRow, 1])))
                        {
                            if (GrdPlan.ColSel == 12)
                            {
                                TxtSchNo.Text = Convert.ToString(GrdPlan[SelectedRow, 1]);
                                TxtSchDate.Text = Convert.ToString(GrdPlan[SelectedRow, 2]);
                                TxtPartNo.Text = Convert.ToString(GrdPlan[SelectedRow, 7]);
                                TxtPartName.Text = Convert.ToString(GrdPlan[SelectedRow, 8]);
                                TxtPlanQty.Text = Convert.ToString(GrdPlan[SelectedRow, 11]);
                                TxtPoLineNo.Text = Convert.ToString(GrdPlan[SelectedRow, 17]);
                                groupBox1.Visible = false;
                                GrpPack.Visible = true;
                                if (DtData1.Rows.Count >= 1)
                                {
                                    FillInnerGrid(DtData1, "DtData1");
                                }
                                TotalPackQty();
                                MainVisibleStatus("Disable", this);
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

        private void GrdPlan_Leave(object sender, EventArgs e)
        {

        }

        private void GrdPlan_LeaveCell(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdPlan.Rows.Count - 1; i++)
                {
                    if (GrdPlan.ColSel >= 8)
                    {
                        Double PlanQty = 0.00, StockQty=0.00;
                        Double SchQty = Convert.ToDouble(GrdPlan[i + 1, 10]);
                        if (Convert.ToString(GrdPlan[i + 1, 11]) == "")
                        {
                             PlanQty = 0.00;
                        }
                        else
                        {
                            PlanQty = Convert.ToDouble(GrdPlan[i + 1, 11]);
                        }
                        if (Convert.ToString(GrdPlan[i + 1, 13]) == "")
                        {
                            StockQty = 0.00;
                        }
                        else
                        {
                            StockQty = Convert.ToDouble(GrdPlan[i + 1, 13]);
                        }
                        if (SchQty < PlanQty && SchQty > 0)
                        {
                            MessageBox.Show("Plan Quantity can not be greater then Schedule quantity", SW.strCompanyName);
                            GrdPlan[i + 1, 11] = "0.00";
                        }
                        //else if (PlanQty > StockQty)
                        //{
                        //    MessageBox.Show("Plan Quantity can not be greater then Stock quantity", SW.strCompanyName);
                        //    GrdPlan[i + 1, 10] = "0.00";
                        //}
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            Emp();
            FillGrid("Get");
            Emp1();
        }
        private void Emp()
        {
            if (TxtSPlan.Text == "Press F1 For Choose")
            {
                TxtSPlan.Text = "";
            }
            if (TxtSCustCode.Text == "Press F1 For Choose")
            {
                TxtSCustCode.Text = "";
            }
        }
        private void FillGrid(string Event)
        {
           // GrdType.Rows.Count = 1;

            if (Event == "FillGrid")
            {
               dt = BL.selectDespatchPlan("","FillGrid", MdlAuto.StrAccYear,"", "", "", "", "");
            }

            if (Event == "Get")
            {
                dt = BL.selectDespatchPlan(TxtSPlan.Text,"Get", MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "");

            }
            else if (Event == "FillGrid1")
            {
                dt = BL.selectDespatchPlan( TxtSPlan.Text,"FillGrid1", MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, CurrentPageIndex.ToString(), CmbPageSize.Text);
            }

            FillData(dt, Event);
        }
        private void FillData(DataSet dt, String Event)
        {
            try
            {
                //GrdType.Rows.Count = 1;
                int row = dt.Tables[0].Rows.Count;
                if (row > 0)
                {
                    GrdType.DataSource = dt.Tables[0];
                    SW.SWRowHeaderNocomp(GrdType);
                }
                else
                {
                    GrdType.DataSource = dt;
                    GrdType.Refresh();
                }


                    /*  for (int i = 0; i < row; i++)
                      {
                          GrdType.Rows.Add();
                          if (Event == "FillGrid1")
                          {
                              GrdType[i + 1, 0] = dt.Tables[0].Rows[i]["RowNumber"].ToString();
                          }
                         GrdType[i + 1, 1] = dt.Tables[0].Rows[i]["PlanNo"].ToString();
                         GrdType[i + 1, 2] = Convert.ToDateTime(dt.Tables[0].Rows[i]["PlanDate"]).ToString("dd/MM/yyyy");
                         GrdType[i + 1, 3] = dt.Tables[0].Rows[i]["CustomerCode"].ToString();
                         GrdType[i + 1, 4] = dt.Tables[0].Rows[i]["CustomerName"].ToString();
                     *  if (Event != "FillGrid1")
                  {
                     
                  }
                      }*/
                

               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void WaterMark()
        {
            TxtSCustCode.ForeColor = Color.LightGray;
            TxtSCustCode.Text = "Press F1 For Choose";
            this.TxtSCustCode.Leave += new System.EventHandler(this.TxtSCustCode_Leave);
            this.TxtSCustCode.Enter += new System.EventHandler(this.TxtSCustCode_Enter);

            TxtSPlan.ForeColor = Color.LightGray;
            TxtSPlan.Text = "Press F1 For Choose";
            this.TxtSPlan.Leave += new System.EventHandler(this.TxtSPlan_Leave);
            this.TxtSPlan.Enter += new System.EventHandler(this.TxtSPlan_Enter);
        }
        private void Emp1()
        {
            if (TxtSCustCode.Text == "")
            {
                TxtSCustCode.ForeColor = Color.Gray;
                TxtSCustCode.Text = "Press F1 For Choose";
                this.TxtSCustCode.Leave += new System.EventHandler(this.TxtSCustCode_Leave);
                this.TxtSCustCode.Enter += new System.EventHandler(this.TxtSCustCode_Enter);
            }
            if (TxtSPlan.Text == "")
            {
                TxtSPlan.ForeColor = Color.Gray;
                TxtSPlan.Text = "Press F1 For Choose";
                this.TxtSPlan.Leave += new System.EventHandler(this.TxtSPlan_Leave);
                this.TxtSPlan.Enter += new System.EventHandler(this.TxtSPlan_Enter);

            }
          
        }

        private void TxtSCustCode_Enter(object sender, EventArgs e)
        {
            if (TxtSCustCode.Text.Length == 0)
            {
                TxtSCustCode.Text = "Press F1 For Choose";
                TxtSCustCode.ForeColor = Color.Black;
            }
        }

        private void TxtSCustCode_Leave(object sender, EventArgs e)
        {
            if (TxtSCustCode.Text.Length == 0)
            {
                TxtSCustCode.Text = "Press F1 For Choose";
                TxtSCustCode.ForeColor = Color.LightGray;
            }
        }

        private void TxtSCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter2");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
            FrmV.ShowDialog(this);   
        }

        private void TxtSCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Filter2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtSCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if ((int)e.KeyCode == keyCode)
            {
                {
                    Callsearch("Filter2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                    FrmV.ShowDialog(this);
                }
            }
            else
            {
                e.Handled = true;
            } 
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
        }

        private void DTP5_Validated(object sender, EventArgs e)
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

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdType.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");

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
        private void CalculateTotalPages(int PageSize)
        {
            DataSet dt = new DataSet();
            dt = BL.selectDespatchPlan("","FillGrid", MdlAuto.StrAccYear, "", "", "", "", "");
            int rowCount = dt.Tables[0].Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(GrdType.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }
        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdType.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("FillGrid1");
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

            FillGrid("FillGrid1");
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy"); 
        }

        private void DTP4_Validated(object sender, EventArgs e)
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

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFrom, e);
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (SW.ValidateLeafYear(TxtTo) == false)
                {
                    SW.CheckDate(TxtFrom, TxtTo);
                }
                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void GrdType_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = GrdType.Row;
                if (GrdType.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(GrdType[selectedRow, 1]) != "")
                        {
                            if (GrdType.ColSel == 5)
                            {
                               // FrmDespatchPlan_Activated("", e);
                                SW.SetFunctionalrights("Marketing", "Despatch Plan");
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(GrdType[selectedRow, 1]));
                                String SLocCode = SW.SWGet_Name("LocCode", "Tbl_DespatchPlanHd", "PlanNo", sp);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtPlanNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(SLocCode.ToString().Length));
                                TxtAccYear.Text = sps[1];
                                DisplayHeaderTable(Convert.ToString(GrdType[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(GrdType[selectedRow, 1]));
                                DisplayPack(Convert.ToString(GrdType[selectedRow, 1]), "SelectDesp");
                                TbCtrlDespatchPlan.SelectedTab = Add;
                                TxtCustCode.Focus();
                                SW.SWFormButtonStatus(this, "Update");
                            }
                            else if (GrdType.ColSel == 6)
                            {
                                SW.SetFunctionalrights("Marketing", "Despatch Plan");
                               // FrmDespatchPlan_Activated("", e);
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allow", CompanyName);
                                    return;
                                }
                                string PlanNo = Convert.ToString(GrdType[selectedRow, 1]);
                                string TblPlanNo = SW.SWGet_Name("PlanNo", "Tbl_DespatchPlanHd", "PlanNo", PlanNo);
                                if (PlanNo == TblPlanNo)
                                {
                                    if (SW.ChkReverseData("This Plan No", "Tbl_InvoiceDt1", "PlanNo", Convert.ToString(GrdType[selectedRow, 1]), "", "", "Invoice"))
                                    {
                                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            String StrDeleteErrorResult;
                                            DataTable DeleteDtData = new DataTable();
                                            DeleteDtData = BL.DeleteDespatchPlan(Convert.ToString(GrdType[selectedRow, 1]), "Delete", "", "", "", "", "", "");
                                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            DtData1.Rows.Clear();
                                            //GrdType.Rows.Count = 1;
                                            //GrdType.Rows.Count = 2;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            FillGrid("FillGrid1");
                                            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            TxtPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                            TxtCustCode.Focus();
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    DtData1.Rows.Clear();
                                    //GrdType.Rows.Count = 1;
                                    //GrdType.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    FillGrid("FillGrid1");
                                    SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                    TxtPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                    TxtCustCode.Focus();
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

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void GrdPlan_SetupEditor(object sender, RowColEventArgs e)
        {
            GrdPlan.Cols[10].Editor = this.textBox1;
        }
        private void check()
        {
            for (int i = 0; i < GrdPlan.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdPlan[i + 1, 11]) == "")
                {
                    GrdPlan[i + 1, 11] = "0.00";
                }
               
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            TxtCustCode.Focus();
        }

        public void ImportExcelDatas(string excelfilepath)
        {
            string myexceldataquery = "";
            string ssqltabletemp = "Tbl_PlanQtyUpload";
           
                myexceldataquery = "select CUSTCODE,PONO,CUSTPARTNO,ASNQTY from [Sheet1$]";
            
            //string myexceldataquery = "select ItemCode,ItemName,Quantity,OperationCode,OperationName from [Sheet1$]";
            // string myexceldataquery = "select ItemCode,ItemName,Quantity from [Sheet1$]";
            try
            {
                string sexcelconnectionstring = @"provider=Microsoft.ACE.OLEDB.12.0;data source=" + excelfilepath + ";extended properties=" + "\"Excel 12.0 Xml;hdr=YES;IMEX=1\"";
                string sclearsql = "delete from " + ssqltabletemp;
                SqlConnection sqlconn = SW.SwotConnection();
                SqlCommand sqlcmd = new SqlCommand(sclearsql, sqlconn);
                sqlconn.Open();
                sqlcmd.ExecuteNonQuery();
                DataTable dtExcel = new DataTable();
                OleDbConnection oledbconn = new OleDbConnection(sexcelconnectionstring);
                OleDbDataAdapter dataAdapter = new OleDbDataAdapter(myexceldataquery, oledbconn);
                dataAdapter.Fill(dtExcel);
                SqlBulkCopy bulkcopy = new SqlBulkCopy(sqlconn);
                bulkcopy.DestinationTableName = ssqltabletemp;
                bulkcopy.WriteToServer(dtExcel);

                oledbconn.Close();
                sqlconn.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ImportExcelDatas1(string excelfilepath)
        {
            string myexceldataquery = "";
            string ssqltabletemp = "Tbl_DesPlanUpload";

            myexceldataquery = "select CUSTCODE,PONO,CUSTPARTNO,INVOICEQTY,SCHTYPE from [Sheet1$]";

            //string myexceldataquery = "select ItemCode,ItemName,Quantity,OperationCode,OperationName from [Sheet1$]";
            // string myexceldataquery = "select ItemCode,ItemName,Quantity from [Sheet1$]";
            try
            {
                string sexcelconnectionstring = @"provider=Microsoft.ACE.OLEDB.12.0;data source=" + excelfilepath + ";extended properties=" + "\"Excel 12.0 Xml;hdr=YES;IMEX=1\"";
                string sclearsql = "delete from " + ssqltabletemp;
                SqlConnection sqlconn = SW.SwotConnection();
                SqlCommand sqlcmd = new SqlCommand(sclearsql, sqlconn);
                sqlconn.Open();
                sqlcmd.ExecuteNonQuery();
                DataTable dtExcel = new DataTable();
                OleDbConnection oledbconn = new OleDbConnection(sexcelconnectionstring);
                OleDbDataAdapter dataAdapter = new OleDbDataAdapter(myexceldataquery, oledbconn);
                dataAdapter.Fill(dtExcel);
                SqlBulkCopy bulkcopy = new SqlBulkCopy(sqlconn);
                bulkcopy.DestinationTableName = ssqltabletemp;
                bulkcopy.WriteToServer(dtExcel);

                oledbconn.Close();
                sqlconn.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdPlan[1, 1]) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        TxtFilePath.Text = file;
                        FileExtension = Path.GetExtension(Convert.ToString(TxtFilePath.Text));
                        ImportExcelDatas(TxtFilePath.Text);
                    }

                    DataSet dt1 = new DataSet();
                    dt1 = BL.selectDespatchPlan("", "FillXcel", "", "", "", "", "", "");



                    int row = dt1.Tables[0].Rows.Count;
                    if (row > 0 && GrdPlan.Rows.Count > 0)
                    {

                        for (int j = 0; j < GrdPlan.Rows.Count - 1; j++)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                if (Convert.ToString(GrdPlan[j + 1, 5]) == dt1.Tables[0].Rows[i]["PONO"].ToString() && Convert.ToString(GrdPlan[j + 1, 9]) == dt1.Tables[0].Rows[i]["CUSTPARTNO"].ToString())
                                {
                                    GrdPlan[j + 1, 11] = dt1.Tables[0].Rows[i]["ASNQTY"].ToString();
                                }
                            }
                        }
                    }






                    //if (TxtFilePath.Text != "")
                    //{
                    //    DataTable excelDT;
                    //    excelDT = DTFromExcelFile(TxtFilePath.Text);

                    //    if (excelDT.Rows.Count < 1)
                    //    {

                    //        //excel empty
                    //        MessageBox.Show("Excel has No data");
                    //        excelDT.Rows.Clear();
                    //        TxtFilePath.Clear();
                    //        return;
                    //    }

                    //    if (excelDT.Rows.Count > GrdPlan.Rows.Count - 1)
                    //    {
                    //        string E = Convert.ToString(excelDT.Rows.Count);
                    //        string P = Convert.ToString(GrdPlan.Rows.Count - 1);
                    //        MessageBox.Show("Import Excel Data has more than Despatch Plan :- " + Environment.NewLine + "In Excel No Of Rows are : " + E + "" + Environment.NewLine + "In Despatch plan No Of Rows are :" + P + "  ");
                    //        excelDT.Rows.Clear();
                    //        TxtFilePath.Clear();
                    //        return;
                    //        //row count mismatch

                    //    }

                    //    //string Cust;
                    //    //List<String> CustomerCode = DTSelectDistinctValues(excelDT, "Customer Code");
                    //    //if (CustomerCode.Count > 1)
                    //    //{
                    //    //    // Customer 
                    //    //    MessageBox.Show("More than one customer in Excel Sheet");
                    //    //    excelDT.Rows.Clear();
                    //    //    TxtFilePath.Clear();
                    //    //    return;
                    //    //}
                    //    //else
                    //    //{
                    //    //    Cust = CustomerCode[0];
                    //    //    if (Cust != TxtCustCode.Text)
                    //    //    {
                    //    //        MessageBox.Show("Customer Code is mismatched :-" + Environment.NewLine + " Customer Code in Excel Sheet is " + Cust + " " + Environment.NewLine + " Customer in Despatch Plan is " + TxtCustCode.Text + "");
                    //    //        excelDT.Rows.Clear();
                    //    //        TxtFilePath.Clear();
                    //    //        return;
                    //    //    }
                    //    //}

                    //    String planDate = "";
                    //    DateTime Plan;
                    //    List<DateTime> lstDates = DTSelectDistinctDateTimeValues(excelDT, "Shipping Date");

                    //    if (lstDates.Count > 1)
                    //    {
                    //        //Dates Excess
                    //        MessageBox.Show("More than one Date in Excel Sheet");
                    //        excelDT.Rows.Clear();
                    //        TxtFilePath.Clear();
                    //        return;
                    //    }
                    //    else
                    //    {
                    //        Plan = lstDates[0];
                    //        if (Plan.ToString("dd/MM/yyyy") != TxtPlanDate.Text)
                    //        {
                    //            //Plan Dates Are Not Same
                    //            MessageBox.Show("Date is mismatched :-" + Environment.NewLine + " Date in Excel Sheet is " + Plan + "" + Environment.NewLine + " Date in Despatch Plan is " + TxtPlanDate.Text + "");
                    //            excelDT.Rows.Clear();
                    //            TxtFilePath.Clear();
                    //            return;
                    //        }
                    //    }

                    //    //If you do not have primarry keys then you will need to match up each column and then find the missing.
                    //    var matched = from table1 in excelDT.AsEnumerable()
                    //                  join table2 in planDT.AsEnumerable() on (table1.Field<string>("SA No.")).ToString() equals table2.Field<string>("CustPoNo")
                    //                  where table1.Field<string>("Material") == table2.Field<string>("CustomerPartNo")
                    //                  select table1;
                    //    var missing = from table1 in excelDT.AsEnumerable()
                    //                  where !matched.Contains(table1)
                    //                  select table1;
                    //    //var qry1 = excelDT.AsEnumerable().Select(a => new { MobileNo = a["Material"].ToString() });
                    //    //var qry2 = planDT.AsEnumerable().Select(b => new { MobileNo = b["CustomerPartNo"].ToString() });

                    //    //var exceptAB = qry1.Except(qry2);


                    //    if (missing.Any())
                    //    {
                    //        //WoNo - PartNo Mismatch
                    //        var arr = missing.ToArray();
                    //        String strError = "";
                    //        for (int i = 0; i < arr.Length; i++)
                    //        {
                    //            strError += arr[i].ItemArray[0] + "     " + arr[i].ItemArray[2] + Environment.NewLine;
                    //        }
                    //        //MessageBox.Show( "WoNo / PartNo Mistmatch");
                    //        MessageBox.Show(strError, "WoNo / PartNo Mistmatch");
                    //        excelDT.Rows.Clear();
                    //        TxtFilePath.Clear();
                    //        return;

                    //    }

                    //    for (int i = 1; i < GrdPlan.Rows.Count; i++)
                    //    {
                    //        String strWoNo = Convert.ToString(GrdPlan[i, 5]);
                    //        String strPartNo = Convert.ToString(GrdPlan[i, 9]);
                    //        String strNum = "0";
                    //        try
                    //        {
                    //            strNum = excelDT.AsEnumerable()
                    //                   .Where(r => ((string)r["SA No."]).ToString() == strWoNo && (string)r["Material"] == strPartNo)
                    //                  .Select(r => Double.Parse((string)r["Required Qty (Open Qty)"])).Sum().ToString();
                    //        }
                    //        catch (InvalidCastException castEx)
                    //        {
                    //            //strNum = excelDT.AsEnumerable()
                    //            //       .Where(r => ((double)r["SA No."]).ToString() == strWoNo && (string)r["Material"] == strPartNo)
                    //            //      .Select(r => (double)r["Required Qty (Open Qty)"]).Sum().ToString();
                    //            MessageBox.Show("Cannot Upload Excel. Data Format Is Invalid : " + castEx.Message);
                    //        }
                    //        GrdPlan[i, 11] = strNum;
                    //        //var newDataTable = (dt.AsEnumerable()
                    //        // .Where(r=> r.Field<string>("Mcode" == "123")
                    //        // .Select new 
                    //        //       {
                    //        //       stgId = r.Field<int>("stgId"),
                    //        //       fromdate = r.Field<DateTime>("fromdate"),
                    //        //       todate = r.Field<DateTime>("todate"),
                    //        //       colorCode = r.Field<int>("colorCode")
                    //        //       }).CopyToDataTable();
                    //    }

                    MessageBox.Show("Excel Sheet Uploaded Successfully");
                    //    }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Process the Despatch plan");
                }   //}
            }
            catch (Exception ex)
            {
                if(ex.Message.Contains("The Microsoft Jet database engine cannot open the file"))
                {
                    MessageBox.Show("The Excel Sheet Is Already Opened. Please Close All Open Instances Before Uploading");
                }
                else
                {
                MessageBox.Show(ex.Message);
                }
            }
        }

        private void BtnPreview_Click(object sender, EventArgs e)
        {
            if (TxtFilePath.Text != "")
            {
                //if (BtnSubmit.Text == "&Update")
                //{
                try
                {
                    System.Diagnostics.Process.Start(Convert.ToString(TxtFilePath.Text));
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
                // }

            }
        }

        /*
        static DataTable DTFromExcelFile(string path)
        {
            string header = "Yes";

            string pathOnly = Path.GetDirectoryName(path);
            string fileName = Path.GetFileName(path);

            string sql = @"SELECT * FROM [" + fileName + "]";

            using (OleDbConnection connection = new OleDbConnection(
                      @"Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + pathOnly +
                      ";Extended Properties=\"Text;HDR=" + header + ";FMT=Delimited\""))
            using (OleDbCommand command = new OleDbCommand(sql, connection))
            using (OleDbDataAdapter adapter = new OleDbDataAdapter(command))
            {
                DataTable dataTable = new DataTable();
                dataTable.Locale = System.Globalization.CultureInfo.CurrentCulture;
                adapter.Fill(dataTable);
                return dataTable;
            }
        }
        */

        //


        private static DataTable DTFromExcelFile(string csv_file_path)
        {
            DataTable csvData = new DataTable();
            try
            {
                using (Microsoft.VisualBasic.FileIO.TextFieldParser csvReader = new Microsoft.VisualBasic.FileIO.TextFieldParser(csv_file_path))
                {
                    csvReader.SetDelimiters(new string[] { "," });
                    csvReader.HasFieldsEnclosedInQuotes = true;
                    string[] colFields = csvReader.ReadFields();
                    foreach (string column in colFields)
                    {
                        DataColumn datecolumn = new DataColumn(column);
                        datecolumn.AllowDBNull = true;
                        csvData.Columns.Add(datecolumn);
                    }
                    while (!csvReader.EndOfData)
                    {
                        string[] fieldData = csvReader.ReadFields();
                        //Making empty value as null
                        for (int i = 0; i < fieldData.Length; i++)
                        {
                            if (fieldData[i] == "")
                            {
                                fieldData[i] = null;
                            }
                        }
                        csvData.Rows.Add(fieldData);
                    }
                }
            }
            catch (Exception ex)
            {
            }
            return csvData;
        }

        //

        //public static DataTable DTFromExcelFile(string excelPath)
        //{
        //    System.Data.DataTable Schemadt = null;

        //    try
        //    {
        //        OleDbConnection oledbConn = new OleDbConnection();
        //        if (Path.GetExtension(excelPath) == ".xls")
        //        {
        //            oledbConn = new OleDbConnection("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + excelPath + ";Extended Properties=\"Excel 8.0;HDR=Yes;IMEX=2\"");
        //        }
        //        else if (Path.GetExtension(excelPath) == ".xlsx")
        //        {
        //            oledbConn = new OleDbConnection(@"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + excelPath + ";Extended Properties='Excel 12.0;HDR=YES;IMEX=1;';");
        //        }
        //        //
        //        oledbConn.Open();
        //        /**/
        //        Schemadt = oledbConn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, null);
        //        if (Schemadt == null)
        //        {
        //            return null;
        //        }
        //        string userSheetName = Schemadt.Rows[0]["TABLE_NAME"].ToString();
        //        /**/
        //        OleDbCommand cmd = new OleDbCommand(); ;
        //        OleDbDataAdapter oleda = new OleDbDataAdapter();
        //        DataSet ds = new DataSet();
        //        cmd.Connection = oledbConn;
        //        cmd.CommandType = CommandType.Text;
        //        cmd.CommandText = "SELECT * FROM [" + userSheetName + "]";
        //        oleda = new OleDbDataAdapter(cmd);
        //        oleda.Fill(ds);
        //        oledbConn.Close();
        //        return ds.Tables[0];
        //    }
        //    catch (Exception ex)
        //    {
        //        //MessageBox.Show(ex.StackTrace.ToString(), ex.Message, MessageBoxButtons.OK);
        //        return null;
        //    }
        //}
        public static List<string> DTSelectDistinctValues(DataTable dt, string columnName)
        {
            try
            {
                return dt.AsEnumerable()
                         .Select(dr => dr.Field<string>(columnName).ToUpper()).Distinct().ToList();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.StackTrace.ToString(), ex.Message, MessageBoxButtons.OK);
                return new List<string>();
            }
        }

        public static List<DateTime> DTSelectDistinctDateTimeValues(DataTable dt, string columnName)
        {
            //try
            //{
            //    return dt.AsEnumerable()
            //             .Select(dr => dr.Field<DateTime>(columnName)).Distinct().ToList();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.StackTrace.ToString(), ex.Message, MessageBoxButtons.OK);
            //    return new List<DateTime>();
            //}
            try
            {
                return dt.AsEnumerable()
                         .Select(dr => DateTime.ParseExact(dr.Field<String>(columnName), "dd.MM.yyyy", System.Globalization.CultureInfo.InvariantCulture)).Distinct().ToList();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.StackTrace.ToString(), ex.Message, MessageBoxButtons.OK);
                return new List<DateTime>();
            }
        }

        private void GrdPlan_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if ((GrdPlan.MouseCol > 0) && (GrdPlan.MouseRow > 0))
            {
                if (GrdPlan.ColSel == 3)
                {
                    if (TxtCustCode.Text == "")
                    {
                        MessageBox.Show("Enter Customer Code", SW.strCompanyName);
                        return;
                    }

                    Callsearch("WoNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                    FrmV.Show(this);
                }
                if (GrdPlan.ColSel == 1)
                {
                    if (TxtCustCode.Text == "")
                    {
                        MessageBox.Show("Enter Customer Code", SW.strCompanyName);
                        return;
                    }

                    Callsearch("Schedule");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                    FrmV.Show(this);
                }
            }
        }

        private void GrdPlan_KeyDown_1(object sender, KeyEventArgs e)
        {

        }

        private void GrdPlan_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((GrdPlan.MouseCol > 0) && (GrdPlan.MouseRow > 0))
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdPlan.ColSel == 3)
                    {
                        if (TxtCustCode.Text == "")
                        {
                            MessageBox.Show("Enter Customer Code", SW.strCompanyName);
                            return;
                        }

                        Callsearch("WoNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                        FrmV.Show(this);
                    }
                    if (GrdPlan.ColSel == 1)
                    {
                        if (TxtCustCode.Text == "")
                        {
                            MessageBox.Show("Enter Customer Code", SW.strCompanyName);
                            return;
                        }

                        Callsearch("Schedule");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                        FrmV.Show(this);
                    }
                }
            }
        }

        private void ChkSemiFinished_CheckedChanged(object sender, EventArgs e)
        {
            //if (ChkSemiFinished.Checked == true)
            //{
            //    TxtFromDate.Enabled = false;
            //    TxtToDate.Enabled = false;
            //    BtnProcess.Enabled = false;
            //    GrdPlan.Rows.Count = 1;
            //    GrdPlan.Rows.Count = 2;
            //    label6.Visible = true;
            //    TxtItemCode.Visible = true;
            //    label5.Visible = true;


            //}
            //else
            //{
            //    TxtFromDate.Enabled = true;
            //    TxtToDate.Enabled = true;
            //    BtnProcess.Enabled = true;
            //    GrdPlan.Rows.Count = 1;
            //    GrdPlan.Rows.Count = 2;
            //}
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            try
            {
                label5.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            label5.Visible = false;
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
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
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DespatchPlan");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnAutoGen_Click(object sender, EventArgs e)
        {
            try
            {

                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Code Is Empty");
                    return;
                }
                if (TxtCustCode.Text == "")
                {
                    MessageBox.Show("Customer Code Is Empty");
                    return;
                }
             

                if (TxtFromDate.Text == "")
                {
                    MessageBox.Show("From Date Is Empty");
                    return;
                }
                if (TxtToDate.Text == "")
                {
                    MessageBox.Show("To Date Is Empty");
                    return;
                }
                

                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtFilePath1.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtFilePath1.Text));
                    ImportExcelDatas1(TxtFilePath1.Text);
                

           
                GrdPlan.Rows.Count = 1;
                DataSet DS = new DataSet();
                DS = BL.selectDespatchPlan("", "AutoShNo", TxtAccYear.Text , TxtCustCode.Text , TxtFrom.Text ,TxtTo.Text , "", "");             
                int row = DS.Tables[0].Rows .Count;
                if ((row > 0) && (Convert.ToInt32(DS.Tables[0].Rows[0]["PONO"]) > 0))
                {
                    row = Convert.ToInt32(DS.Tables[0].Rows[0]["PONO"]);
                    for (int i = 0; i < row; i++)
                    {
                        FillAuto(TxtCustCode.Text, DS.Tables[0].Rows[0]["PONO"].ToString(), "", Convert.ToString(i + 1).ToString());
                        StrAction = "Save";
                       // AutoInsertTable("Insert");


                    }
                    MessageBox.Show("Excel Sheet Uploaded Successfully");
                    TxtFilePath1.Text = "";
                }
                }
            }



            catch (Exception ex)
            {
                if (ex.Message.Contains("The Microsoft Jet database engine cannot open the file"))
                {
                    MessageBox.Show("The Excel Sheet Is Already Opened. Please Close All Open Instances Before Uploading");
                }
                else
                {
                    MessageBox.Show(ex.Message);
                }
            }
        }
        private void FillAuto(String Custcode, string wono, string PartNo, String PlanNo)
        {
            int RowCount = GrdPlan.RowSel;
            RowCount = GrdPlan.Rows.Count;

            DataSet DS2 = new DataSet();
            DS2 = BL.selectDespatchPlan(PlanNo, "Autowono", TxtAccYear.Text, TxtCustCode.Text, TxtFromDate.Text, TxtToDate.Text, "", PlanNo);  
           // DS2 = BL.selectDespatchPlan("Autowono", "Autowono", "", "", "", "", "", "");
            if (DS2.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < DS2.Tables[0].Rows.Count; i++)
                {
                    GrdPlan.Rows.Add();
                     GrdPlan[i + 1, 1] = DS2.Tables[0].Rows[i]["MonthSchNo"].ToString();
                    if (DS2.Tables[0].Rows[i]["ScheduleDate"] == DBNull.Value)
                    {
                        GrdPlan[i + 1, 2] = "";
                    }
                    else
                    {
                        GrdPlan[i + 1, 2] = Convert.ToDateTime(DS2.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdPlan[i + 1, 3] = DS2.Tables[0].Rows[i]["WoNo"].ToString();
                    if (DS2.Tables[0].Rows[i]["WoDate"] == DBNull.Value)
                    {
                        GrdPlan[i + 1, 4] = "";
                    }
                    else
                    {
                        GrdPlan[i + 1, 4] = Convert.ToDateTime(DS2.Tables[0].Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdPlan[i + 1, 5] = DS2.Tables[0].Rows[i]["CustPoNo"].ToString();
                    if (DS2.Tables[0].Rows[i]["CustPoDate"] == DBNull.Value)
                    {
                        GrdPlan[i + 1, 6] = "";
                    }
                    else
                    {
                        GrdPlan[i + 1, 6] = Convert.ToDateTime(DS2.Tables[0].Rows[i]["CustPoDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdPlan[i + 1, 7] = DS2.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdPlan[i + 1, 8] = DS2.Tables[0].Rows[i]["PartName"].ToString();
                    GrdPlan[i + 1, 9] = DS2.Tables[0].Rows[i]["CustomerPartNo"].ToString();

                    GrdPlan[i + 1, 10] = DS2.Tables[0].Rows[i]["Qty"].ToString();
                    GrdPlan[i + 1, 11] = DS2.Tables[0].Rows[i]["PQty"].ToString();
                    GrdPlan[i + 1, 13] = 0.00;
                    GrdPlan[i + 1, 14] = 0.00;
                    GrdPlan[i + 1, 15] = 0.00;
                    if (DS2.Tables[0].Rows[i]["ScheduleDate"] == DBNull.Value)
                    {
                        GrdPlan[i + 1, 16] = "";
                    }
                    else
                    {
                        GrdPlan[i + 1, 16] = Convert.ToDateTime(DS2.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                    }
                   

                   
                  


                }


            }
            SW.SWRowHeaderNocomp(GrdPlan);

        }
        private void AutoInsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            String com = TxtLocationCode.Text + TxtPlanNo.Text + "/" + TxtAccYear.Text;
            if (StrAction == "Update")
            {
                com = TxtLocationCode.Text + TxtPlanNo.Text + "/" + TxtAccYear.Text;
            }

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PlanNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ScheduleNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ScheduleDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("WoNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("WoDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerOrderNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerOrderDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("ScheduleQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("PlanQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("FinishedQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("WIPQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("SCQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("DeliveryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Urgent", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdPlan.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                if (Convert.ToDouble(GrdPlan[i + 1, 11]) > 0)
                {
                    DRow["PlanNo"] = Convert.ToString(com);
                    DRow["ScheduleNo"] = Convert.ToString(GrdPlan[i + 1, 1]);
                    DRow["ScheduleDate"] = Convert.ToString(GrdPlan[i + 1, 2]);
                    DRow["WoNo"] = Convert.ToString(GrdPlan[i + 1, 3]);
                    DRow["Wodate"] = Convert.ToString(GrdPlan[i + 1, 4]);
                    DRow["CustomerOrderNo"] = Convert.ToString(GrdPlan[i + 1, 5]);
                    DRow["CustomerOrderDate"] = Convert.ToString(GrdPlan[i + 1, 6]);
                    DRow["PartNo"] = Convert.ToString(GrdPlan[i + 1, 7]);
                    DRow["PartName"] = Convert.ToString(GrdPlan[i + 1, 8]);

                    DRow["ScheduleQuantity"] = Convert.ToString(GrdPlan[i + 1, 10]);

                    DRow["PlanQuantity"] = Convert.ToString(GrdPlan[i + 1, 11]);
                    DRow["FinishedQuantity"] = Convert.ToString(GrdPlan[i + 1, 13]);
                    DRow["WIPQuantity"] = Convert.ToString(GrdPlan[i + 1, 14]);
                    DRow["SCQuantity"] = Convert.ToString(GrdPlan[i + 1, 15]);
                    DRow["DeliveryDate"] = Convert.ToString(GrdPlan[i + 1, 16]);
                    if (Convert.ToBoolean(GrdPlan[i + 1, 17]) == true)
                    {
                        DRow["Urgent"] = "1";
                    }
                    else
                    {
                        DRow["Urgent"] = "0";
                    }
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }

            String Semi = "0";
            if (ChkSemiFinished.Checked == true)
            {
                Semi = "1";
            }
            else
            {
                Semi = "0";
            }
            DtAllocate1 = DtData1;
            if (GrdPlan.Rows.Count - 1 > 0 && DtData.Rows.Count >0)
            {

                DtInsert = BL.DespatchPlan(com.ToString(), TxtPlanDate.Text, TxtPlanNo.Text, TxtAccYear.Text, TxtCustCode.Text, TxtCustName.Text,
                TxtFromDate.Text, TxtToDate.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                Type, DtAllocate, DtAllocate1, TxtLocationCode.Text, Semi);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    DtData1.Rows.Clear();
                    DtData.Rows.Clear();
                    GrdPack.Rows.Clear();
                    GrdPlan.Rows.Count = 1;
                    GrdPlan.Rows.Count = 2;
                    StrAction = "Save";
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            else
            {
                MessageBox.Show("Excel  Data Mismatch ");
            }
        }

        private void GrdPlan_Validated(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdPlan.Rows.Count - 1; i++)
                {
                    if (GrdPlan.ColSel >= 8)
                    {
                        Double PlanQty = 0.00, StockQty = 0.00;
                        Double SchQty = Convert.ToDouble(GrdPlan[i + 1, 10]);
                        if (Convert.ToString(GrdPlan[i + 1, 11]) == "")
                        {
                            PlanQty = 0.00;
                        }
                        else
                        {
                            PlanQty = Convert.ToDouble(GrdPlan[i + 1, 11]);
                        }
                        if (Convert.ToString(GrdPlan[i + 1, 13]) == "")
                        {
                            StockQty = 0.00;
                        }
                        else
                        {
                            StockQty = Convert.ToDouble(GrdPlan[i + 1, 13]);
                        }
                        if (SchQty < PlanQty && SchQty > 0)
                        {
                            MessageBox.Show("Plan Quantity can not be greater then Schedule quantity", SW.strCompanyName);
                            GrdPlan[i + 1, 11] = "0.00";
                        }
                        //else if (PlanQty > StockQty)
                        //{
                        //    MessageBox.Show("Plan Quantity can not be greater then Stock quantity", SW.strCompanyName);
                        //    GrdPlan[i + 1, 10] = "0.00";
                        //}
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFindPartNo_TextChanged(object sender, EventArgs e)
        {
            //    try
            //    {
            //        String PartNo, Partno1, OrderNo;
            //        Digit();
            //        int count = 0;
            //        for (int i = 0; i < GrdPlan.Rows.Count - 1; i++)
            //        {
            //            PartNo = Convert.ToString(GrdPlan[i + 1, 9]);
            //            Partno1 = Convert.ToString(GrdPlan[i + 1, 7]);
            //            OrderNo = Convert.ToString(GrdPlan[i + 1, 5]);
            //            if ((PartNo).ToUpper() == (TxtFindPartNo.Text).ToUpper())
            //            {
            //                GrdPlan.Select(i + 1, 9);
            //                count = count + 1;
            //                return;
            //            }
            //            else if ((Partno1).ToUpper() == (TxtFindPartNo.Text).ToUpper())
            //            {
            //                GrdPlan.Select(i + 1, 7);
            //                count = count + 1;
            //                return;
            //            }
            //            else if ((OrderNo).ToUpper() == (TxtFindPartNo.Text).ToUpper())
            //            {
            //                GrdPlan.Select(i + 1, 5);
            //                count = count + 1;
            //                return;
            //            }

            //        }
            //        //if (count == 0)
            //        //{
            //        //    MessageBox.Show("Enter Text not in Despatch Plan");
            //        //    return;
            //        //}
            //    }
            //    catch (Exception ex)
            //    {
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            

            try
            {
                string itemCodeInput = TxtFindPartNo.Text.Trim().ToUpper();

                // Create or get highlight style
                CellStyle cs = GrdPlan.Styles["Highlight"];
                if (cs == null)
                {
                    cs = GrdPlan.Styles.Add("Highlight");
                    cs.BackColor = Color.LightGreen;
                    cs.ForeColor = Color.Black;
                }

                // Clear previous highlights
                for (int row = GrdPlan.Rows.Fixed; row < GrdPlan.Rows.Count; row++)
                {
                    for (int col = GrdPlan.Cols.Fixed; col < GrdPlan.Cols.Count; col++)
                    {
                        GrdPlan.SetCellStyle(row, col, (string)null); // remove highlight
                    }
                }

                // Skip matching if no input
                if (string.IsNullOrWhiteSpace(itemCodeInput))
                    return;

                int firstMatchRow = -1;

                // Highlight matching rows
                for (int row = GrdPlan.Rows.Fixed; row < GrdPlan.Rows.Count; row++)
                {
                    string cellItem = Convert.ToString(GrdPlan[row, 7]).Trim().ToUpper();
                    string cellCustPartNo = Convert.ToString(GrdPlan[row, 9]).Trim().ToUpper();
                    string cellOrderNo = Convert.ToString(GrdPlan[row, 5]).Trim().ToUpper();

                    if (cellItem.Contains(itemCodeInput) || cellCustPartNo.Contains(itemCodeInput) || cellOrderNo.Contains(itemCodeInput))
                    {
                        for (int col = GrdPlan.Cols.Fixed; col < GrdPlan.Cols.Count; col++)
                        {
                            GrdPlan.SetCellStyle(row, col, cs);
                        }

                        if (firstMatchRow == -1)
                            firstMatchRow = row;
                    }
                }

                // Scroll to the first match
                if (firstMatchRow != -1)
                {
                    GrdPlan.Select(firstMatchRow, 9);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

    }  
}
