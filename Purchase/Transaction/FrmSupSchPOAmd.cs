using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmSupSchPOAmd : Form
    {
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

        SWOTCommonNew SW = new SWOTCommonNew();       
        Blayer BL = new Blayer();
        String StrAction,ErrorResult;
        int _intIncNo;
        int Month;
        int app = 0;
        string Data = "0";
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        DataTable PageDt = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataRow DRow1;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
       
        public FrmSupSchPOAmd()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            int CurrentRow = FlexGrdSuppSchAmd.Row;
            FlexGrdSuppSchAmd[CurrentRow, 7] = "Click";
        }
        public FrmSupSchPOAmd(string ScheduleNo = "")
         {
            InitializeComponent();
            lblApprovalStatus.Visible = false;
            cmbApprovalStatus.Visible = false;
            CmbStatus.Text = "Pending";
            DtData2.Columns.Add(new DataColumn("PoAmdNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ScheduleNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
            DtData2.Columns.Add(new DataColumn("PurchaseIndentNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData2.Columns.Add(new DataColumn("RowNo", typeof(int)));
            if (!String.IsNullOrEmpty(ScheduleNo))
            {
                TbCtrlSuppSchAmnd.TabPages.Remove(Edit);
                //label49.Visible = true;
                //CmbStatus.Visible = true;
                StrAction = "Approve";
                BtnSubmit.Text = "&Approve";

                DisplayHeaderTable("SelectHd", ScheduleNo);
                string sp = Convert.ToString(ScheduleNo);
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtAmendNo.Text = TxtLocationCode.Text + sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                TxtAccYear.Text = sps[1];
                DisplayDtTable("SelectDt", ScheduleNo);
                DisplayInner("SelectDtInner", ScheduleNo);
                TxtPONo.ReadOnly = true;
                TxtRemarks.ReadOnly = true;
                this.DTPDUE.Enabled = false;
                this.DTPFrom.Enabled = false;
                this.DTPTo.Enabled = false;
                FlexGrdSuppSchAmd.Enabled = false;
                Cmbmonth.Enabled = false;
                TxtYear.Enabled = false;
                app = 1;
                if (BtnSubmit.Text == "&Update")
                {
                    if (CmbStatus.Text == "Approved")
                    {
                        CmbStatus.BackColor = Color.Green;
                        CmbStatus.SelectedItem = false;
                    }
                    else if (CmbStatus.Text == "Not Approved")
                    {
                        CmbStatus.BackColor = Color.OrangeRed;
                    }
                    else if (CmbStatus.Text == "Pending")
                    {
                        CmbStatus.BackColor = Color.Red;
                    }
                }
                label49.Visible = true;
                CmbStatus.Visible = true;
                CmbStatus.Text = "Approved";
               Data = "1";

            }
         }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit" && !string.IsNullOrEmpty(TxtLocationCode.Text))
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_SupSchAmdHd", "Inc_No", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear,TxtLocationCode.Text);
                TxtAmendNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtAmendDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }
        public void call()
        {
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
        }
        public void Callsearch(string _strOpt)
        {
                        
                switch (_strOpt)
                {
                    case "CustSch":
                        SW.SWComSearch("PurchaseCallSearch", "SUPSCHPOAMDCUSTSCH", "CustSch", TxtLocationCode.Text, MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                        break;

                    case "SchAmd":
                        SW.SWComSearch("PurchaseCallSearch", "SUPSCHPOAMDSCHAMD", "SchAmd", MdlAuto.StrAccYear, txtLocCode.Text, txtSupCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, TxtScheduleMonth.Text, "", "");
                           break;
                    case "SLocation":
                           SW.SWComSearch("PurchaseCallSearch", "SUPSCHPOAMDSLOCATION", "SLocation", MdlAuto.StrAccYear, TxtSAmdNo.Text, txtSupCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, TxtScheduleMonth.Text, "", "");
                           break;
                    case "SSupplier":
                           SW.SWComSearch("PurchaseCallSearch", "SUPSCHPOAMDSSUPPLIER", "SSupplier", MdlAuto.StrAccYear, TxtSAmdNo.Text, txtLocCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, TxtScheduleMonth.Text, "", "");
                         
                         break;
                    case "SubItem":
                         SW.SWComSearch("PurchaseCallSearch", "SUPSCHPOITEM", "SubItem", MdlAuto.StrAccYear, TxtSAmdNo.Text, txtSupCode.Text, TxtFrom.Text, TxtTo.Text, txtLocCode.Text, TxtScheduleMonth.Text, "", "");
                         break;
                    case "SCheduleMonthAmd":
                         SW.SWComSearch("PurchaseCallSearch", "SUPSCHPOMONTHNAME", "SCheduleMonthAmd", MdlAuto.StrAccYear, TxtSAmdNo.Text, txtSupCode.Text, TxtFrom.Text, TxtTo.Text, txtLocCode.Text, "", "", "");
                         break;

                    case "Location":
                         SW.SWComSearch("PurchaseCallSearch", "SUPSCHPOAMDLOCATION", "Location",MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;

                    case "PONOITEM":
                        SW.SWComSearch("PurchaseCallSearch", "PONOITEM", "PONOITEM", TxtPONo.Text, "", "", "", "", "", "", "", "");
                        break;
               }
           
        }
             
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
           
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "SchAmd":                        
                        TxtSAmdNo.Text = FrmViewNew.listvar;
                        TxtSAmdNo.ForeColor = Color.Black;
                        break;
                    case "SCheduleMonthAmd":
                        TxtScheduleMonth.Text = FrmViewNew.listvar;
                        //TxtSAmdNo.ForeColor = Color.Black;
                        break;
                    case "SLocation":
                        txtLocCode.Text = FrmViewNew.listvar;
                        txtLocName.Text = FrmViewNew.ListSubVar;
                        txtLocCode.ForeColor = Color.Black;
                        break;
                    case "SSupplier":
                        txtSupCode.Text = FrmViewNew.listvar;
                      txtSupName.Text = FrmViewNew.ListSubVar;
                      txtSupName.ForeColor = Color.Black;
                        break;

                    case "PONOITEM":

                        int RowCount = FlexGrdSuppSchAmd.Rows.Count;
                        if ((FlexGrdSuppSchAmd.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReapted(FlexGrdSuppSchAmd, FrmViewNew.listvar, 1))
                        {
                            RowCount = FlexGrdSuppSchAmd.Rows.Count;
                            FlexGrdSuppSchAmd[RowCount - 1, 1] = FrmViewNew.listvar;
                            FlexGrdSuppSchAmd[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                            FlexGrdSuppSchAmd[RowCount - 1, 3] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            FlexGrdSuppSchAmd[RowCount - 1, 4] = FrmViewNew.ListSubVar1;
                            
                            FlexGrdSuppSchAmd[RowCount - 1, 5] = FrmViewNew.ListSubVar2;
                            FlexGrdSuppSchAmd[RowCount - 1, 7] = "Click";
                            FlexGrdSuppSchAmd[RowCount - 1, 8] = FrmViewNew.ListSubVar3;
                           // FlexGrdSuppSchAmd[RowCount - 1, 8] = FrmViewNew.ListSubVar4; 
                           
                        }

                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlexGrdSuppSchAmd);
                    }
                    else
                    {
                        int selectedRow = FlexGrdSuppSchAmd.Row;
                        if (SW.SWFlexGridCheckReapted(FlexGrdSuppSchAmd, FrmViewNew.listvar, 1))
                        {

                            FlexGrdSuppSchAmd[selectedRow, 1] = FrmViewNew.listvar;
                            FlexGrdSuppSchAmd[selectedRow, 2] = FrmViewNew.ListSubVar;
                            FlexGrdSuppSchAmd[selectedRow, 3] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            FlexGrdSuppSchAmd[selectedRow, 4] = FrmViewNew.ListSubVar1;
                            FlexGrdSuppSchAmd[selectedRow, 5] = FrmViewNew.ListSubVar2;
                            FlexGrdSuppSchAmd[RowCount - 1, 7] = "Click";
                            FlexGrdSuppSchAmd[RowCount - 1, 8] = FrmViewNew.ListSubVar3;
                           // FlexGrdSuppSchAmd[RowCount - 1, 8] = FrmViewNew.ListSubVar4; 
                         }
                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlexGrdSuppSchAmd);
                    }
                            break;

                    case "CustSch":                       
                        TxtScheduleNo.Text = FrmViewNew.listvar;
                        TxtScheduleDate.Text = (Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy"));
                        TxtSuppCode.Text = FrmViewNew.ListSubVar1;
                        TxtSuppName.Text = FrmViewNew.ListSubVar2;
                        TxtPONo.Text = FrmViewNew.ListSubVar3;
                        txtPODt.Text = (Convert.ToDateTime(FrmViewNew.ListSubVar4).ToString("dd/MM/yyyy"));
                        Cmbmonth.Text = SW.SWGet_Name("ScheduleMonth", "Tbl_SupplierScheduleHd", "ScheduleNo", FrmViewNew.listvar);
                        DTPFrom.Text = SW.SWGet_Name("EffictivefromDate", "Tbl_SupplierScheduleHd", "ScheduleNo", FrmViewNew.listvar);
                        DTPTo.Text = SW.SWGet_Name("EffictiveToDate", "Tbl_SupplierScheduleHd", "ScheduleNo", FrmViewNew.listvar);
                        textBox3.Text = SW.SWGet_Name("PlaceofDispatch", "tbl_posupplierhd", "PoNo", TxtPONo.Text);
                        textBox4.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", textBox3.Text);  
                        int count = 0;
                        SqlConnection con = new SqlConnection();
                        con = SW.SwotConnection();
                        DataSet DS = new DataSet();
                        SqlDataAdapter SDA = new SqlDataAdapter("select count(*) as 'Ret' from Tbl_SupSchAmdHd where SchNo='" + TxtScheduleNo.Text + "'", con);
                        SDA.Fill(DS, "Tbl_SupSchAmdHd");
                        if(DS.Tables[0].Rows.Count>0)
                        {
                            if (DS.Tables[0].Rows[0]["Ret"] == DBNull.Value)
                            {
                                count = 1;
                            }
                            else
                            {
                                count = Convert.ToInt32(DS.Tables[0].Rows[0]["Ret"].ToString());
                                count += 1;
                            }
                        }

                        TxtRevisionNo.Text = count.ToString();

                       DisplayHeaderSchdule(FrmViewNew.listvar);

                       //DataSet dt = new DataSet();
                       //dt = BL.Purchasesettingscreenselectdt("SelectSuppAuto", "");
                       //int row1 = dt.Tables[0].Rows.Count;
                       //if (row1 > 0)
                       //{
                           //if (Convert.ToInt32(dt.Tables[0].Rows[0]["SupplieritemAuto"]) == 1)
                           //{
                       
                               DataTable DT = BL.SuppSchAmdselect("ViwSupSchAmd", FrmViewNew.listvar, "", "", "", "", "", "", "", "");
                               FlexGrdSuppSchAmd.Rows.Count = 1;
                       
                               if (DT.Rows.Count > 0)
                               {
                                   for (int i = 0; i < DT.Rows.Count; i++)
                                   {
                                       FlexGrdSuppSchAmd.Rows.Add();
                                       FlexGrdSuppSchAmd[i + 1, 1] = DT.Rows[i]["ItemCode"].ToString();
                                       FlexGrdSuppSchAmd[i + 1, 2] = DT.Rows[i]["ItemName"].ToString();
                                       FlexGrdSuppSchAmd[i + 1, 3] = DT.Rows[i]["CustomerPartNo"].ToString();
                                       FlexGrdSuppSchAmd[i + 1, 4] = DT.Rows[i]["POQty"].ToString();
                                       FlexGrdSuppSchAmd[i + 1, 5] = DT.Rows[i]["ScheduleQty"].ToString();
                                       FlexGrdSuppSchAmd[i + 1, 6] = DT.Rows[i]["ScheduleQty"].ToString();
                                       FlexGrdSuppSchAmd[i + 1, 8] = DT.Rows[i]["Uom"].ToString();
                                       FlexGrdSuppSchAmd[i + 1, 9] = SW.SWGet_NameTwo("Remarks", "Tbl_SupplierScheduleDt", "ScheduleNo", TxtScheduleNo.Text, "ItemCode", Convert.ToString(FlexGrdSuppSchAmd[i + 1, 1]));
                                       FlexGrdSuppSchAmd[i + 1, 7] = "Click";
                       
                                   }
                                   SW.SWRowHeaderNoComp(FlexGrdSuppSchAmd);
                               }
                               DataTable DTnew = BL.SuppSchAmdselect("ViwSupSchAmdInner", FrmViewNew.listvar, "", "", "", "", "", "", "", "");
                               GrdSchAmdDt.Rows.Clear();
                               if (DTnew.Rows.Count > 0)
                               {
                                   //for (int i = 0; i < DT.Rows.Count; i++)
                                   //{
                                   //    GrdSchAmdDt.Rows.Add();
                                   //    GrdSchAmdDt.Rows[i].Cells[0].Value = Convert.ToDateTime(DT.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                                   //    GrdSchAmdDt.Rows[i].Cells[1].Value = DT.Rows[i]["ScheduleQty"].ToString();
                                   DtData2 = DTnew.Copy();
                                   //}
                                   //SW.SWRowHeaderNo(GrdSchAmdDt);
                               }
                               Cmbmonth.Focus();
                               for (int i = 1; i < FlexGrdSuppSchAmd.Rows.Count; i++)
                               {
                                   Amount(i);
                               }

                           //}
                      // }
                    break;

                    case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    TxtScheduleNo.Focus();
                    break;

                    case "SubItem":
                    TxtItemCode.Text = FrmViewNew.listvar;
                    TxtItemName.Text = FrmViewNew.ListSubVar;
                    break;


                }
            
        }

        public void DisplayDtTable(string FlagType, string SchAmdNo)
        {

            DataTable DT = BL.SuppSchAmdselect("SelectDt", SchAmdNo, "", "", "", "","","","","");

            if (DT.Rows.Count > 0)
            {
                DataTable DS1 = BL.SuppSchAmdselect("SelectDifference", TxtScheduleNo.Text, "", "", "", "", "", "", "", "");
                FlexGrdSuppSchAmd.Rows.Count = 1;
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlexGrdSuppSchAmd.Rows.Add();
                
                    if (DS1.Rows.Count > 0)
                    {
                        for (int j = 0; j < DS1.Rows.Count; j++)
                        {
                            if (Convert.ToString(DS1.Rows[j]["ItemCode"]) == Convert.ToString(DT.Rows[i]["ItemCode"]))
                            {
                                CellStyle cs = FlexGrdSuppSchAmd.Styles.Add("First");
                                cs.BackColor = Color.Violet;
                                FlexGrdSuppSchAmd.Rows[i + 1].Style = cs;
                            }

                        }
                    }

                    FlexGrdSuppSchAmd[i + 1, 1] = DT.Rows[i]["ItemCode"].ToString();
                    FlexGrdSuppSchAmd[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                    //FlexGrdSuppSchAmd[i + 1, 3] = DT.Rows[i]["CustomerPartNo"].ToString();
                    if (Convert.ToString(DT.Rows[i]["CustomerPartNo"]) == "" || Convert.ToString(DT.Rows[i]["CustomerPartNo"]) == null)
                    {
                        FlexGrdSuppSchAmd[i + 1, 3] = SW.SWGet_Name("CustomerpartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                    }
                    else
                    {
                        FlexGrdSuppSchAmd[i + 1, 3] = DT.Rows[i]["CustomerPartNo"].ToString();
                    }
                    FlexGrdSuppSchAmd[i + 1, 4] = DT.Rows[i]["POQty"].ToString();
                    FlexGrdSuppSchAmd[i + 1, 5] = DT.Rows[i]["ScheduleQty"].ToString();
                    FlexGrdSuppSchAmd[i + 1, 6] = DT.Rows[i]["AmendmentQty"].ToString();
                    FlexGrdSuppSchAmd[i + 1, 8] = DT.Rows[i]["UOM"].ToString();
                    FlexGrdSuppSchAmd[i + 1, 9] = DT.Rows[i]["Remarks"].ToString();
                    FlexGrdSuppSchAmd[i + 1, 10] = DT.Rows[i]["Amount"].ToString();
                    FlexGrdSuppSchAmd[i + 1, 7] = "Click";
                }
            }
            SW.SWRowHeaderNoComp(FlexGrdSuppSchAmd);   
            
        }

        public void DisplayHeaderTable(string FlagType, string SchAmdNo)
        {

            DataTable DT = BL.SuppSchAmdselect("SelectHd", SchAmdNo, "", "", "", "","","","","");
            if (DT.Rows.Count > 0)
            {
                TxtAmendDate.Text = Convert.ToDateTime(DT.Rows[0]["SchAmdDt"]).ToString("dd/MM/yyyy");
                TxtScheduleNo.Text = DT.Rows[0]["SchNo"].ToString();
                TxtScheduleDate.Text = (Convert.ToDateTime(SW.SWGet_Name("ScheduleDate", "Tbl_SupplierScheduleHd", "ScheduleNo", DT.Rows[0]["SchNo"].ToString())).ToString("dd/MM/yyyy"));
                TxtSuppCode.Text = DT.Rows[0]["SuppCode"].ToString();
                TxtSuppName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[0]["SuppCode"].ToString());
                TxtPONo.Text = DT.Rows[0]["PONO"].ToString();
                if (Convert.ToString(DT.Rows[0]["DueDate"]) == "")
                {
                    DTPDUE.Text = "";
                }
                else
                {
                    DTPDUE.Text = Convert.ToDateTime(DT.Rows[0]["DueDate"]).ToString("dd/MM/yyyy");
                }
                txtPODt.Text = (Convert.ToDateTime(SW.SWGet_Name("PoDate", "Tbl_POSupplierHd", "PoNo", DT.Rows[0]["PONO"].ToString())).ToString("dd/MM/yyyy"));
                TxtYear.Text = DT.Rows[0]["Schyear"].ToString();
                Cmbmonth.Text = SW.ComboboxEdit(DT.Rows[0]["SchMonth"].ToString());
                
                TxtRemarks.Text = DT.Rows[0]["Remarks"].ToString();
                TxtRevisionNo.Text = DT.Rows[0]["RevisionNo"].ToString();
                TxtLocationCode.Text = SW.SWGet_NameTwo("LocationCode", "Tbl_SupSchAmdHd", "SchAmdNo", SchAmdNo, "SuppCode", DT.Rows[0]["SuppCode"].ToString());

                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                if (Convert.ToString(DT.Rows[0]["EffictivefromDate"]) == "")
                {
                    DTPFrom.Text = "";
                }
                else
                {
                    DTPFrom.Text = Convert.ToDateTime(DT.Rows[0]["EffictivefromDate"]).ToString("dd/MM/yyyy");
                }
                if (Convert.ToString(DT.Rows[0]["EffictiveToDate"]) == "")
                {
                    DTPTo.Text = "";
                }
                else
                {
                    DTPTo.Text = Convert.ToDateTime(DT.Rows[0]["EffictiveToDate"]).ToString("dd/MM/yyyy");
                }
                SchQty.Text = DT.Rows[0]["TotSchQty"].ToString();

                textBox3.Text = SW.SWGet_Name("PlaceofDispatch", "tbl_posupplierhd", "PoNo", TxtPONo.Text);
                textBox4.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", textBox3.Text);  
            }               
          
        }

        public void DisplayHeaderSchdule(string SchNo)
        {
          
                DataTable DT = new DataTable();

                DT = BL.SupSchselect("SelectHd", SchNo,"","","","","","","","");
                if (DT.Rows.Count > 0)
                {
                    TxtSuppCode.Text = DT.Rows[0]["SupplierCode"].ToString();
                    TxtSuppName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[0]["SupplierCode"].ToString());
                    TxtPONo.Text = DT.Rows[0]["PONO"].ToString();
                    txtPODt.Text = (Convert.ToDateTime(SW.SWGet_Name("PoDate", "Tbl_POSupplierHd", "PoNo", DT.Rows[0]["PONO"].ToString())).ToString("dd/MM/yyyy"));
                    TxtYear.Text = DT.Rows[0]["ScheduleYear"].ToString();
                    Cmbmonth.Text = DT.Rows[0]["ScheduleMonth"].ToString();
                    
                    TxtRemarks.Text = DT.Rows[0]["Remarks"].ToString();
                    textBox3.Text = SW.SWGet_Name("PlaceofDispatch", "tbl_posupplierhd", "PoNo", TxtPONo.Text);
                    textBox4.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", textBox3.Text);  
                }
            
        }

        public void DisplayInner(String Type, string SchAmdNo)
        {
           
              //  string com = TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text;
              //DtData2 = BL.SuppSchAmdselect(Type, SchAmdNo,"","","","","","","");

              DataTable Dt = new DataTable();
              DataRow DRow = null;
              DtData2.Rows.Clear();
              string com = TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text;
              Dt = BL.SuppSchAmdselect(Type, SchAmdNo, "", "", "", "", "", "", "","");

              for (int i = 0; i < Dt.Rows.Count; i++)
              {
                  DRow = DtData2.NewRow();
                  DRow["PoAmdNo"] = Dt.Rows[i]["PoAmdNo"].ToString();
                  DRow["ItemCode"] = Dt.Rows[i]["ItemCode"].ToString();
                  DRow["ScheduleDate"] = Dt.Rows[i]["ScheduleDate"].ToString();
                  DRow["ScheduleQty"] = Dt.Rows[i]["ScheduleQty"].ToString();
                  DRow["ScheduleNo"] = Dt.Rows[i]["ScheduleNo"].ToString();
                  DRow["RowNo"] = Dt.Rows[i]["RowNo"].ToString();
                  DRow["SINO"] = Dt.Rows[i]["SINO"].ToString();
                  DtData2.Rows.Add(DRow);

              }
           
        }

        public void ChangeRecord(String StrAction)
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
                else if (StrAction == "Approve")
                {
                    FlagType = "Approve";
                    InsertTable1(FlagType);
                }  
           
        }
        private void InsertTable1(string FlagType)
        {
            String Approval = SW.SWGet_Name("DocNo", "ViwApprovalCount", "DocNo", "1117");
            if (Approval != "")
            {
                if (StrAction == "Save")
                {
                    CodeGen();
                }


                DataTable DtInsert1 = new DataTable();
                DataTable DtData1 = new DataTable();
                DataTable DtAllocate1 = new DataTable();
                string com1 = TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text;
                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("docType", typeof(string)));
                DtData1.Columns.Add(new DataColumn("docNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("docValue", typeof(string)));
                DtData1.Columns.Add(new DataColumn("reqDateTime", typeof(string)));
                DtData1.Columns.Add(new DataColumn("remarks", typeof(string)));
                DtData1.Columns.Add(new DataColumn("isApproved", typeof(string)));
                DtData1.Columns.Add(new DataColumn("apprDateTime", typeof(string)));
                DtData1.Columns.Add(new DataColumn("markAsNextLevelApproval", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ID", typeof(int)));
                DtData1.Columns.Add(new DataColumn("CC", typeof(string)));
                DtData1.Columns.Add(new DataColumn("C011_ID", typeof(int)));
                // FlexGridPurIndNote.Rows.Count = 1;
                //for (int i = 0; i < FlexGrdMonthSch.Rows.Count - 1; i++)
                //{
                String ChkApproved;
                if (cmbApprovalStatus.SelectedValue.ToString() == "1202")
                {
                    ChkApproved = "Y";
                }
                else
                {
                    ChkApproved = "N";
                }
                if (cmbApprovalStatus.SelectedValue.ToString() == "1203")
                {
                    ChkApproved = "R";
                }
                DRow1 = DtData1.NewRow();
                DRow1["docType"] = "1117";
                DRow1["docNo"] = com1.ToString();
                DRow1["docValue"] = SchQty.Text;
                DRow1["reqDateTime"] = "";
                DRow1["remarks"] = "";
                DRow1["isApproved"] = ChkApproved;
                DRow1["apprDateTime"] = "";
                DRow1["markAsNextLevelApproval"] = "";
                string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1117");
                DRow1["ID"] = apprNotificationIDVal;
                DRow1["CC"] = "";
                // 1108 - as Supplier PO in C011 Param Details Table
                DRow1["C011_ID"] = "1117";
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;

                //}
                DtInsert1 = BL.DocApproval(DtAllocate1, FlagType, MdlAuto.StrLoginEmployeeCode);
                ErrorResult = BL.checkErrorinDatatable(DtInsert1);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {

                    MessageBox.Show("Supplier Schedule Amendment No" + " " + Convert.ToString(com1) + " " + "" + DtInsert1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    this.Close();
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectDOC(s);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FrmDocTypeRpt PurchaseNew1 = new FrmDocTypeRpt();
                        PurchaseNew1.Show();
                        PurchaseNew1.BringToFront();
                        //frmMain_Load("", new EventArgs());
                    }

                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    GrdSchAmdDt.Rows.Clear();
                    FlexGrdSuppSchAmd.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Purchase", "PO Schedule Amendment");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    Cmbmonth.SelectedIndex = 0;
                    TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                    FillGrid("FillGrid");
                    // CodeGen();
                    TxtAmendDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtScheduleNo.Focus();
                    FlexGrdSuppSchAmd.Rows.Count = 2;
                    int CurrentRow = FlexGrdSuppSchAmd.Row;
                    DTPDUE.CustomFormat = "";
                    FlexGrdSuppSchAmd[CurrentRow, 7] = "Click";
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    watermark();

                    if (app == 1)
                    {
                        this.Close();
                    }

                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            else
            {
                StrAction = "Update";
                //CmbStatus.Text = "Approved";
                InsertTable(StrAction);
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
            string com = "";
            if (StrAction == "Save")
            {
                 com = TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text;
            }
            else
            {
                 com = TxtAmendNo.Text + "/" + TxtAccYear.Text;
            }
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("SchAmdNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ScheduleQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("AmendmentQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("POQty", typeof(string)));

            for (int i = 0; i < FlexGrdSuppSchAmd.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["SchAmdNo"] = Convert.ToString(com);
                DRow["ItemCode"] = Convert.ToString(FlexGrdSuppSchAmd[i+1,1]);
                DRow["CustomerPartNo"] = Convert.ToString(FlexGrdSuppSchAmd[i + 1, 3]);
                DRow["ScheduleQty"] = Convert.ToDouble(FlexGrdSuppSchAmd[i + 1, 5]);

                DRow["AmendmentQty"] = Convert.ToDouble(FlexGrdSuppSchAmd[i + 1, 6]);
                DRow["UOM"] = Convert.ToString(FlexGrdSuppSchAmd[i + 1, 8]);
                DRow["Remarks"] = Convert.ToString(FlexGrdSuppSchAmd[i + 1, 9]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DRow["POQty"] = Convert.ToString(FlexGrdSuppSchAmd[i + 1, 4]);
                DRow["Amount"] = Convert.ToString(FlexGrdSuppSchAmd[i + 1, 10]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtAllocate1 = DtData2;

            DtInsert = BL.SuppSchAmdHd(com, TxtAmendDate.Text, TxtAccYear.Text, TxtScheduleNo.Text, TxtScheduleDate.Text, TxtSuppCode.Text,
            TxtPONo.Text, txtPODt.Text,SW.Combobox( Cmbmonth.Text), TxtYear.Text, TxtRemarks.Text, TxtRevisionNo.Text, _intIncNo, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, DtAllocate1, TxtLocationCode.Text,
            DTPDUE.Text, DTPFrom.Text, DTPTo.Text, CmbStatus.Text, SchQty.Text);
           
            ErrorResult = BL.checkErrorinDatatable(DtInsert);            
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Supplier Schedule Amendment No" + " " + Convert.ToString(com) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                GrdSchAmdDt.Rows.Clear();
                FlexGrdSuppSchAmd.Rows.Count=1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "PO Schedule Amendment");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                Cmbmonth.SelectedIndex = 0;
                TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                FillGrid("FillGrid");
               // CodeGen();
                TxtAmendDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());              
                TxtScheduleNo.Focus();
                FlexGrdSuppSchAmd.Rows.Count = 2;
               int CurrentRow = FlexGrdSuppSchAmd.Row;
               DTPDUE.CustomFormat = "";
                FlexGrdSuppSchAmd[CurrentRow, 7] = "Click";
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                watermark();

                if (app == 1)
                {
                    this.Close();
                }

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

       
        private void FillGrid(string Event)
        {
            //FlexGrdSSuppSchAmnd.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Event == "Fill")
            {
                dt = BL.SuppSchAmdselect("FillGrid1", "", "", MdlAuto.StrAccYear, "", "","","","","");
            }
            else if (Event == "Textchanged")
            {
                dt = BL.SuppSchAmdselect("SelectHd", TxtSAmdNo.Text, "", "", "", "","","","","");

            }
            else
            {
                dt = BL.SuppSchAmdselect("FillGrid", "", "", MdlAuto.StrAccYear, CurrentPageIndex.ToString(), CmbPageSize.Text,"","","","");
            }

            FillData(dt, Event);
            //SW.SWRowHeaderNocomp(FlexGrdSSuppSchAmnd);

        }

        private void FillData(DataTable FillDt,string Type)
        {
            //FlexGrdSSuppSchAmnd.Rows.Count = 1;
            if (FillDt.Rows.Count > 0)
            {
                FlexGrdSSuppSchAmnd.DataSource = FillDt;
                SW.SWRowHeaderNocomp(FlexGrdSSuppSchAmnd);
            }
            else
            {
                FlexGrdSSuppSchAmnd.DataSource = FillDt;
                FlexGrdSSuppSchAmnd.Refresh();
            }
               /* for (int i = 0; i < FillDt.Rows.Count; i++)

                {

                    FlexGrdSSuppSchAmnd.Rows.Add();
                    if(Type =="")
                    {
                     FlexGrdSSuppSchAmnd[i + 1, 0] = FillDt.Rows[i]["RowNumber"].ToString();
                    }
                    FlexGrdSSuppSchAmnd[i + 1, 1] = FillDt.Rows[i]["SchAmdNo"].ToString();
                    FlexGrdSSuppSchAmnd[i + 1, 2] = FillDt.Rows[i]["SchNo"].ToString();
                    FlexGrdSSuppSchAmnd[i + 1, 3] = FillDt.Rows[i]["SuppCode"].ToString();
                    FlexGrdSSuppSchAmnd[i + 1, 4] = FillDt.Rows[i]["PartyName"].ToString();
                    FlexGrdSSuppSchAmnd[i + 1, 5] = FillDt.Rows[i]["ItemCode"].ToString();
                }

                if (Type != "")
                {
                    SW.SWRowHeaderNocomp(FlexGrdSSuppSchAmnd);
                }*/
            

        }



        public void DataTable_Read()
        {
                int currentrow = FlexGrdSuppSchAmd.Row;
                if (StrAction == "Save")
                {

                    InnerDataDelInner(DtData2);
                }
                else
                {
                    InnerDataDel(DtData2);
                }
                if (StrAction == "Save")
                {
                    for (int i = 0; i < GrdSchAmdDt.RowCount - 1; i++)
                    {
                        DRow1 = DtData2.NewRow();
                        DRow1["PoAmdNo"] = TxtLocationCode.Text + Convert.ToString(TxtAmendNo.Text) + "/" + (TxtAccYear.Text);
                        DRow1["ScheduleNo"] = TxtScheduleNo.Text;
                        DRow1["ItemCode"] = Convert.ToString(FlexGrdSuppSchAmd[currentrow, 1]);

                        string date = (Convert.ToDateTime(GrdSchAmdDt.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy"));
                        DRow1["ScheduleDate"] = Convert.ToDateTime(date).ToString("dd/MM/yyyy");

                        DRow1["ScheduleQty"] = Convert.ToString(GrdSchAmdDt.Rows[i].Cells[1].Value);
                        DRow1["SINO"] = Convert.ToInt16(i + 1);
                        DRow1["RowNo"] = Convert.ToInt16(currentrow);
                        //DRow1["PurchaseIndentNo"] = SW.SWGet_Name("PurchaseIndentNo", "POSupplierAmdDt", "PoAmdNo", DRow1["PoAmdNo"].ToString());
                        DRow1["PurchaseIndentNo"] = "";
                        DtData2.Rows.Add(DRow1);
                        DtAllocate1 = DtData2;
                    }

                }
                else
                {

                    for (int i = 0; i < GrdSchAmdDt.RowCount - 1; i++)
                    {
                        DRow1 = DtData2.NewRow();
                        DRow1["PoAmdNo"] = Convert.ToString(TxtAmendNo.Text) + "/" + (TxtAccYear.Text);
                        DRow1["ScheduleNo"] = TxtScheduleNo.Text;
                        DRow1["ItemCode"] = Convert.ToString(FlexGrdSuppSchAmd[currentrow, 1]);

                        string date = (Convert.ToDateTime(GrdSchAmdDt.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy"));
                        DRow1["ScheduleDate"] = date;

                        DRow1["ScheduleQty"] = Convert.ToString(GrdSchAmdDt.Rows[i].Cells[1].Value);
                        DRow1["SINO"] = Convert.ToInt16(i + 1);
                        DRow1["RowNo"] = Convert.ToInt16(currentrow);
                        //DRow1["PurchaseIndentNo"] = SW.SWGet_Name("PurchaseIndentNo", "POSupplierAmdDt", "PoAmdNo", DRow1["PoAmdNo"].ToString());
                        DRow1["PurchaseIndentNo"] = "";
                        DtData2.Rows.Add(DRow1);
                        DtAllocate1 = DtData2;
                    }
                }
  

           
        }

        private void InnerDataDel(DataTable DT1)
        {
            int CurrentRow = FlexGrdSuppSchAmd.Row;
                string VntSchNo;
                VntSchNo = Convert.ToString(TxtAmendNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string ItemCode = Convert.ToString(FlexGrdSuppSchAmd[CurrentRow,1]);

                        if ((DtData2.Rows[j - 1]["PoAmdNo"].ToString() == VntSchNo & DtData2.Rows[j - 1]["ScheduleNo"].ToString() == TxtScheduleNo.Text & DtData2.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
           
        }
        private void InnerDataDelInner(DataTable DT1)
        {
            int CurrentRow = FlexGrdSuppSchAmd.Row;
            string VntSchNo;
            VntSchNo = TxtLocationCode.Text + Convert.ToString(TxtAmendNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
            int j = 0;
            j = DT1.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    string ItemCode = Convert.ToString(FlexGrdSuppSchAmd[CurrentRow, 1]);

                    if (( DtData2.Rows[j - 1]["ScheduleNo"].ToString() 
                        == TxtScheduleNo.Text & DtData2.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                    {
                        DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }

        }
        private void InnerDataDelF2(DataTable DT1, String GroupCode, String ItemCode)
        {
          
                string VntAmdNo = TxtLocationCode.Text + Convert.ToString(TxtAmendNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1]["PoAmdNo"].ToString() == VntAmdNo & DtData2.Rows[j - 1]["ScheduleNo"].ToString() == TxtScheduleNo.Text & DtData2.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                        {
                            DtData2.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
           
        }
            
   
        private void txtPONo_KeyDown(object sender, KeyEventArgs e)
        {
           
                e.Handled = true;
           
        }

      

       
        private void TxtAmendDate_KeyPress(object sender, KeyPressEventArgs e)
        {

           // e.Handled = true;
            
           
        }

        private void txtPONo_KeyPress(object sender, KeyPressEventArgs e)
        {
           
                e.Handled = true;
           
        }

        private void txtPODt_KeyPress(object sender, KeyPressEventArgs e)
        {
            
                //int keyascii = 0;
                //keyascii = Convert.ToInt32(e.KeyChar);
                //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //{
                //    if (SW.SWDateChar(keyascii) != 0)
                //    {
                //        e.Handled = true;
                //        SW.SWDate(keyascii, txtPODt);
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
           
        }

        private void txtCustPO_KeyPress(object sender, KeyPressEventArgs e)
        {
           
                e.Handled = true;
           
        }

        private void CmbSchType_KeyPress(object sender, KeyPressEventArgs e)
        {
           
                e.Handled = true;
            
        }

        private void Cmbmonth_KeyPress(object sender, KeyPressEventArgs e)
        {
            
                e.Handled = true;
          
        }

        private void txtAmendNo_Validated(object sender, EventArgs e)
        {
           
                if (TxtAmendNo.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_SupSchAmdHd", "SchAmdNo", TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text) == false)
                        {
                            TxtAmendNo.Text = "";
                            TxtAmendNo.Focus();
                        }
                    }
                }
           
        }

        private void TxtAmendDate_Enter(object sender, EventArgs e)
        {

               // LblDate.Visible = true;
                    
        }

        private void TxtAmendDate_Leave(object sender, EventArgs e)
        {
          
                //LblDate.Visible = false;
                //if (TxtAmendDate.Text.Length < 10)
                //{
                //    SW.IsDate(TxtAmendDate.Text);
                //    TxtAmendDate.Clear();
                //    TxtAmendDate.Focus();
                //}
            
        }

        private void txtPODt_Enter(object sender, EventArgs e)
        {
          
                //SW.VisibleF1Hlp(DTP2, LblDate, 0);
                //LblDate.Visible = true;
          
        }

        private void txtPODt_Leave(object sender, EventArgs e)
        {
            
                //LblDate.Visible = false;
                //if (txtPODt.Text.Length < 10)
                //{
                //    SW.IsDate(txtPODt.Text);
                //    txtPODt.Clear();
                //    txtPODt.Focus();
                //}
                //else if (txtPODt.Text != "")
                //{
                //    if (SW.EntryDtChkGrt("Purchase Order Date", Convert.ToDateTime(TxtAmendDate.Text), Convert.ToDateTime(txtPODt.Text), "Amendment Date") == false)
                //    {
                //        txtPODt.Text = "";
                //        txtPODt.Focus();
                //    }
                //}
           
        }

 

        //private void ChkQty()
        //{
        //    int Currentrow = FlexGrdSuppSchAmd.Row;
        //    int ChkOpen;
        //    if (TxtPONo.Text != "")
        //    {
        //        ChkOpen = Convert.ToInt16(SW.SWGetTblFld("ChkOpen", "POSupplierHd", "PoNo", TxtPONo.Text, "", "", "", ""));

        //        if (ChkOpen != '1')
        //        {
        //            Double _Po, _Qty;

        //            _Po = Convert.ToDouble(FlexGrdSuppSchAmd[Currentrow, 3]);
        //            _Qty = Convert.ToDouble(FlexGrdSuppSchAmd[Currentrow, 5]);

        //            if (_Po != 0)
        //            {
        //                if (_Po < _Qty)
        //                {
        //                    MessageBox.Show("Amendment Quantity  should not be greater than PO Quantity::" + _Po, SW.strCompanyName);
        //                    FlexGrdSuppSchAmd[Currentrow, 5] = 0.00;
        //                }
        //            }
        //        }
        //    }
        //}

        private void btnOK_Click(object sender, EventArgs e)
        {
                int CurrentRow = FlexGrdSuppSchAmd.Row;
                if (SW.SWGridValidate(GrdSchAmdDt))
                {
                    Double _Amount, _GridAmount, _TotAmt;
                    _TotAmt = 0;
                    for (int i = 0; i < GrdSchAmdDt.RowCount - 1; i++)
                    {
                        _Amount = Convert.ToDouble(GrdSchAmdDt.Rows[i].Cells[1].Value);
                        GrdSchAmdDt.Rows[i].Cells[1].Value = Convert.ToDouble(_Amount);
                        _GridAmount = Convert.ToDouble(GrdSchAmdDt.Rows[i].Cells[1].Value);
                        _TotAmt = _TotAmt + _GridAmount;
                        TxtTotal.Text = _TotAmt.ToString();
                    }
                    double qty = Convert.ToDouble(FlexGrdSuppSchAmd[CurrentRow,6]);
                    double count = 0.0;
                    double a = 0.0;

                    for (int i = 0; i < GrdSchAmdDt.Rows.Count - 1; i++)
                    {
                        if (Convert.ToString(GrdSchAmdDt.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdSchAmdDt.Rows[i].Cells[0].Value) == null)
                        {
                            MessageBox.Show("Schedule Date should not be empty Row No::" + (i + 1), SW.strCompanyName);                          
                            goto Skip;
                        }
                        else
                        {
                            count = Convert.ToDouble(GrdSchAmdDt.Rows[i].Cells[1].Value);
                            a = a + count;
                        }
                        if (Cmbmonth.Text.ToString() != Convert.ToDateTime(GrdSchAmdDt.Rows[i].Cells[0].Value).ToString("MMM"))
                        {
                            MessageBox.Show(" Schedule date should be for Schedule Month:" + Cmbmonth.Text, SW.strCompanyName);
                            return;
                        }
                        if (TxtYear.Text.ToString() != Convert.ToDateTime(GrdSchAmdDt.Rows[i].Cells[0].Value).ToString("yyyy"))
                        {
                            MessageBox.Show(" Schedule date should be for Schedule year:" + TxtYear.Text, SW.strCompanyName);
                            return;
                        }
                        if (SW.SWGet_Name("Valid", "ViwSupPoAmd", "PoNo", TxtPONo.Text).ToString() == "")
                        {
                            MessageBox.Show(" PO Amendment Waiting For Approval :" + TxtPONo.Text, SW.strCompanyName);
                            return;
                        }
                        if (Convert.ToDateTime(GrdSchAmdDt.Rows[i].Cells[0].Value) > Convert.ToDateTime(SW.SWGet_Name("Valid", "ViwSupPoAmd", "PoNo", TxtPONo.Text)))
                        {
                            MessageBox.Show(" PO Valid date Greater than Schedule date :" + Convert.ToDateTime(SW.SWGet_Name("Valid", "ViwSupPoAmd", "PoNo", TxtPONo.Text)).ToString("dd/MM/yyyy"), SW.strCompanyName);
                            return;
                        }
                    }
                    for (int i = 0; i < GrdSchAmdDt.RowCount - 1; i++)
                    {
                        String Month1;
                        Month1 = Cmbmonth.Text;
                        String Year1;
                        Year1=TxtYear.Text;
                        String Month2;
                        string Year;
                        Month2 = Convert.ToDateTime(GrdSchAmdDt.Rows[i].Cells[0].Value).ToString("MMM");
                        Year = Convert.ToDateTime(GrdSchAmdDt.Rows[i].Cells[0].Value).ToString("yyyy");
                        if (Month2 != Month1)
                        {
                            MessageBox.Show("Schedule date Should be for schedule Month:" + Month1, SW.strCompanyName);
                            return;
                        }
                        if (Year != Year1)
                        {
                            MessageBox.Show("Schedule date Should be for schedule Year:" + Year1, SW.strCompanyName);
                            return;
                        }
                    }

                    if (qty == a)
                    {
                        DataTable_Read();
                        Visibletrue();
                        groupBox1.Visible = true;
                        groupBox2.Visible = true;
                        groupBox3.Visible = true;
                        GrpSchedule.Visible = false;
                        FlexGrdSuppSchAmd.Visible = true;
                        GrdSchAmdDt.Visible = false;
                        LblHelp.Visible = false;
                        FlexGrdSuppSchAmd.Col = 8;

                    }
                    else
                    {
                        MessageBox.Show("Total Quantity mismatch with Schedule Quantity::" + qty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            Skip:
                return;
            
            
        }

        private void btnInnCancle_Click(object sender, EventArgs e)
        {

            FlexGrdSuppSchAmd.Visible = true;
            GrdSchAmdDt.Visible = false;
            GrpSchedule.Visible = false;
            Visibletrue();
            groupBox1.Visible = true;
            groupBox2.Visible = true;
            groupBox3.Visible = true;
            LblHelp.Visible = false;
            FlexGrdSuppSchAmd.Col = 8;


        }
        private void FillInnerGrid(DataTable DataTab, string st)
        {
            int currentrow=FlexGrdSuppSchAmd.Row;
                if (Convert.ToString(FlexGrdSuppSchAmd[currentrow,1]) != string.Empty) 
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData2")
                    {
                        GrdSchAmdDt.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData2.Rows[inti]["PoAmdNo"].ToString() == TxtAmendNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["ScheduleNo"].ToString() == TxtScheduleNo.Text) & (DtData2.Rows[inti]["ItemCode"].ToString() == Convert.ToString(FlexGrdSuppSchAmd[currentrow,1])))
                            {
                                GrdSchAmdDt.Rows.Add(); 
                                GrdSchAmdDt.Rows[intr].Cells[0].Value = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                                GrdSchAmdDt.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ScheduleQty"].ToString();
                                intr += 1;

                            }
                        }
                    }
                }
          
        }
        private void FillInnerScheduleGrid(DataTable DataTab, string st)
        {
            int currentrow = FlexGrdSuppSchAmd.Row;
            if (Convert.ToString(FlexGrdSuppSchAmd[currentrow, 1]) != string.Empty)
            {
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData2")
                {
                    GrdSchAmdDt.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {

                        if (( (DtData2.Rows[inti]["ScheduleNo"].ToString() == TxtScheduleNo.Text) 
                            & (DtData2.Rows[inti]["ItemCode"].ToString() == Convert.ToString(FlexGrdSuppSchAmd[currentrow, 1]))))
                        {
                            GrdSchAmdDt.Rows.Add();
                            GrdSchAmdDt.Rows[intr].Cells[0].Value = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                            GrdSchAmdDt.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ScheduleQty"].ToString();
                            intr += 1;

                        }
                    }
                }
            }

        }

        private void TxtScheduleNo_KeyDown(object sender, KeyEventArgs e)
        {
          
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CustSch");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                         FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                } e.Handled = true;
           
        }

        private void TxtScheduleDate_KeyPress(object sender, KeyPressEventArgs e)
        {
           
                //int keyascii = 0;
                //keyascii = Convert.ToInt32(e.KeyChar);
                //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //{
                //    if (SW.SWDateChar(keyascii) != 0)
                //    {
                //        e.Handled = true;
                //        SW.SWDate(keyascii, TxtScheduleDate);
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
           
        }

        private void TxtScheduleNo_DoubleClick(object sender, EventArgs e)
        {
          
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("CustSch");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                     FrmV.ShowDialog(this);
                }
            
        }

        private void TxtScheduleNo_KeyPress(object sender, KeyPressEventArgs e)
        {
          
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CustSch");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                     FrmV.ShowDialog(this);
                    e.Handled = true;
                } 
                e.Handled = true;
            
        }

        private void Visibletrue()
        {
            foreach (Control ReadOblyFl in this.Controls)
            {
                if (ReadOblyFl is TextBox)
                    ((TextBox)ReadOblyFl).Visible = true;
                if (ReadOblyFl is Label)
                    ((Label)ReadOblyFl).Visible = true;
                if (ReadOblyFl is ComboBox)
                    ((ComboBox)ReadOblyFl).Visible = true;
                if (ReadOblyFl is DateTimePicker)
                    ((DateTimePicker)ReadOblyFl).Visible = true;
            }
            LblHelp.Visible = false;

           
        }
       
        private void Visiblefalse()
        {
            foreach (Control ReadOblyFl in this.Controls)
            {
                if (ReadOblyFl is TextBox)
                    ((TextBox)ReadOblyFl).Visible = false;
                if (ReadOblyFl is Label)
                    ((Label)ReadOblyFl).Visible = false;
                if (ReadOblyFl is ComboBox)
                    ((ComboBox)ReadOblyFl).Visible = false;
                if (ReadOblyFl is DateTimePicker)
                    ((DateTimePicker)ReadOblyFl).Visible = false;
            }
        }

      
        private void TxtScheduleDate_Enter(object sender, EventArgs e)
        {
           
              //  LblDate.Visible = true;
            
        }

        private void TxtScheduleDate_Leave(object sender, EventArgs e)
        {
          
                //LblDate.Visible = false;
                //if (TxtScheduleDate.Text.Length < 10)
                //{
                //    SW.IsDate(TxtScheduleDate.Text);
                //    TxtScheduleDate.Clear();
                //}
                //else if (TxtScheduleDate.Text != "")
                //{
                //    if (SW.EntryDtChkGrt("Schedule Date", Convert.ToDateTime(TxtAmendDate.Text), Convert.ToDateTime(TxtScheduleDate.Text), "Amendment Date") == false)
                //    {
                //        TxtScheduleDate.Text = "";
                //        TxtScheduleDate.Focus();
                //    }
                //}
           
        }

        private void GrdSchAmdDt_KeyDown(object sender, KeyEventArgs e)
        {
            int CurrentRow = FlexGrdSuppSchAmd.Row;
            int keyCode = (int)Keys.F2;
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdSchAmdDt.Rows.Count > 0)
                {
                    String PoNo, ItemCode;
                    PoNo = TxtPONo.Text;
                   // GroupCode = Convert.ToString(GrdSuppSchAmd.CurrentRow.Cells[0].Value);
                    ItemCode = Convert.ToString(FlexGrdSuppSchAmd[CurrentRow, 1]);
                    InnerDataDelF2(DtData1, PoNo, ItemCode);
                    SW.STRowDelete(GrdSchAmdDt);
                }
            }
            SW.SWRowHeaderNo(GrdSchAmdDt);
        }

        private void InnerTotal()
        {
            Double _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GrdSchAmdDt.RowCount - 1; i++)
            {
                _Amount = Convert.ToDouble(GrdSchAmdDt.Rows[i].Cells[1].Value);
                GrdSchAmdDt.Rows[i].Cells[1].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdSchAmdDt.Rows[i].Cells[1].Value);
                _TotAmt = _TotAmt + _GridAmount;
                TxtTotal.Text = _TotAmt.ToString();
            }
        }

        private void GrdSchAmdDt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
           
                if (GrdSchAmdDt.CurrentCell.ColumnIndex == 0 || GrdSchAmdDt.CurrentCell.ColumnIndex == 1)
                {
                    InnerTotal();
                    if (Convert.ToString(GrdSchAmdDt.CurrentRow.Cells[0].Value) != "")
                    {

                        if (SW.EntryDtChkLess("AmendmentSchedule Date", Convert.ToDateTime(TxtAmendDate.Text), Convert.ToDateTime(GrdSchAmdDt.CurrentRow.Cells[0].Value), "Amendment Date") == false)
                        {
                            GrdSchAmdDt.CurrentRow.Cells[0].Value = "";
                            GrdSchAmdDt.Focus();

                        }
                    }
                }
                if (FlexGrdSuppSchAmd.Rows.Count > 1)
                {
                    LblInnDelRow.Visible = true;
                }
                else
                {
                    LblInnDelRow.Visible = false;
                }
                if (Convert.ToString(GrdSchAmdDt.CurrentRow.Cells[0].Value) != "")
                {
                    GrdSchAmdDt.CurrentRow.Cells[0].ReadOnly = false;
                    GrdSchAmdDt.CurrentRow.Cells[1].ReadOnly = false;
                }
                else
                {                   
                    GrdSchAmdDt.CurrentRow.Cells[1].ReadOnly = true;
                }
          
        }

        private void GrdSchAmdDt_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
          
                if (GrdSchAmdDt.CurrentCell.ColumnIndex == 0 || GrdSchAmdDt.CurrentCell.ColumnIndex == 1)
                {
                    InnerTotal();
                    if (Convert.ToString(GrdSchAmdDt.CurrentRow.Cells[0].Value) != "")
                    {

                        if (SW.EntryDtChkLess("AmendmentSchedule Date", Convert.ToDateTime(TxtAmendDate.Text), Convert.ToDateTime(GrdSchAmdDt.CurrentRow.Cells[0].Value), "Amendment Date") == false)
                        {
                            GrdSchAmdDt.CurrentRow.Cells[0].Value = "";
                            GrdSchAmdDt.Focus();

                        }
                    }

                }
                if (GrdSchAmdDt.RowCount > 1)
                {
                    LblInnDelRow.Visible = true;
                }
                else
                {
                    LblInnDelRow.Visible = false;
                }
           
        }

        private void FrmSupSchPOAmd_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmSupSchPOAmd_Load(object sender, EventArgs e)
        {
               SW.SetFunctionalrights("Purchase", "PO Schedule Amendment");
           //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
               
               
                SW.SWTxtBoxReadonlyTrue(this);                
                SW.SWRowHeaderNo(GrdSchAmdDt);
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSchAmdDt);
                SW.SWRowHeaderNocomp(FlexGrdSuppSchAmd);
               // FillGrid("Fill");
                //CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                FlexGrdSuppSchAmd.Enabled = true;
                GrpSchedule.Visible = false;
                SW.SWFormButtonStatus(this, "");
                if (Data != "1")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DtData2.Columns.Add(new DataColumn("PoAmdNo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("ScheduleNo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
                    DtData2.Columns.Add(new DataColumn("PurchaseIndentNo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
                    DtData2.Columns.Add(new DataColumn("RowNo", typeof(int)));
                    TxtAmendDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                    watermark();
                    FlexGrdSuppSchAmd.Cols[9].Editor = this.textBox2;
                    FlexGrdSuppSchAmd.Cols[6].Editor = this.textBox1;
                    Cmbmonth.SelectedIndex = 0;
                    TxtLocationCode.Focus();
                }
        }

        private void TxtScheduleNo_Enter(object sender, EventArgs e)
        {
           if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(lbls2, LblHelp, 0);
                }
        }

        private void TxtScheduleNo_Leave(object sender, EventArgs e)
        {
           
                LblHelp.Visible = false;
          
        }

        private void txtSuppCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        } 

        private void txtSuppName_KeyPress(object sender, KeyPressEventArgs e)
        {
          
                e.Handled = true;
            
        }

        private bool ChkInnerGridQty(DataTable DataTab)
        { 
            string ItemCode;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
          
                for (int i = 0; i < FlexGrdSuppSchAmd.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(FlexGrdSuppSchAmd[i+1,6]) > 0)
                    {
                        ItemCode = Convert.ToString((FlexGrdSuppSchAmd[i + 1, 1]));
                        Schqty = Convert.ToDouble((FlexGrdSuppSchAmd[i + 1, 6]));
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if (BtnSubmit.Text == "&Submit")
                            {
                               // if ((DtData2.Rows[inti]["PoAmdNo"].ToString() == TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["ScheduleNo"].ToString() == TxtScheduleNo.Text) & (DtData2.Rows[inti]["ItemCode"].ToString() == ItemCode))
                                if ((DtData2.Rows[inti]["ScheduleNo"].ToString() == TxtScheduleNo.Text) & (DtData2.Rows[inti]["ItemCode"].ToString() == ItemCode))
                                {
                                    SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["ScheduleQty"].ToString());
                                    intr += 1;
                                }
                            }
                            if(BtnSubmit.Text == "&Update")
                            {
                                if ((DtData2.Rows[inti]["PoAmdNo"].ToString() ==  TxtAmendNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["ScheduleNo"].ToString() == TxtScheduleNo.Text) & (DtData2.Rows[inti]["ItemCode"].ToString() == ItemCode))
                                {
                                    SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["ScheduleQty"].ToString());
                                    intr += 1;
                                }
                            }
                            if (BtnSubmit.Text == "&Approve")
                            {
                                if ((DtData2.Rows[inti]["PoAmdNo"].ToString() == TxtAmendNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["ScheduleNo"].ToString() == TxtScheduleNo.Text) & (DtData2.Rows[inti]["ItemCode"].ToString() == ItemCode))
                                {
                                    SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["ScheduleQty"].ToString());
                                    intr += 1;
                                }
                            }
                        }
                        if (Schqty != SchDtQty)
                        {
                            MessageBox.Show("Amendment Quantity and Inner Quantity in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        SchDtQty = 0;
                    }
                }
            
           
        End:
            return StrFlag;
        }

        private void txtaccyear_KeyDown(object sender, KeyEventArgs e)
        {
            
                e.Handled = true;
           
        }

        private void txtaccyear_KeyPress(object sender, KeyPressEventArgs e)
        {
         
                e.Handled = true;
           
        }

        private void Cmbmonth_KeyDown(object sender, KeyEventArgs e)
        {
          
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
                    e.Handled = true;
                }
           
        }

 
        private void txtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {
           
                e.Handled = true;
           
        }

        private void txtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
           
                e.Handled = true;
           
        }

        private void txtyr_KeyDown(object sender, KeyEventArgs e)
        {
          
                e.Handled = true;
           
        }

        private void txtyr_KeyPress(object sender, KeyPressEventArgs e)
        {
         
                e.Handled = true;
           
        }

        private void txtrevisionNo_KeyDown(object sender, KeyEventArgs e)
        {
           
              //  e.Handled = true;
           
        }

        private void txtrevisionNo_KeyPress(object sender, KeyPressEventArgs e)
        {
           
               // e.Handled = true;
           
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
           
                e.Handled = true;
           
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
          
                e.Handled = true;
           
        }

        private void txtPartname_KeyDown(object sender, KeyEventArgs e)
        {
           
                e.Handled = true;
           
        }

        private void txtPartname_KeyPress(object sender, KeyPressEventArgs e)
        {
          
                e.Handled = true;
           
        }

        private void txtschqty_KeyDown(object sender, KeyEventArgs e)
        {
           
                e.Handled = true;
          
        }

        private void txtschqty_KeyPress(object sender, KeyPressEventArgs e)
        {
           e.Handled = true;
           
        }

        private void TxtTotal_KeyDown(object sender, KeyEventArgs e)
        {
           
                e.Handled = true;
          
        }

        private void TxtTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
          
                e.Handled = true;
          
        }

        private void GrdSchAmdDt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
           
                SW.SWRowHeaderNo(GrdSchAmdDt);
            
        }
       
        private void FrmSupSchPOAmd_FormClosing(object sender, FormClosingEventArgs e)
        {

                SW.FormClosing(e);
                e.Cancel = true;
                SW.SetFunctionalrights("Purchase", "PO Schedule Amendment");
                //SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            
        }

        private void dateTimePicker1_Validated(object sender, EventArgs e)
        {
            
                if (TxtScheduleDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Schedule Date", Convert.ToDateTime(TxtAmendDate.Text), Convert.ToDateTime(TxtScheduleDate.Text), "Amendment Date") == false)
                    {
                        TxtScheduleDate.Text = "";
                        TxtScheduleDate.Focus();
                    }
                }
           
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
           
                if (txtPODt.Text != "")
                {
                    if (SW.EntryDtChkGrt("Purchase Order Date", Convert.ToDateTime(TxtAmendDate.Text), Convert.ToDateTime(txtPODt.Text), "Amendment Date") == false)
                    {
                        txtPODt.Text = "";
                        txtPODt.Focus();
                    }
                }
            
        }

        private void FrmSupSchPOAmd_Activated(object sender, EventArgs e)
        {
          
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "0";
                }
          
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
         
                //for (int i = 0; i < FlexGrdSuppSchAmd.Rows.Count - 1; i++)
                //{
                //    if (Convert.ToDouble(FlexGrdSuppSchAmd[i+1,3]) > 0)
                //    {
                //        FlexGrdSuppSchAmd.Tag = "SSONSOSO";
                //    }
                //    else
                //    {
                //        FlexGrdSuppSchAmd.Tag = "SSOOOOSO";
                //    }
                //}
            if (BtnSubmit.Text == "&Submit")
            {
                if (SW.ChkRepeatDataTwo("Tbl_SupSchAmdHd", "PONO", TxtPONo.Text, "SchMonth", Cmbmonth.Text))
                {

                }
                StrAction = "Save";
                CmbStatus.Text = "Pending";
            }
            else if (BtnSubmit.Text == "&Update")
            {

                StrAction = "Update";
                String Approval = SW.SWGet_Name("Approval", "Tbl_SupSchAmdHd", "SchAmdNo", TxtAmendNo.Text + '/' + TxtAccYear.Text);
                String Status = SW.SWGet_Name("Status", "Tbl_SupSchAmdHd", "SchAmdNo", TxtAmendNo.Text + '/' + TxtAccYear.Text);
                if (Approval != "" && Status != "")
                {
                    if (Approval == "Pending" && Status == "Pending")
                    {
                        CmbStatus.Text = "Pending";
                    }
                    else if (Approval == "Approved" && Status == "Approved")
                    {
                        CmbStatus.Text = "Approved";
                    }
                    else
                    {
                        CmbStatus.Text = "Not Approved";
                    }
                }
            }
            else if (BtnSubmit.Text == "&Approve")
            {
                StrAction = "Approve";
            }
          
            if (BtnSubmit.Text == "&Submit")
            {
                
                //String date = Convert.ToDateTime(SW.SWGet_Name("Valid", "Tbl_POSupplierHd", "PoNo",TxtPONo.Text )).ToString("dd/MM/yyyy");
                String date = Convert.ToDateTime(SW.SWGet_Name("Valid", "ViwSupPoAmd", "PoNo", TxtPONo.Text)).ToString("dd/MM/yyyy");
               
                string date1 = Convert.ToString(DTPDUE.Text);
                string date2 = Convert.ToString(DTPFrom.Text);
                string date3 = Convert.ToString(DTPTo.Text);
                DateTime s = Convert.ToDateTime(date);
                DateTime s1 = Convert.ToDateTime(date1);
                DateTime s2 = Convert.ToDateTime(date2);
                DateTime s3 = Convert.ToDateTime(date3);

                if (s < s1)
                {
                    MessageBox.Show( "DueDate is greater than PO Valid date"+ s);
                    return;
                }
                if (s < s2)
                {
                    MessageBox.Show("Effective From Date is greater than PO Valid date"+ s);
                    return;
                }
                if (s < s3)
                {
                    MessageBox.Show(s + "Effective To Date is greater than PO Valid date" + s);
                    return;
                }
            }

            if (DtData2.Rows.Count >= 1)
            {
                FillInnerScheduleGrid(DtData2, "DtData2");
            }

            if ((SW.ValidateForm(this)) && SW.SWFlxGridValidate(FlexGrdSuppSchAmd))
            {
                if (ChkInnerGridQty(DtData2) == false)
                {
                    return;
                }
                if (ChkInnerQty() == false)
                {
                    return;
                }
                //if (SW.ChkRepeatData("Tbl_SupSchAmdHd", "Approval", CmbStatus.Text))
                //{
                //    MessageBox.Show("This Schedule Amendment was already approved in schedule Approval");
                //    return;
                //}


                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    watermark();
                }

            }
           
        }

        private void TbCtrlSuppSchAmnd_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (app == 1)
            {
                if (TbCtrlSuppSchAmnd.SelectedTab.Text == "Edit")
                {
                    TbCtrlSuppSchAmnd.SelectedTab = Add;
                }
            }
                if (TbCtrlSuppSchAmnd.SelectedTab.Text == "Edit")
                {
                    if (Convert.ToDouble(FlexGrdSSuppSchAmnd.Rows.Count) > 1)
                    {
                        TxtAmendDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                        DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        TxtPageNo.Text = TotalPage.ToString();
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        FillGrid("FillGrid");
                        //TxtPageNo.Text = "1";
                        this.CurrentPageIndex = 1;
                        TxtPageNo.Text = CurrentPageIndex.ToString();
                        watermark();
                        this.CurrentPageIndex = 1;
                        TxtPageNo.Text = CurrentPageIndex.ToString();
                        TxtScheduleMonth.Clear();
                        //FillGrid("");
                    }

                    else
                    {
                        //FillGrid("Fill");
                        TxtPageNo.ReadOnly = true;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                        watermark();
                        //TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                        FillGrid("FillGrid");

                    }
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                       
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtAmendDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                        int CurrentRow = FlexGrdSuppSchAmd.Row;
                        if (CurrentRow >= 1)
                        {
                            FlexGrdSuppSchAmd[CurrentRow, 7] = "Click";
                        }
                    }
                }
                }

        private void TxtSAmdNo_DoubleClick(object sender, EventArgs e)
        {
          
                Callsearch("SchAmd");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                 FrmV.ShowDialog(this);
           
        }

        private void TxtSAmdNo_Enter(object sender, EventArgs e)
        {
            if (TxtSAmdNo.Text == "Press F1 For Choose")
            {
                TxtSAmdNo.Text = "";
                TxtSAmdNo.ForeColor = Color.Black;
            }
           
        }

        private void TxtSAmdNo_KeyDown(object sender, KeyEventArgs e)
        {
          
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SchAmd");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                         FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
           
        }

        private void TxtSAmdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
           
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SchAmd");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                     FrmV.ShowDialog(this);
                }
                e.Handled = true;
           
        }

        private void TxtSAmdNo_Leave(object sender, EventArgs e)
        {

            if (TxtSAmdNo.Text.Length == 0)
            {
                TxtSAmdNo.Text = "Press F1 For Choose";
                TxtSAmdNo.ForeColor = Color.Gray;
            }
            
        }
         
        private void TxtSAmdNo_TextChanged(object sender, EventArgs e)
        {          
          
       }           

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                FillGrid("Fill");
                watermark();
                txtLocCode.Focus();
                txtLocName.Clear();
                txtSupCode.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Purchase", "PO Schedule Amendment");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    GrdSchAmdDt.Rows.Clear();
                    FlexGrdSuppSchAmd.Rows.Count=1;
                    SW.SWCntrlsClear(this);     
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";

                    FillGrid("FillGrid");
                   // CodeGen();
                    TxtAmendDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                    FlexGrdSuppSchAmd.Rows.Count = 2;
                  int CurrentRow = FlexGrdSuppSchAmd.Row;
                    if (CurrentRow >= 0)
                    {
                        FlexGrdSuppSchAmd[CurrentRow, 7] = "Click";
                    }
                    Cmbmonth.SelectedIndex = 0;
                 
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    if (app == 1)
                    {
                        this.Close();
                    }

                }
            
        }

      
        private void GrdSchAmdDt_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
                SW.SWRowHeaderNo(GrdSchAmdDt);
           
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                         FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
           
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
          
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                     FrmV.ShowDialog(this);
                }
           
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(LblLoc, LblHelp, 0);
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp.Visible = false;
            }
        }

     

        private void FlexGrdSuppSchAmd_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlexGrdSuppSchAmd.Row;
            int keyCode = (int)Keys.F1;
            //if (Convert.ToString(FlexGrdPoSch[FlexGrdPoSch.Row, FlexGrdPoSch.ColSel]) != "")
            //{
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdSuppSchAmd.Rows.Count > 1)
                {

                    SW.C1RowDelete(FlexGrdSuppSchAmd);
                    SW.SWRowHeaderNoComp(FlexGrdSuppSchAmd);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {

                SW.C1RowInsert(FlexGrdSuppSchAmd);
                SW.SWRowHeaderNoComp(FlexGrdSuppSchAmd);

            }
            // }



            if ((int)e.KeyCode == keyCode)
            {
                if (FlexGrdSuppSchAmd.ColSel == 1)
                {
                    DataSet dt = new DataSet();
                    dt = BL.Purchasesettingscreenselectdt("SelectSuppF1", "");
                    int row1 = dt.Tables[0].Rows.Count;
                    if (row1 > 0)
                    {
                        if (Convert.ToInt32(dt.Tables[0].Rows[0]["SupplieritemF1"]) == 1)
                        {

                            Callsearch("PONOITEM");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
            }
        }

        private void FlexGrdSuppSchAmd_Enter(object sender, EventArgs e)
        {
            if (FlexGrdSuppSchAmd.ColSel == 6 || FlexGrdSuppSchAmd.ColSel == 7)
            {
             // ChkQty();
            }
           
            
        }

        private void FlexGrdSuppSchAmd_Click(object sender, EventArgs e)
            {
                try
                {

                    int currentrow = FlexGrdSuppSchAmd.Row;
                    if (currentrow >= 1)
                    {
                        if (Convert.ToString(FlexGrdSuppSchAmd[currentrow, 1]) != string.Empty)
                        {
                            if (FlexGrdSuppSchAmd.ColSel == 7)
                            {
                                if (Cmbmonth.Text == "Select")
                                {
                                    FlexGrdSuppSchAmd.Col = 8;
                                    MessageBox.Show("Select Schedule Month", SW.strCompanyName);
                                    Cmbmonth.Focus();

                                }
                                else
                                {
                                    Monthcheck();

                                }



                                if ((FlexGrdSuppSchAmd.ColSel == 7) && (Cmbmonth.Text != "Select"))
                                {
                                    check();
                                    if (Convert.ToDouble(FlexGrdSuppSchAmd[currentrow, 6]) != 0.00)
                                    {
                                        TxtMaterialCode.Text = Convert.ToString(FlexGrdSuppSchAmd[currentrow, 1]);
                                        TxtMaterialName.Text = Convert.ToString(FlexGrdSuppSchAmd[currentrow, 2]);
                                        TxtSchQty.Text = Convert.ToString(FlexGrdSuppSchAmd[currentrow, 6]);
                                        GrpSchedule.Width = 571;
                                        GrpSchedule.Height = 320;
                                        GrpSchedule.Left = (this.Width / 2) - (GrpSchedule.Width / 2);
                                        FlexGrdSuppSchAmd.Visible = false;
                                        GrdSchAmdDt.Visible = true;
                                        GrpSchedule.Visible = true;
                                        {

                                            if (StrAction == "Save")
                                            {
                                                if (DtData2.Rows.Count >= 1)
                                                {
                                                    FillInnerScheduleGrid(DtData2, "DtData2");
                                                }
                                            }
                                            else
                                            {
                                                if (DtData2.Rows.Count >= 1)
                                                {
                                                    FillInnerGrid(DtData2, "DtData2");
                                                }
                                            }
                                            InnerTotal();
                                        }

                                        Visiblefalse();
                                        groupBox1.Visible = false;
                                        groupBox2.Visible = false;
                                        groupBox3.Visible = false;
                                    }


                                    else
                                    {
                                        FlexGrdSuppSchAmd.Col = 8;
                                        MessageBox.Show("Enter Amentment Qty", SW.strCompanyName);
                                        FlexGrdSuppSchAmd.Col = 8;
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

        private void FlexGrdSuppSchAmd_KeyPress(object sender, KeyPressEventArgs e)
        {
        

        }

        private void FlexGrdSSuppSchAmnd_Click(object sender, EventArgs e)
        {
            try
            {
                if (FlexGrdSSuppSchAmnd.MouseRow > 0)
                {
                    int currentrow = FlexGrdSSuppSchAmnd.Row;
                    if (currentrow >= 1)
                    {

                        if (Convert.ToString(FlexGrdSSuppSchAmnd[currentrow, 1]) != "" || Convert.ToString(FlexGrdSSuppSchAmnd[currentrow, 1]) != null)
                        {
                            if (FlexGrdSSuppSchAmnd.ColSel == 7)
                            {
                                SW.SetFunctionalrights("Purchase", "PO Schedule Amendment");
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                TxtLocationCode.Text = Convert.ToString(FlexGrdSSuppSchAmnd[currentrow, 7]);
                                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                                string sp = Convert.ToString(FlexGrdSSuppSchAmnd[currentrow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtAmendNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                                TxtAccYear.Text = sps[1];
                                DisplayHeaderTable("SelectHd", sp);
                                DisplayDtTable("SelectDt", sp);
                                DisplayInner("SelectDtInner", sp);
                                TbCtrlSuppSchAmnd.SelectedTab = Add;
                                SW.SWFormButtonStatus(this, "Update");
                                TbCtrlSuppSchAmnd.Focus();
                                FlexGrdSSuppSchAmnd.Col = 1;
                            }
                            else if (FlexGrdSSuppSchAmnd.ColSel == 8)
                            {
                                int selectedrow = FlexGrdSSuppSchAmnd.Row;
                                StrAction = "Delete";
                                SW.SetFunctionalrights("Purchase", "PO Schedule Amendment");
                                if (Convert.ToString(FlexGrdSSuppSchAmnd[selectedrow, 6]) == "Approved")
                                {
                                    if (MdlAuto.StrDelete == "1")
                                    {
                                        MessageBox.Show("Delete not allowed", CompanyName);
                                        return;
                                    }
                                }
                                else
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.SuppSchAmdselect("Delete", Convert.ToString(FlexGrdSSuppSchAmnd[currentrow, 1]), MdlAuto.StrUserName, "", "", "", "", "", "","");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        FlexGrdSSuppSchAmnd.Col = 1;
                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtSAmdNo.Clear();
                                            FillGrid("FillGrid");

                                            DtData.Rows.Clear();
                                            DtData1.Rows.Clear();
                                            DtData2.Rows.Clear();
                                            GrdSchAmdDt.Rows.Clear();
                                            FlexGrdSuppSchAmd.Rows.Count = 1;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            Cmbmonth.SelectedIndex = 0;
                                            TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                                            FillGrid("FillGrid");
                                            // CodeGen();
                                            TxtAmendDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                                            TxtScheduleNo.Focus();
                                            FlexGrdSuppSchAmd.Rows.Count = 2;
                                            int CurrentRow = FlexGrdSuppSchAmd.Row;
                                            FlexGrdSuppSchAmd[CurrentRow, 7] = "Click";
                                            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                                            DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                            watermark();
                                            if (FlexGrdSSuppSchAmnd.Rows.Count > 1)
                                            {
                                                TxtPageNo.Text = "1";
                                                TxtPageNo.ReadOnly = false;
                                            }
                                            else
                                            {
                                                TxtPageNo.Text = "1";
                                                TxtPageNo.ReadOnly = true;

                                            }

                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
                                    }
                                    FlexGrdSSuppSchAmnd.Col = 1;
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

        # region pagination


        private void CalculateTotalPages(int PageSize)
        {
            PageDt = BL.SuppSchAmdselect("FillGrid1", "", "",MdlAuto.StrAccYear,"","","","","","");
            int rowCount = PageDt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0)
            {
                this.TotalPage += 1;
            }

        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("");

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlexGrdSSuppSchAmnd.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage && TotalPage > 0)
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

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (Convert.ToDouble(FlexGrdSSuppSchAmnd.Rows.Count) > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("");
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }
            }
        }
    

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(FlexGrdSSuppSchAmnd.Rows.Count) > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.PageNoNumeric(TxtPageNo, e);
        }

        #endregion

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillGrid("");
            TxtPageNo_Validated("", e);
            watermark();
            txtLocName.Clear();
            txtSupCode.Clear();
            txtLocCode.Focus();
        }

        private void FlexGrdSuppSchAmd_LeaveCell(object sender, EventArgs e)
        {

            check();

         }
        public void SubTotal()
        {

            Double ToTschQty = 0.00, Qty = 0.00;
            for (int i = 0; i < FlexGrdSuppSchAmd.Rows.Count - 1; i++)
            {
                Qty = Convert.ToDouble(FlexGrdSuppSchAmd[i + 1, 6]);
                ToTschQty = Qty + ToTschQty;
            }
            SchQty.Text = ToTschQty.ToString();
        }
        private void check()
        {

            if (FlexGrdSuppSchAmd.ColSel == 6)
            {
                Stringcheck();
                for (int i = 0; i < FlexGrdSuppSchAmd.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(FlexGrdSuppSchAmd[i + 1, 6]) != "")
                    {
                        Double ordqty = Convert.ToDouble(FlexGrdSuppSchAmd[i + 1, 5]);
                        Double Amdqty = Convert.ToDouble(FlexGrdSuppSchAmd[i + 1, 6]);
                        string matcode = Convert.ToString(FlexGrdSuppSchAmd[i + 1, 1]);
                        ordqty = Convert.ToDouble(SW.SWGet_NameTwo("OrdQty", "ViwSupPoAmd", "itemcode", matcode, "PoNo", TxtPONo.Text));
                        String ChkOpen = Convert.ToString(SW.SWGet_NameTwo("ChkOpen", "ViwSupPoAmd", "itemcode", matcode, "PoNo", TxtPONo.Text));
                       
                        if (ChkOpen == "1")
                        {
                          //  if (ordqty != 0)
                            if (ordqty != 1)
                            {

                                if (Amdqty > ordqty)
                                {
                                    MessageBox.Show("Amendment Quantity should not greater than Order Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                                    FlexGrdSuppSchAmd[i + 1, 6] = "0.00";
                                    FlexGrdSuppSchAmd.Col = 8;
                                    return;
                                }
                            }
                        }
                        SubTotal();
                    }
                }

                DataTable dt = new DataTable();
                dt = BL.SuppSchAmdselect("SelectValidation", TxtScheduleNo.Text, "", MdlAuto.StrAccYear, "", "", "", "", "", "");
                int selectedrow = FlexGrdSuppSchAmd.Row;
                if (dt.Rows.Count > 0)
                {
                    Double ordqty = Convert.ToDouble(FlexGrdSuppSchAmd[selectedrow, 5]);
                    Double Amdqty = Convert.ToDouble(FlexGrdSuppSchAmd[selectedrow, 6]);
                    Double GrnQty = Convert.ToDouble(dt.Rows[0]["ReceivedQty"]);
                    Double RegQty = (ordqty - GrnQty);
                    if (Amdqty < RegQty)
                    {
                        MessageBox.Show("Amendment Quantity should not less than Schedule Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        FlexGrdSuppSchAmd[selectedrow, 6] = "0.00";
                        return;
                    }

                }
            }
        }

        private void Monthcheck()
        {
            DataTable dt = new DataTable();

            if (Cmbmonth.Text != "Select")
            {
                if (Cmbmonth.Text == "Jan")
                {
                    Month = 01;
                }
                if (Cmbmonth.Text == "Feb")
                {
                    Month = 02;
                }
                if (Cmbmonth.Text == "Mar")
                {
                    Month = 03;
                }
                if (Cmbmonth.Text == "Apr")
                {
                    Month = 04;
                }
                if (Cmbmonth.Text == "May")
                {
                    Month = 05;
                }
                if (Cmbmonth.Text == "Jun")
                {
                    Month = 06;
                }
                if (Cmbmonth.Text == "Jul")
                {
                    Month = 07;
                }
                if (Cmbmonth.Text == "Aug")
                {
                    Month = 08;
                }
                if (Cmbmonth.Text == "Sep")
                {
                    Month = 09;
                }
                if (Cmbmonth.Text == "Oct")
                {
                    Month = 10;
                }
                if (Cmbmonth.Text == "Nov")
                {
                    Month = 11;
                }
                if (Cmbmonth.Text == "Dec")
                {
                    Month = 12;
                }
 
                
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            Emp();
            SFill();
            Emp1();
            
        }
        private void SFill()
        {
            //FlexGrdSSuppSchAmnd.Rows.Count = 1;
            DataTable DT = new DataTable();
            int j = 0;
            DT = BL.SuppSchAmdselect("Get", TxtSAmdNo.Text, txtLocCode.Text, MdlAuto.StrAccYear, "", "", txtSupCode.Text, TxtFrom.Text, TxtTo.Text,TxtScheduleMonth.Text); 
            if (DT.Rows.Count > 0)
            {
                FlexGrdSSuppSchAmnd.DataSource = DT;
                SW.SWRowHeaderNocomp(FlexGrdSSuppSchAmnd);
                /*for (int i = 0; i <= DT.Rows.Count-1; i++)
                {
                    FlexGrdSSuppSchAmnd.Rows.Add();
                    FlexGrdSSuppSchAmnd[i + 1, 1] = DT.Rows[i]["SchAmdNo"].ToString();
                    FlexGrdSSuppSchAmnd[i + 1, 2] = DT.Rows[i]["SchNo"].ToString();
                    FlexGrdSSuppSchAmnd[i + 1, 3] = DT.Rows[i]["SuppCode"].ToString();
                    FlexGrdSSuppSchAmnd[i + 1, 4] = DT.Rows[i]["PartyName"].ToString();
                    FlexGrdSSuppSchAmnd[i + 1, 5] = DT.Rows[i]["ItemName"].ToString();
                    FlexGrdSSuppSchAmnd[i + 1, 5] = DT.Rows[i]["Approval"].ToString();
                    j++;
                }
                SW.SWRowHeaderNocomp(FlexGrdSSuppSchAmnd);*/
            }
        }
        private void Emp()
        {
            if (txtLocCode.Text == "Press F1 For Choose")
            {
                txtLocCode.Text = "";
            }

            if (TxtSAmdNo.Text == "Press F1 For Choose")
            {
                TxtSAmdNo.Text = "";
            }
        }
        private void Emp1()
        {
            if (txtLocCode.Text == "")
            {
                txtLocCode.ForeColor = Color.Gray;
                txtLocCode.Text = "Press F1 For Choose";
                this.txtLocCode.Leave += new System.EventHandler(this.txtLocCode_Leave);
                this.txtLocCode.Enter += new System.EventHandler(this.txtLocCode_Enter);

            }
            if (TxtSAmdNo.Text == "")
            {
                TxtSAmdNo.ForeColor = Color.Gray;
                TxtSAmdNo.Text = "Press F1 For Choose";
                this.TxtSAmdNo.Leave += new System.EventHandler(this.TxtSAmdNo_Leave);
                this.TxtSAmdNo.Enter += new System.EventHandler(this.TxtSAmdNo_Enter);

            }
        }

        private void watermark()
        {
            TxtSAmdNo.ForeColor = Color.Gray;
            TxtSAmdNo.Text = "Press F1 For Choose";
            this.TxtSAmdNo.Leave += new System.EventHandler(this.TxtSAmdNo_Leave);
            this.TxtSAmdNo.Enter += new System.EventHandler(this.TxtSAmdNo_Enter);
            txtLocCode.ForeColor = Color.Gray;
            txtLocCode.Text = "Press F1 For Choose";
            this.txtLocCode.Leave += new System.EventHandler(this.txtLocCode_Leave);
            this.txtLocCode.Enter += new System.EventHandler(this.txtLocCode_Enter);
            txtSupName.ForeColor = Color.Gray;
            txtSupName.Text = "Press F1 For Choose";
            this.txtSupName.Leave += new System.EventHandler(this.txtSupName_Leave);
            this.txtSupName.Enter += new System.EventHandler(this.txtSupName_Enter);
        }

        private void txtLocCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SLocation");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
            FrmV.ShowDialog(this);
        }

        private void txtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void txtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void txtLocCode_Enter(object sender, EventArgs e)
        {
            if (txtLocCode.Text == "Press F1 For Choose")
            {
                txtLocCode.Text = "";
                txtLocCode.ForeColor = Color.Black;
            }
        }

        private void txtLocCode_Leave(object sender, EventArgs e)
        {
            if (txtLocCode.Text.Length == 0)
            {
                txtLocCode.Text = "Press F1 For Choose";
                txtLocCode.ForeColor = Color.Gray;
            }
        }

        private void txtSupName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SSupplier");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
            FrmV.ShowDialog(this);
        }

        private void txtSupName_Enter(object sender, EventArgs e)
        {
            if (txtSupName.Text == "Press F1 For Choose")
            {
                txtSupName.Text = "";
                txtSupName.ForeColor = Color.Black;
            }
        }

        private void txtSupName_Leave(object sender, EventArgs e)
        {
            if (txtSupName.Text.Length == 0)
            {
                txtSupName.Text = "Press F1 For Choose";
                txtSupName.ForeColor = Color.Gray;
            }
        }

        private void txtSupName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SSupplier");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void txtSupName_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SSupplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void DTP3_Validated(object sender, EventArgs e)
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            if (DTP3.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            if (DTP4.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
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

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFrom, e);
        }

        private void TxtTo_Enter(object sender, EventArgs e)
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
                    MessageBox.Show("Invalidate Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
        }

        private void TxtTo_Validated(object sender, EventArgs e)
        {

        }

        private bool ChkInnerQty()
        {
            Stringcheck();
            bool ChkQty = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;
            // if ((DtData2.Rows[inti]["PoAmdNo"].ToString() == TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["ScheduleNo"].ToString() == TxtScheduleNo.Text) & (DtData2.Rows[inti]["ItemCode"].ToString() == Convert.ToString(FlexGrdSuppSchAmd[currentrow, 1])))
            try
            {
                DTMain.Columns.Add(new DataColumn("PoAmdNo1", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ScheduleNo1", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ItemCode1", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));

                for (int i = 0; i < FlexGrdSuppSchAmd.Rows.Count - 1; i++)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["PoAmdNo1"] = Convert.ToString(TxtLocationCode.Text + TxtAmendNo.Text + "/" + TxtAccYear.Text.Trim());
                    DRow1["ScheduleNo1"] = Convert.ToString(TxtScheduleNo.Text);
                    DRow1["ItemCode1"] = Convert.ToString(FlexGrdSuppSchAmd[i + 1, 1]);
                    DRow1["ScheduleQty"] = Convert.ToDouble(FlexGrdSuppSchAmd[i + 1, 5]);
                    DTMain.Rows.Add(DRow1);
                }

                if (DtData2.Rows.Count > 0)
                {
                    for (int i = 0; i < DTMain.Rows.Count; i++)
                    {
                        if (DTMain.Rows[i]["PoAmdNo1"].ToString() != "" && DTMain.Rows[i]["ScheduleNo1"].ToString() != "" && DTMain.Rows[i]["ItemCode1"].ToString() != "")
                        {
                            var Results = from row in DtData2.AsEnumerable()
                                          where ((row.Field<string>("PoAmdNo") == DTMain.Rows[i]["PoAmdNo1"].ToString()) && (row.Field<string>("ScheduleNo") == DTMain.Rows[i]["ScheduleNo1"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode1"].ToString()))
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }

                            if (Found.Rows.Count > 0)
                            {
                                var newSort = from row in DtData2.AsEnumerable()
                                              where ((row.Field<string>("PoAmdNo") == DTMain.Rows[i]["PoAmdNo1"].ToString()) && (row.Field<string>("ScheduleNo") == DTMain.Rows[i]["ScheduleNo1"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode1"].ToString()))
                                              group row by new { PoAmdNo = row.Field<string>("PoAmdNo"), ScheduleNo = row.Field<string>("ScheduleNo"), ItemCode = row.Field<string>("ItemCode") } into grp
                                              select new
                                              {
                                                  PoAmdNo1 = grp.Key.PoAmdNo,
                                                  ScheduleNo1 = grp.Key.ScheduleNo,
                                                  ItemCode = grp.Key.ItemCode,
                                                  ScheduleQty = grp.Sum(r => r.Field<Decimal>("ScheduleQty"))
                                              };


                                DataTable dt = new DataTable();
                                dt.Columns.Add("PoAmdNo1", typeof(string));
                                dt.Columns.Add("ScheduleNo1", typeof(string));
                                dt.Columns.Add("ItemCode", typeof(string));
                                dt.Columns.Add("ScheduleQty", typeof(double));

                                //foreach (var item in newSort)
                                //{
                                //    dt.Rows.Add(item.PoAmdNo1, item.ScheduleNo1, item.ItemCode, item.ScheduleQty);
                                //}

                                //if (DTMain.Rows[i]["ScheduleQty"].ToString() != dt.Rows[0]["ScheduleQty"].ToString())
                                //{
                                //    int k = i + 1;
                                //    MessageBox.Show("Schedule qty is Mismatched in Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                //    ChkQty = false;
                                //    return false;
                                //}

                            }
                            //else
                            //{
                            //    int k = i + 1;
                            //    MessageBox.Show("Schedule date and schedule qty should not be empty for Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            //    ChkQty = false;
                            //    return false;
                            //}
                        }

                    }
                }
                DTMain.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
            return ChkQty;
        }

        private void groupBox5_Enter(object sender, EventArgs e)
        {

        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void FlexGrdSuppSchAmd_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlexGrdSuppSchAmd.Cols[8].Editor = this.textBox2;
            FlexGrdSuppSchAmd.Cols[5].Editor = this.textBox1;
        }



        private void Stringcheck()
        {
            for (int i = 0; i < FlexGrdSuppSchAmd.Rows.Count - 1; i++)
            {
                if(Convert.ToString(FlexGrdSuppSchAmd[i+1,6])=="")
                {
                    FlexGrdSuppSchAmd[i + 1, 6] = "0.00";
                }
                if (Convert.ToString(FlexGrdSuppSchAmd[i + 1, 10]) == "")
                {
                    FlexGrdSuppSchAmd[i + 1, 10] = "0.00";
                }

            }
        }
        private void Amount(int row)
        {
            if (FlexGrdSuppSchAmd[row, 1] != null &&
                FlexGrdSuppSchAmd[row, 6] != null &&
                FlexGrdSuppSchAmd[row, 6].ToString() != "")
            {
                double Rate = Convert.ToDouble(
                    SW.SWGet_NameTwo("Rate", "tbl_posupplierdt",
                    "PoNO", TxtPONo.Text,
                    "Itemcode", Convert.ToString(FlexGrdSuppSchAmd[row, 1]))
                );

                double AmendmentQty = Convert.ToDouble(FlexGrdSuppSchAmd[row, 6]);

                double Amt = AmendmentQty * Rate;

                FlexGrdSuppSchAmd[row, 10] = Amt;
            }
        }

        private void FlexGrdSuppSchAmd_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();
            if (e.Col == 6)   // AmendmentQty column
            {
                Amount(e.Row);
            }
        }

        private void FlexGrdSSuppSchAmnd_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(FlexGrdSSuppSchAmnd);
            FlexGrdSSuppSchAmnd.Select(1, 1);
        }

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SubItem");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
            FrmV.ShowDialog(this);
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            int KeyCode = (int)Keys.F1;
            if ((int)e.KeyCode == KeyCode)
            {
                Callsearch("SubItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SubItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                e.Handled = true;
            }
        }

        private void FlexGrdSuppSchAmd_DoubleClick(object sender, EventArgs e)
          {
        //    Callsearch("PONOITEM");
        //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
        //    FrmV.ShowDialog(this);
            try
            {
                if (FlexGrdSuppSchAmd.RowSel >= 1)
                {
                    if (FlexGrdSuppSchAmd.MouseRow > 0)
                    {
                        if (FlexGrdSuppSchAmd.ColSel == 1)
                        {
                            DataSet dt = new DataSet();
                            dt = BL.Purchasesettingscreenselectdt("SelectSuppF1", "");
                            int row1 = dt.Tables[0].Rows.Count;
                            if (row1 > 0)
                            {
                                if (Convert.ToInt32(dt.Tables[0].Rows[0]["SupplieritemF1"]) == 1)
                                {
                                    Callsearch("PONOITEM");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                                    FrmV.ShowDialog(this);
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void button1_Click_1(object sender, EventArgs e)
        {

        }

        private void CmbStatus_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (CmbStatus.Text == "Approved")
                {
                    CmbStatus.BackColor = Color.Green;
                    CmbStatus.SelectedItem = false;
                }
                else if (CmbStatus.Text == "Not Approved")
                {
                    CmbStatus.BackColor = Color.OrangeRed;
                }
                else if (CmbStatus.Text == "Pending")
                {
                    CmbStatus.BackColor = Color.Red;
                }
            }
        }

        private void CmbStatus_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (CmbStatus.Text == "Approved")
                {
                    CmbStatus.BackColor = Color.Green;
                    CmbStatus.SelectedItem = false;
                }
                else if (CmbStatus.Text == "Not Approved")
                {
                    CmbStatus.BackColor = Color.OrangeRed;
                }
                else if (CmbStatus.Text == "Pending")
                {
                    CmbStatus.BackColor = Color.Red;
                }
            }
        }

        private void CmbStatus_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbStatus_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbStatus_BackColorChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (CmbStatus.Text == "Approved")
                {
                    CmbStatus.BackColor = Color.Green;
                    CmbStatus.SelectedItem = false;
                }
                else if (CmbStatus.Text == "Not Approved")
                {
                    CmbStatus.BackColor = Color.OrangeRed;
                }
                else if (CmbStatus.Text == "Pending")
                {
                    CmbStatus.BackColor = Color.Red;
                }
            }
        }
        private string checkdate()
        {

            string sMonth = Cmbmonth.Text;
            string MonthNo = "";
            switch (sMonth)
            {
                case "Jan":
                    MonthNo = "01";
                    break;
                case "Feb":
                    MonthNo = "02";
                    break;
                case "Mar":
                    MonthNo = "03";
                    break;
                case "Apr":
                    MonthNo = "04";
                    break;
                case "May":
                    MonthNo = "05";
                    break;
                case "Jun":
                    MonthNo = "06";
                    break;
                case "Jul":
                    MonthNo = "07";
                    break;
                case "Aug":
                    MonthNo = "08";
                    break;
                case "Sep":
                    MonthNo = "09";
                    break;
                case "Oct":
                    MonthNo = "10";
                    break;
                case "Nov":
                    MonthNo = "11";
                    break;
                case "Dec":
                    MonthNo = "12";
                    break;
            }
            return MonthNo;

        }

        private void Cmbmonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (Cmbmonth.Text != "Select" && BtnSubmit.Text == "&Submit")
            {
                int month = Cmbmonth.SelectedIndex;
                int Year = Convert.ToInt32(TxtYear.Text);
                DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                DTPFrom.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
                DTPTo.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
                if (Convert.ToDateTime(DTPTo.Text) > Convert.ToDateTime(SW.SWGet_Name("Valid", "ViwSupPoAmd", "PoNo", TxtPONo.Text)))
                {
                    DTPTo.Text = Convert.ToDateTime(SW.SWGet_Name("Valid", "ViwSupPoAmd", "PoNo", TxtPONo.Text)).ToString("dd/MM/yyyy");
                    MessageBox.Show(" PO Valid date Greater than Schedule date :" + Convert.ToDateTime(SW.SWGet_Name("Valid", "ViwSupPoAmd", "PoNo", TxtPONo.Text)).ToString("dd/MM/yyyy"), SW.strCompanyName);
                    return;
                }
            }
        }

        private void FlexGrdSuppSchAmd_ClientSizeChanged(object sender, EventArgs e)
        {

        }

        private void TxtScheduleMonth_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SCheduleMonthAmd");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
            FrmV.ShowDialog(this);
        }

        private void TxtScheduleMonth_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SCheduleMonthAmd");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtScheduleMonth_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SCheduleMonthAmd");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SupSchPoAmd");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void LblHelp_Click(object sender, EventArgs e)
        {

        }

        private void TxtAmendNo_TextChanged(object sender, EventArgs e)
        {

        }
    }

}
