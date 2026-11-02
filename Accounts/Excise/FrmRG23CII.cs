using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmRG23CII : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
       
        SqlCommand cmd;
         int IncNo;

        public FrmRG23CII()
        {
            InitializeComponent();
        }

        private void FrmSCQuot_Load(object sender, EventArgs e)
        {
           
        }

        private void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_RG23CIIHd", "IncNo", "", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "");
            //IncNo = SW.SWGetMaxCode("Tbl_RG23CIIHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
            txtRGNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
            TxtDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            txtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());
        }

        private void FrmSCQuot_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void ChangeRecord(String StrAction)
        {
            try
            {
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void PreviousOpening()
        {
            SqlConnection con = SW.SwotConnection();
            con.Open();
            String StrSql = "select TotEd,TotCess,TotShCess from Tbl_RG23AHd where EntryDate in (Select MAX(EntryDate) from Tbl_RG23CIIHd)";
            cmd = new SqlCommand(StrSql, con);
            SqlDataReader dr = cmd.ExecuteReader();
            if (dr.Read())
            {
                txtOpenEdAmt.Text = Convert.ToString(dr["TotEd"].ToString());
                txtOpenCessAmt.Text = Convert.ToString(dr["TotCess"].ToString());
                txtOpenShCessAmt.Text = Convert.ToString(dr["TotShCess"].ToString());
            }
            dr.Close();
            con.Close();
        }



        private void InsertTable(string FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = txtRGNo.Text + "/" + txtAccyear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("RGNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("RecedDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("OpBalEd", typeof(string)));
            DtData.Columns.Add(new DataColumn("OpBalCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("OpShCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("SupplierName", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillEd", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("BillShCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("InvNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("InvDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("InvEd", typeof(string)));
            DtData.Columns.Add(new DataColumn("InvCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("InvShCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("FinalEd", typeof(string)));
            DtData.Columns.Add(new DataColumn("FinalCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("FinalShCess", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdRG23C.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["RGNo"] = Convert.ToString(com);
                DRow["RecedDate"] = Convert.ToString(GrdRG23C.Rows[i].Cells[0].Value);
                DRow["OpBalEd"] = Convert.ToString(GrdRG23C.Rows[i].Cells[1].Value);
                DRow["OpBalCess"] = Convert.ToString(GrdRG23C.Rows[i].Cells[2].Value);
                DRow["OpShCess"] = Convert.ToString(GrdRG23C.Rows[i].Cells[3].Value);
                DRow["BillNo"] = Convert.ToString(GrdRG23C.Rows[i].Cells[4].Value);
                DRow["BillDate"] = Convert.ToString(GrdRG23C.Rows[i].Cells[5].Value);
                DRow["SupplierName"] = Convert.ToString(GrdRG23C.Rows[i].Cells[6].Value);
                DRow["BillEd"] = Convert.ToString(GrdRG23C.Rows[i].Cells[7].Value);
                DRow["BillCess"] = Convert.ToString(GrdRG23C.Rows[i].Cells[8].Value);
                DRow["BillShCess"] = Convert.ToString(GrdRG23C.Rows[i].Cells[9].Value);
                DRow["InvNo"] = Convert.ToString(GrdRG23C.Rows[i].Cells[10].Value);
                DRow["InvDate"] = Convert.ToString(GrdRG23C.Rows[i].Cells[11].Value);
                DRow["InvEd"] = Convert.ToString(GrdRG23C.Rows[i].Cells[12].Value);
                DRow["InvCess"] = Convert.ToString(GrdRG23C.Rows[i].Cells[13].Value);
                DRow["InvShCess"] = Convert.ToString(GrdRG23C.Rows[i].Cells[14].Value);
                DRow["FinalEd"] = Convert.ToString(GrdRG23C.Rows[i].Cells[15].Value);
                DRow["FinalCess"] = Convert.ToString(GrdRG23C.Rows[i].Cells[16].Value);
                DRow["FinalShCess"] = Convert.ToString(GrdRG23C.Rows[i].Cells[17].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.RG23CII(com.ToString(), TxtDate.Text, TxtFromDt.Text, TxttoDate.Text, txtOpenEdAmt.Text,
            txtOpenCessAmt.Text, txtOpenShCessAmt.Text, TxtBillEdAmt.Text, TxtBillCessAmt.Text,
            TxtBillShCessAmt.Text, TxtInvEdAmt.Text, TxtInvCessAmt.Text, TxtInvShCessAmt.Text,
            TxtTotEdAmt.Text, TxtTotCessAmt.Text, TxtTotShCessAmt.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), txtRGNo.Text, txtAccyear.Text, FlagType, DtAllocate, TxtLocCode.Text,
            txtMinBal.Text,txtSerialNo.Text);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdRG23C.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Excise", "RG23CII");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP1.Value = DateTime.Now;
                txtRGNo.Clear();
                FillGrid();
                TxtLocCode.Focus();
                CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void textboxclear()
        {
            TxtBillEdAmt.Clear();
            TxtBillCessAmt.Clear();
            TxtBillShCessAmt.Clear();
            TxtInvEdAmt.Clear();
            TxtInvCessAmt.Clear();
            TxtInvShCessAmt.Clear();
            TxtTotEdAmt.Clear();
            TxtTotCessAmt.Clear();
            TxtTotShCessAmt.Clear();
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "RG23C":
                        SW.SWComSearch("select distinct RGNo,EntryDate,FromDate,ToDate from Tbl_RG23CIIHd", "RG23C", "RGNo", "EntryDate", this, "", "RG No", "Entry Date", "Desc", "FromDate", "From Date", "ToDate", "To Date", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "RG23CII":
                        TxtSRGNo.Text = Convert.ToString(FrmView.listvar);
                        break;

                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String RGNo, String FlagType)
        {
            try
            {
                DtData1 = BL.SelectRG23CII("SelectHd", txtRGNo.Text,TxtFromDt.Text,TxttoDate.Text);

                if (DtData1.Rows.Count > 0)
                {
                    string po = Convert.ToString(GrdSRG23CII.CurrentRow.Cells[0].Value);
                    string[] no = po.Split('/');

                    txtRGNo.Text = no[0].Substring(no[0].Length - 5, 5);
                    GrdRG23C.Rows.Clear();

                    for (int i = 0; i <= DtData1.Rows.Count - 1; i++)
                    {
                        txtOpenEdAmt.Text = DtData1.Rows[i]["OpenEdAmt"].ToString();
                        txtOpenCessAmt.Text = DtData1.Rows[i]["OpenChessAmt"].ToString();
                        txtOpenShCessAmt.Text = DtData1.Rows[i]["OpenShCessAmt"].ToString();
                        TxtBillEdAmt.Text = DtData1.Rows[i]["BillEdTot"].ToString();
                        TxtBillCessAmt.Text = DtData1.Rows[i]["BillCessTot"].ToString();
                        TxtBillShCessAmt.Text = DtData1.Rows[i]["BillShCess"].ToString();
                        TxtInvEdAmt.Text = DtData1.Rows[i]["InvEdTot"].ToString();
                        TxtInvCessAmt.Text = DtData1.Rows[i]["InvChessTot"].ToString();
                        TxtInvShCessAmt.Text = DtData1.Rows[i]["InvShCessTot"].ToString();
                        TxtTotEdAmt.Text = DtData1.Rows[i]["TotEd"].ToString();
                        TxtTotCessAmt.Text = DtData1.Rows[i]["TotCess"].ToString();
                        TxtTotShCessAmt.Text = DtData1.Rows[i]["TotShCess"].ToString();
                        txtAccyear.Text = DtData1.Rows[i]["Accyear"].ToString();
                        txtMinBal.Text = DtData1.Rows[i]["MinBalance"].ToString();
                        txtSerialNo.Text = DtData1.Rows[i]["SerialNo"].ToString();
                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void flexigridprocess1(String Rgno,String cond)
        {
            try
            {
                if (TxtFromDt.Text != "")
                {
                    if (TxttoDate.Text != "")
                    {
                        Double OpEdAmt, OpCessAmt, OpShCessAmt, BillEd, Invamt, BillCess, BillShCess, BalEd, BalCess, BalShCess;
                        BalEd = 0; BillEd = 0;
                        DataTable DS = new DataTable();

                        DS = BL.SelectRG23CII("SelectDt",Rgno , TxtFromDt.Text, TxttoDate.Text);

                        if (DS.Rows.Count > 0)
                        {
                            GrdRG23C1.Rows.Count = 6;
                            GrdRG23C1.Rows.Fixed = 6;
                            GrdRG23C1.Cols.Count = 26;
                            // allow merging (that's the whole point)

                            //set merging, dragging and freezing permissions
                            GrdRG23C1.AllowMerging = AllowMergingEnum.RestrictCols;
                            GrdRG23C1.AllowDragging = AllowDraggingEnum.Both;
                            GrdRG23C1.AllowFreezing = AllowFreezingEnum.Both;



                            for (int i = 0; i < GrdRG23C1.Cols.Count; i++)
                                GrdRG23C1[0, i] = "ISMART  " + SW.AccountYear().ToString();
                            for (int i = 0; i < GrdRG23C1.Cols.Count; i++)
                                GrdRG23C1[1, i] = Convert.ToDateTime(TxtFromDt.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxttoDate.Text).ToString("dd / MMM / yyyy");
                            for (int i = 0; i < GrdRG23C1.Cols.Count; i++)
                                GrdRG23C1[2, i] = "FORM R.G. - 23 C PART - II ENTRY BOOK OF DUTY CREDIT ON CAPITAL GOODS  " + SW.AccountYear().ToString();

                            GrdRG23C1[3, 0] = "SLNo";
                            // GrdRG23A[4, 0] = "SLNo";
                            GrdRG23C1[3, 1] = "RecdDate";
                            // GrdRG23A[4, 1] = "Date";
                            GrdRG23C1[3, 2] = "Opening Balance of Duty in credit";
                            GrdRG23C1[3, 3] = "Opening Balance of Duty in credit";
                            GrdRG23C1[3, 4] = "Opening Balance of Duty in credit";
                            GrdRG23C1[4, 2] = "Basic Excise duty & additional Duty of Customs equivalent to basic Excise Duty";
                            GrdRG23C1[4, 3] = "Edu.     Cess";
                            GrdRG23C1[4, 4] = " H.Edu.Cess";

                            GrdRG23C1[3, 5] = "Document Particulers Fresh Credit Allowed ";
                            GrdRG23C1[3, 6] = "Document Particulers Fresh Credit Allowed ";
                            GrdRG23C1[3, 7] = "Document Particulers Fresh Credit Allowed ";
                            GrdRG23C1[3, 8] = "Document Particulers Fresh Credit Allowed ";
                            GrdRG23C1[4, 5] = "Invoice  bill of Entry No.and date";
                            GrdRG23C1[4, 6] = "ECC Code of Supplier";
                            GrdRG23C1[4, 7] = "Range/Div.Customs House from where received";
                            GrdRG23C1[4, 8] = "Folio & Entry No.in       Part-1";

                            GrdRG23C1[3, 9] = "Amount of fresh credit allowed";
                            GrdRG23C1[3, 10] = "Amount of fresh credit allowed";
                            GrdRG23C1[3, 11] = "Amount of fresh credit allowed";

                            GrdRG23C1[4, 9] = "Basic            Excise duty ";
                            GrdRG23C1[4, 10] = "Edu. Cess ";
                            GrdRG23C1[4, 11] = " H.Edu.Cess ";

                            GrdRG23C1[3, 12] = "Total credit available";
                            GrdRG23C1[3, 13] = "Total credit available";
                            GrdRG23C1[3, 14] = "Total credit available";
                            GrdRG23C1[4, 12] = "Basic            Excise duty ";
                            GrdRG23C1[4, 13] = "Edu. Cess ";
                            GrdRG23C1[4, 14] = "H.Edu.Cess ";

                            GrdRG23C1[3, 15] = "Debit ";
                            GrdRG23C1[3, 16] = "Debit ";
                            GrdRG23C1[3, 17] = "Debit ";
                            GrdRG23C1[3, 18] = "Debit ";
                            GrdRG23C1[3, 19] = "Debit ";
                            GrdRG23C1[3, 20] = "Debit ";

                            GrdRG23C1[4, 15] = "Invoice other approved document  No.and date";
                            GrdRG23C1[4, 16] = "CET Sub-heading";
                            GrdRG23C1[4, 17] = "ECC No.";
                            GrdRG23C1[4, 18] = "Basic Excise duty ";
                            GrdRG23C1[4, 19] = "Edu. Cess";
                            GrdRG23C1[4, 20] = " H.Edu.Cess";

                            GrdRG23C1[3, 21] = "Balance of Credit";
                            GrdRG23C1[3, 22] = "Balance of Credit";
                            GrdRG23C1[3, 23] = "Balance of Credit";
                            GrdRG23C1[4, 21] = "Basic Excise duty ";
                            GrdRG23C1[4, 22] = "Edu. Cess";
                            GrdRG23C1[4, 23] = "H.Edu.Cess";

                            GrdRG23C1[3, 24] = "Central Excise Officers initials";
                            GrdRG23C1[3, 25] = "Remarks";


                            GrdRG23C1[5, 0] = "[1]";//1
                            GrdRG23C1[5, 1] = "[2]";//2
                            GrdRG23C1[5, 2] = "[3(A)]";//3
                            GrdRG23C1[5, 3] = "[3(B)]";//4
                            GrdRG23C1[5, 4] = "[3(C)]";//5
                            GrdRG23C1[5, 5] = "[4(A)]";//6
                            GrdRG23C1[5, 6] = "[4(B)]";//7
                            GrdRG23C1[5, 7] = "[5]";//8
                            GrdRG23C1[5, 8] = "[6]";//9
                            GrdRG23C1[5, 9] = "[7]";//10
                            GrdRG23C1[5, 10] = "[8(A)]";//11
                            GrdRG23C1[5, 11] = "[8(B)]";//12
                            GrdRG23C1[5, 12] = "[8(C)]";//13
                            GrdRG23C1[5, 13] = "[9(A)]";//14
                            GrdRG23C1[5, 14] = "[9(B)]";//15
                            GrdRG23C1[5, 15] = "[9(C)]";//16
                            GrdRG23C1[5, 16] = "[10(A)]";//17
                            GrdRG23C1[5, 17] = "[10(B)]";//18
                            GrdRG23C1[5, 18] = "[10(C)]";//19
                            GrdRG23C1[5, 19] = "[11]";//20
                            GrdRG23C1[5, 20] = "[12(A)]";//21
                            GrdRG23C1[5, 21] = "[12(B)]";//22
                            GrdRG23C1[5, 22] = "[13(A)]";//23
                            GrdRG23C1[5, 23] = "[13(B)]";//24
                            GrdRG23C1[5, 24] = "[13(C)]";//25


                            GrdRG23C1.Rows[0].AllowMerging = true;
                            GrdRG23C1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23C1.Rows[1].AllowMerging = true;
                            GrdRG23C1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23C1.Rows[2].AllowMerging = true;
                            GrdRG23C1.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23C1.Rows[3].AllowMerging = true;
                            GrdRG23C1.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23C1.Rows[4].AllowMerging = true;
                            GrdRG23C1.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23C1.Cols[0].AllowMerging = true;
                            GrdRG23C1.Cols[1].AllowMerging = true;
                            GrdRG23C1.Cols[2].AllowMerging = true;
                            GrdRG23C1.Cols[3].AllowMerging = true;
                            GrdRG23C1.Cols[4].AllowMerging = true;
                            GrdRG23C1.Cols[5].AllowMerging = true;
                            GrdRG23C1.Cols[6].AllowMerging = true;
                            GrdRG23C1.Cols[7].AllowMerging = true;
                            GrdRG23C1.Cols[10].AllowMerging = true;
                            GrdRG23C1.Rows[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                            GrdRG23C1.Styles[CellStyleEnum.Normal].WordWrap = true;
                            GrdRG23C1.AllowResizing = AllowResizingEnum.Rows;
                            GrdRG23C1.AutoSizeRows();

                            CellStyle s = GrdRG23C1.Styles.Add("CenterAlign");
                            s.TextAlign = TextAlignEnum.CenterCenter;
                            s = GrdRG23C1.Styles.Add("WordWrap");
                            s.WordWrap = true;

                            GrdRG23C1.ExtendLastCol = true;
                            //////GrdTrial.Cols[0].Width = GrdTrial.Cols.DefaultSize / 4;
                            GrdRG23C1.Tree.Style = TreeStyleFlags.Simple;
                            GrdRG23C1.Tree.Column = 0;


                            GrdRG23C1.Cols[0].Width = 50;
                            GrdRG23C1.Cols[1].Width = 100;
                            GrdRG23C1.Cols[2].Width = 200;
                            GrdRG23C1.Cols[3].Width = 100;
                            GrdRG23C1.Cols[4].Width = 150;
                            GrdRG23C1.Cols[5].Width = 200;
                            GrdRG23C1.Cols[6].Width = 150;
                            GrdRG23C1.Cols[7].Width = 150;
                            GrdRG23C1.Cols[8].Width = 100;
                            GrdRG23C1.Cols[9].Width = 100;
                            GrdRG23C1.Cols[10].Width = 100;
                            GrdRG23C1.Cols[11].Width = 200;
                            GrdRG23C1.Cols[15].Width = 300;
                            GrdRG23C1.Cols[16].Width = 300;
                            GrdRG23C1.Cols[17].Width = 300;
                            GrdRG23C1.Cols[18].Width = 300;
                            //GrdRG23A.Rows[3].Height = 30;
                        }
                        //else
                        //{
                        //    MessageBox.Show("No Records Found");
                        //    GrdRG23C1.Rows.Count = 6;
                        //}

                        for (int i = 0; i < DS.Rows.Count; i++)
                        {
                            GrdRG23C1.Rows.Add();


                            GrdRG23C1[GrdRG23C1.Rows.Count - 1, 1] = Convert.ToDateTime(DS.Rows[i]["RecedDate"]).ToString("dd/MM/yyyy");
                            GrdRG23C1[GrdRG23C1.Rows.Count - 1, 5] = DS.Rows[i]["BillNo"].ToString() + " - " + Convert.ToDateTime(DS.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");

                          //  GrdRG23C1[GrdRG23C1.Rows.Count - 1, 16] = DS.Rows[i]["InvoiceNo"].ToString() + "-" + Convert.ToDateTime(DS.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");

                          //  GrdRG23C1[GrdRG23C1.Rows.Count - 1, 22] = DS.Rows[i]["ServiceTaxAmt"].ToString();


                        }
                        RowHeaderNoComp(GrdRG23C1);

                    }
                    else
                    {
                        MessageBox.Show("Enter TO Date", SW.strCompanyName);
                    }

                }
                else
                {
                    MessageBox.Show("Enter From Date", SW.strCompanyName);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }
        public void DisplayDtTable(String RGNo, String Type)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.SelectRG23CII("SelectDt", RGNo, TxtFromDt.Text, TxttoDate.Text);
                flexigridprocess1(RGNo, "SelectDt");
                int row = 0;
                if (Dt.Rows.Count > 0)
                {
                    GrdRG23C.Rows.Clear();

                    for (int i = 0; i <= Dt.Rows.Count - 1; i++)
                    {
                        GrdRG23C.Rows.Add();
                        GrdRG23C.Rows[row].Cells[0].Value = Convert.ToDateTime(Dt.Rows[i]["RecedDate"]).ToString("dd/MM/yyyy");
                        GrdRG23C.Rows[row].Cells[1].Value = Dt.Rows[i]["OpBalEd"].ToString();
                        GrdRG23C.Rows[row].Cells[2].Value = Dt.Rows[i]["OpBalCess"].ToString();
                        GrdRG23C.Rows[row].Cells[3].Value = Dt.Rows[i]["OpShCess"].ToString();
                        GrdRG23C.Rows[row].Cells[4].Value = Dt.Rows[i]["BillNo"].ToString();
                        GrdRG23C.Rows[row].Cells[6].Value = Dt.Rows[i]["SupplierName"].ToString();
                        GrdRG23C.Rows[row].Cells[7].Value = Dt.Rows[i]["BillEd"].ToString();
                        GrdRG23C.Rows[row].Cells[8].Value = Dt.Rows[i]["BillCess"].ToString();
                        GrdRG23C.Rows[row].Cells[9].Value = Dt.Rows[i]["BillShCess"].ToString();
                        GrdRG23C.Rows[row].Cells[10].Value = Dt.Rows[i]["InvNo"].ToString();

                        if (Convert.ToString(Dt.Rows[i]["InvDate"]) == "")
                        {
                            GrdRG23C.Rows[row].Cells[11].Value = "";
                        }
                        else
                        {
                            GrdRG23C.Rows[row].Cells[11].Value = (Convert.ToDateTime(Dt.Rows[i]["InvDate"]).ToString("dd/MM/yyyy"));
                        }

                        // GrdRG23C.Rows[row].Cells[11].Value = Convert.ToDateTime(TheReader["InvDate"]).ToString("dd/MM/yyyy");

                        GrdRG23C.Rows[row].Cells[12].Value = Dt.Rows[i]["InvEd"].ToString();
                        GrdRG23C.Rows[row].Cells[13].Value = Dt.Rows[i]["InvCess"].ToString();
                        GrdRG23C.Rows[row].Cells[14].Value = Dt.Rows[i]["InvShCess"].ToString();
                        GrdRG23C.Rows[row].Cells[15].Value = Dt.Rows[i]["FinalEd"].ToString();
                        GrdRG23C.Rows[row].Cells[16].Value = Dt.Rows[i]["FinalCess"].ToString();
                        GrdRG23C.Rows[row].Cells[17].Value = Dt.Rows[i]["FinalShCess"].ToString();
                        row += 1;
                    }
                    //  }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRoundAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtSubContName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtSubTotal_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtNetamt_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtRoundAmt_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtSerTaxAmt_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtCessAmt_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtShAmt_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtInnPoNo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtInnPoNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtInnPodate_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtInnPodate_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtInnPartCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtInnPartCode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtinnerPartName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtinnerPartName_KeyPress(object sender, KeyPressEventArgs e)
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

      
        private void FillGrid()
        {
            GrdSRG23CII.Rows.Clear();
            GrdSRG23CII.Rows.Clear();
            DataTable Dt = new DataTable();
            Dt = BL.SelectRG23CII("FillGrid", "", "", "");
            int row = Dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSRG23CII.Rows.Add();
                    GrdSRG23CII.Rows[i].Cells[0].Value = Dt.Rows[i]["RGNo"].ToString();
                    GrdSRG23CII.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdSRG23CII.Rows[i].Cells[2].Value = Convert.ToDateTime(Dt.Rows[i]["FromDate"]).ToString("dd/MM/yyyy");
                    GrdSRG23CII.Rows[i].Cells[3].Value = Convert.ToDateTime(Dt.Rows[i]["ToDate"]).ToString("dd/MM/yyyy");
                }
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSRGNo.Clear();
                FillGrid();
                TxtSRGNo.Focus();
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
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_RG23CIIHd", "RGNo", txtRGNo.Text + "/" + txtAccyear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdRG23C))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            CodeGen();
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
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Excise", "RG23CII");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    GrdRG23C.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    //DTP1.Value = DateTime.Now;
                    FillGrid();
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

        private void TxtPoNo1_TextChanged(object sender, EventArgs e)
        {
            
        }

       
        private void txtServiceTaxName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ServiceTax");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCPo");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtServiceTaxName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("ServiceTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCPo");
                    FrmV.Show(this);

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

        private void txtServiceTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar.ToString() != "\r")
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCPo");
                    FrmV.Show(this);
                    e.Handled = true;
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

       
       


       
        private void CmbModeOfDis_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void TxtSPONo_DoubleClick(object sender, EventArgs e)
        {
           
        }

        private void TxtSPONo_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtSPONo_Leave(object sender, EventArgs e)
        {
            
        }

        private void TxtSPONo_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void TxtSPONo_KeyPress(object sender, KeyPressEventArgs e)
        {
           
            
        }

        private void TxtDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDate);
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

        private void TxtDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDate.Text.Length < 10)
                {
                    SW.IsDate(TxtDate.Text);
                    TxtDate.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_Validated(object sender, EventArgs e)
        {
            try
            {
                SW.IsDate(TxtDate.Text);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {
                TxtDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDt_Enter(object sender, EventArgs e)
        {
            try
            {

                SW.VisibleF1Hlp(TxtFromDt, LblDate, 0);
                LblDate.Visible = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFromDt);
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

        private void TxtFromDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtFromDt.Text.Length < 10)
                {
                    SW.IsDate(TxtFromDt.Text);
                    TxtFromDt.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {

                TxtFromDt.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");

            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxttoDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxttoDate, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            
        }

        private void TxttoDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxttoDate);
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

        private void TxttoDate_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxttoDate.Text != "")
                {
                    LblDate.Visible = false;
                    if (TxttoDate.Text.Length < 10)
                    {
                        SW.IsDate(TxttoDate.Text);
                        TxttoDate.Clear();
                    }
                    else
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDt.Text), Convert.ToDateTime(TxttoDate.Text), "From Date") == false)
                        {
                            TxttoDate.Text = "";
                            TxttoDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {
                TxttoDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtOpenEdAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(txtOpenEdAmt.Text, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtOpenShCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(txtOpenShCessAmt.Text, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

        private void TxtBillEdAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtBillCessAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtBillShCessAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtInvEdAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtInvCessAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtInvShCessAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtTotEdAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtTotCessAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtTotShCessAmt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdRG23C_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (Convert.ToString(GrdRG23C.CurrentRow.Cells[0].Value) == "" || GrdRG23C.CurrentRow.Cells[0].Value == null)
                {
                    if (GrdRG23C.RowCount > 1)
                    {
                        LblDelRow.Visible = true;
                    }
                    else
                    {
                        LblDelRow.Visible = false;
                    }
                }
                //LblRowIns.Visible = true;

                //SubTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
           
        }
        private void SubTotal()
        {
            Double _TotEDAmt, _TotCessAmt, _TotSHcessAmt, _TotInvEDAmt, _TotInvCessAmt, _TotInvSHcessAmt, _GridAmtEd, _GridAmtCess, _GridAmtShcess, _GridInvEd, _GridInvCess, _GridInvShcess;
            _TotEDAmt = 0; _TotCessAmt = 0; _TotSHcessAmt = 0; _TotInvEDAmt = 0; _TotInvCessAmt = 0; _TotInvSHcessAmt = 0;
            _GridAmtEd = 0; _GridAmtCess = 0; _GridAmtShcess = 0; _GridInvEd = 0; _GridInvCess = 0; _GridInvShcess = 0;
            for (int i = 0; i < GrdRG23C.RowCount - 1; i++)
            {
                _GridAmtEd = Convert.ToDouble(GrdRG23C.Rows[i].Cells[7].Value);
                _TotEDAmt = _TotEDAmt + _GridAmtEd;

                _GridAmtCess = Convert.ToDouble(GrdRG23C.Rows[i].Cells[8].Value);
                _TotCessAmt = _TotCessAmt + _GridAmtCess;

                _GridAmtShcess = Convert.ToDouble(GrdRG23C.Rows[i].Cells[9].Value);
                _TotSHcessAmt = _TotSHcessAmt + _GridAmtShcess;

                _GridInvEd = Convert.ToDouble(GrdRG23C.Rows[i].Cells[12].Value);
                _TotInvEDAmt = _TotInvEDAmt + _GridInvEd;

                _GridInvCess = Convert.ToDouble(GrdRG23C.Rows[i].Cells[13].Value);
                _TotInvCessAmt = _TotInvCessAmt + _GridInvCess;

                _GridInvShcess = Convert.ToDouble(GrdRG23C.Rows[i].Cells[14].Value);
                _TotInvSHcessAmt = _TotInvSHcessAmt + _GridInvShcess;

            }
            TxtBillEdAmt.Text = _TotEDAmt.ToString();
            TxtBillCessAmt.Text = _TotCessAmt.ToString();
            TxtBillShCessAmt.Text = _TotSHcessAmt.ToString();
            TxtInvEdAmt.Text = _TotInvEDAmt.ToString();
            TxtInvCessAmt.Text = _TotInvCessAmt.ToString();
            TxtInvShCessAmt.Text = _TotInvSHcessAmt.ToString();
            double EdTot, CessTot, ShTot;
            if (txtOpenEdAmt.Text == "") txtOpenEdAmt.Text = "0";
            if (txtOpenCessAmt.Text == "") txtOpenCessAmt.Text = "0";
            if (txtOpenShCessAmt.Text == "") txtOpenShCessAmt.Text = "0";
            EdTot = (Convert.ToDouble(TxtBillEdAmt.Text) + Convert.ToDouble(txtOpenEdAmt.Text) - Convert.ToDouble(TxtInvEdAmt.Text));
            TxtTotEdAmt.Text = Convert.ToString(SW.STRndFormatNo(EdTot, 2));
            CessTot = (Convert.ToDouble(TxtBillCessAmt.Text) + Convert.ToDouble(txtOpenCessAmt.Text) - Convert.ToDouble(TxtInvCessAmt.Text));
            TxtTotCessAmt.Text = Convert.ToString(SW.STRndFormatNo(CessTot, 2));
            ShTot = (Convert.ToDouble(TxtBillShCessAmt.Text) + Convert.ToDouble(txtOpenShCessAmt.Text) - Convert.ToDouble(TxtInvShCessAmt.Text));
            TxtTotShCessAmt.Text = Convert.ToString(SW.STRndFormatNo(ShTot, 2));

        }

        private void GrdRG23C_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdRG23C.CurrentRow.Cells[0].Value) == "" || GrdRG23C.CurrentRow.Cells[0].Value == null)
                {
                    if (GrdRG23C.RowCount > 1)
                    {
                        LblDelRow.Visible = true;
                    }
                    else
                    {
                        LblDelRow.Visible = false;
                    }
                }
                //LblRowIns.Visible = false;
                //SubTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        
        }

        private void GrdRG23C_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
               if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRG23C, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdRG23C.RowCount > 1)
                    {
                        if (Convert.ToString(GrdRG23C.CurrentRow.Cells[0].Value) == "" || GrdRG23C.CurrentRow.Cells[0].Value == null)
                        {
                            SW.STRowDelete(GrdRG23C);
                        }
                    }
                }
                //if (e.KeyCode == Keys.F3)
                //{
                //    DataGridViewRow DataGrid = new DataGridViewRow();
                //    GrdRG23C.Rows.Insert(GrdRG23C.CurrentRow.Index, DataGrid);
                //}
                SW.SWRowHeaderNo(GrdRG23C);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRG23C_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRG23C);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void gridviewprocess()
        {
            try
            {
                if (TxtFromDt.Text != "")
                {
                    if (TxttoDate.Text != "")
                    {
                        Double OpEdAmt, OpCessAmt, OpShCessAmt, BillEd, BillCess, BillShCess, BalEd, BalCess, BalShCess;
                        DataTable Dt = new DataTable();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            Dt = BL.SelectRG23CII("Process", "", TxtFromDt.Text, TxttoDate.Text);
                            //cmd = new SqlCommand("USPS_PurBillRG23C", con);
                            //cmd.CommandType = CommandType.StoredProcedure;
                            //cmd.Parameters.AddWithValue("@FromDt", TxtFromDt.Text);
                            //cmd.Parameters.AddWithValue("@ToDt", TxttoDate.Text);
                        }
                        else
                        {
                            Dt = BL.SelectRG23CII("Process2", txtRGNo.Text, TxtFromDt.Text, TxttoDate.Text);
                            //cmd = new SqlCommand("USPS_PurBillRG23CE", con);
                            //cmd.CommandType = CommandType.StoredProcedure;
                            //cmd.Parameters.AddWithValue("@FromDt", TxtFromDt.Text);
                            //cmd.Parameters.AddWithValue("@ToDt", TxttoDate.Text);
                            //cmd.Parameters.AddWithValue("@RGNo", txtRGNo.Text + "/" + txtAccyear.Text);
                        }

                        if (Dt.Rows.Count > 0)
                        {
                            GrdRG23C.Rows.Clear();
                            if (txtOpenEdAmt.Text == "") txtOpenEdAmt.Text = "0";
                            if (txtOpenCessAmt.Text == "") txtOpenCessAmt.Text = "0";
                            if (txtOpenShCessAmt.Text == "") txtOpenShCessAmt.Text = "0";

                            OpEdAmt = Convert.ToDouble(txtOpenEdAmt.Text);
                            OpCessAmt = Convert.ToDouble(txtOpenShCessAmt.Text);
                            OpShCessAmt = Convert.ToDouble(txtOpenCessAmt.Text);
                            int row = Dt.Rows.Count;
                            if (row > 0)
                            {
                                for (int i = 0; i < row; i++)
                                {
                                    String Ed, Cess, ShCess;
                                    Double dEd, dCess, dShCess;
                                    Ed = Dt.Rows[i]["ServiceTaxAmt"].ToString();
                                    dEd = Convert.ToDouble(Ed.ToString());
                                    Cess = Dt.Rows[i]["Cess"].ToString();
                                    dCess = Convert.ToDouble(Cess.ToString());
                                    ShCess = Dt.Rows[i]["ShCess"].ToString();
                                    dShCess = Convert.ToDouble(ShCess.ToString());
                                    if ((OpEdAmt - dEd >= 0) && (OpCessAmt - dCess >= 0) && (OpShCessAmt - dShCess >= 0))
                                    {
                                        GrdRG23C.Rows.Add();

                                        if (Dt.Rows[i]["VoucherDate"] != DBNull.Value)
                                        {
                                            if (OpEdAmt != null)
                                            {
                                                GrdRG23C.Rows[i].Cells[1].Value = OpEdAmt;
                                            }
                                            else
                                            {
                                                GrdRG23C.Rows[i].Cells[1].Value = 0;
                                            }
                                            if (OpCessAmt != null)
                                            {
                                                GrdRG23C.Rows[i].Cells[2].Value = OpCessAmt;
                                            }
                                            else
                                            {
                                                GrdRG23C.Rows[i].Cells[2].Value = 0;
                                            }
                                            if (OpShCessAmt != null)
                                            {
                                                GrdRG23C.Rows[i].Cells[3].Value = OpShCessAmt;
                                            }
                                            else
                                            {
                                                GrdRG23C.Rows[i].Cells[2].Value = "0";
                                            }

                                            if (Convert.ToString(Dt.Rows[i]["VoucherDate"]) == "")
                                            {
                                                GrdRG23C.Rows[i].Cells[0].Value = "";
                                            }
                                            else
                                            {
                                                GrdRG23C.Rows[i].Cells[0].Value = (Convert.ToDateTime(Dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy"));
                                            }

                                            // GrdRG23C.Rows[row].Cells[0].Value = Convert.ToDateTime(TheReader["VoucherDt"]).ToString("dd/MM/yyyy");

                                            GrdRG23C.Rows[i].Cells[4].Value = Dt.Rows[i]["BillNo"].ToString();

                                            if (Convert.ToString(Dt.Rows[i]["BillDate"]) == "" || Convert.ToDateTime(Dt.Rows[i]["BillDate"]).ToString("dd/MM/yyyy") == "01/01/1900")
                                            {
                                                GrdRG23C.Rows[i].Cells[5].Value = "";
                                            }
                                            else
                                            {
                                                GrdRG23C.Rows[i].Cells[5].Value = Convert.ToDateTime(Dt.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                                            }
                                            GrdRG23C.Rows[i].Cells[6].Value = SW.SWGet_Name("MaterialName", "Tbl_PurchaseBillItemsCapDt", "MaterialCode", Dt.Rows[i]["MaterialCode"].ToString());
                                            GrdRG23C.Rows[i].Cells[7].Value = Dt.Rows[i]["ServiceTaxValue"].ToString();
                                            GrdRG23C.Rows[i].Cells[8].Value = Dt.Rows[i]["CessAmount"].ToString();
                                            GrdRG23C.Rows[i].Cells[9].Value = Dt.Rows[i]["ShCessAmount"].ToString();
                                            GrdRG23C.Rows[i].Cells[10].Value = Dt.Rows[i]["InvoiceNo"].ToString();

                                            if (Convert.ToString(Dt.Rows[i]["InvoiceDate"]) == "" || Convert.ToDateTime(Dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy") == "01/01/1900")
                                            {
                                                GrdRG23C.Rows[i].Cells[11].Value = "";
                                            }
                                            else
                                            {
                                                GrdRG23C.Rows[i].Cells[11].Value = Convert.ToDateTime(Dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                                            }
                                            GrdRG23C.Rows[i].Cells[12].Value = Dt.Rows[i]["ServiceTaxAmt"].ToString();
                                            GrdRG23C.Rows[i].Cells[13].Value = Dt.Rows[i]["Cess"].ToString();
                                            GrdRG23C.Rows[i].Cells[14].Value = Dt.Rows[i]["ShCess"].ToString();

                                            //Calculation
                                            OpEdAmt = Convert.ToDouble(GrdRG23C.Rows[i].Cells[1].Value);
                                            OpCessAmt = Convert.ToDouble(GrdRG23C.Rows[i].Cells[2].Value);
                                            OpShCessAmt = Convert.ToDouble(GrdRG23C.Rows[i].Cells[3].Value);

                                            if (Convert.ToString(GrdRG23C.Rows[i].Cells[10].Value) != "")
                                            {
                                                BillEd = Convert.ToDouble(GrdRG23C.Rows[i].Cells[12].Value);
                                                BillCess = Convert.ToDouble(GrdRG23C.Rows[i].Cells[13].Value);
                                                BillShCess = Convert.ToDouble(GrdRG23C.Rows[i].Cells[14].Value);

                                                BalEd = OpEdAmt - BillEd;
                                                BalCess = OpCessAmt - BillCess;
                                                BalShCess = OpShCessAmt - BillShCess;

                                            }
                                            else
                                            {
                                                BillEd = Convert.ToDouble(GrdRG23C.Rows[i].Cells[7].Value);
                                                BillCess = Convert.ToDouble(GrdRG23C.Rows[i].Cells[8].Value);
                                                BillShCess = Convert.ToDouble(GrdRG23C.Rows[i].Cells[9].Value);

                                                BalEd = OpEdAmt + BillEd;
                                                BalCess = OpCessAmt + BillCess;
                                                BalShCess = OpShCessAmt + BillShCess;

                                            }

                                            GrdRG23C.Rows[i].Cells[15].Value = BalEd;
                                            GrdRG23C.Rows[i].Cells[16].Value = BalCess;
                                            GrdRG23C.Rows[i].Cells[17].Value = BalShCess;

                                            OpEdAmt = BalEd;
                                            OpCessAmt = BalCess;
                                            OpShCessAmt = BalShCess;
                                            //row += 1;

                                        }
                                    }
                                }
                            }
                            SubTotal();
                            //Skip:
                            //    return;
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            gridviewprocess();
            flexigridprocess();

        }

        public void flexigridprocess()
        {
            try
            {
                if (TxtFromDt.Text != "")
                {
                    if (TxttoDate.Text != "")
                    {
                        Double OpEdAmt, OpCessAmt, OpShCessAmt, BillEd, Invamt, BillCess, BillShCess, BalEd, BalCess, BalShCess;
                        BalEd = 0; BillEd = 0;
                        DataTable DS = new DataTable();

                        DS = BL.SelectRG23CII("Process", "", TxtFromDt.Text, TxttoDate.Text);

                        if (DS.Rows.Count > 0)
                        {
                            GrdRG23C1.Rows.Count = 6;
                            GrdRG23C1.Rows.Fixed = 6;
                            GrdRG23C1.Cols.Count = 26;
                            // allow merging (that's the whole point)

                            //set merging, dragging and freezing permissions
                            GrdRG23C1.AllowMerging = AllowMergingEnum.RestrictCols;
                            GrdRG23C1.AllowDragging = AllowDraggingEnum.Both;
                            GrdRG23C1.AllowFreezing = AllowFreezingEnum.Both;



                            for (int i = 0; i < GrdRG23C1.Cols.Count; i++)
                                GrdRG23C1[0, i] = "ISMART  " + SW.AccountYear().ToString();
                            for (int i = 0; i < GrdRG23C1.Cols.Count; i++)
                                GrdRG23C1[1, i] = Convert.ToDateTime(TxtFromDt.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxttoDate.Text).ToString("dd / MMM / yyyy");
                            for (int i = 0; i < GrdRG23C1.Cols.Count; i++)
                                GrdRG23C1[2, i] = "FORM R.G. - 23 C PART - II ENTRY BOOK OF DUTY CREDIT ON CAPITAL GOODS  " + SW.AccountYear().ToString();

                            GrdRG23C1[3, 0] = "SLNo";
                            // GrdRG23A[4, 0] = "SLNo";
                            GrdRG23C1[3, 1] = "RecdDate";
                            // GrdRG23A[4, 1] = "Date";
                            GrdRG23C1[3, 2] = "Opening Balance of Duty in credit";
                            GrdRG23C1[3, 3] = "Opening Balance of Duty in credit";
                            GrdRG23C1[3, 4] = "Opening Balance of Duty in credit";
                            GrdRG23C1[4, 2] = "Basic Excise duty & additional Duty of Customs equivalent to basic Excise Duty";
                            GrdRG23C1[4, 3] = "Edu.     Cess";
                            GrdRG23C1[4, 4] = " H.Edu.Cess";

                            GrdRG23C1[3, 5] = "Document Particulers Fresh Credit Allowed ";
                            GrdRG23C1[3, 6] = "Document Particulers Fresh Credit Allowed ";
                            GrdRG23C1[3, 7] = "Document Particulers Fresh Credit Allowed ";
                            GrdRG23C1[3, 8] = "Document Particulers Fresh Credit Allowed ";
                            GrdRG23C1[4, 5] = "Invoice  bill of Entry No.and date";
                            GrdRG23C1[4, 6] = "ECC Code of Supplier";
                            GrdRG23C1[4, 7] = "Range/Div.Customs House from where received";
                            GrdRG23C1[4, 8] = "Folio & Entry No.in       Part-1";

                            GrdRG23C1[3, 9] = "Amount of fresh credit allowed";
                            GrdRG23C1[3, 10] = "Amount of fresh credit allowed";
                            GrdRG23C1[3, 11] = "Amount of fresh credit allowed";

                            GrdRG23C1[4, 9] = "Basic            Excise duty ";
                            GrdRG23C1[4, 10] = "Edu. Cess ";
                            GrdRG23C1[4, 11] = " H.Edu.Cess ";

                            GrdRG23C1[3, 12] = "Total credit available";
                            GrdRG23C1[3, 13] = "Total credit available";
                            GrdRG23C1[3, 14] = "Total credit available";
                            GrdRG23C1[4, 12] = "Basic            Excise duty ";
                            GrdRG23C1[4, 13] = "Edu. Cess ";
                            GrdRG23C1[4, 14] = "H.Edu.Cess ";
                            
                            GrdRG23C1[3, 15] = "Debit ";
                            GrdRG23C1[3, 16] = "Debit ";
                            GrdRG23C1[3, 17] = "Debit ";
                            GrdRG23C1[3, 18] = "Debit ";
                            GrdRG23C1[3, 19] = "Debit ";
                            GrdRG23C1[3, 20] = "Debit ";

                            GrdRG23C1[4, 15] = "Invoice other approved document  No.and date";
                            GrdRG23C1[4, 16] = "CET Sub-heading";
                            GrdRG23C1[4, 17] = "ECC No.";
                            GrdRG23C1[4, 18] = "Basic Excise duty ";
                            GrdRG23C1[4, 19] = "Edu. Cess";
                            GrdRG23C1[4, 20] = " H.Edu.Cess";

                            GrdRG23C1[3, 21] = "Balance of Credit";
                            GrdRG23C1[3, 22] = "Balance of Credit";
                            GrdRG23C1[3, 23] = "Balance of Credit";
                            GrdRG23C1[4, 21] = "Basic Excise duty ";
                            GrdRG23C1[4, 22] = "Edu. Cess";
                            GrdRG23C1[4, 23] = "H.Edu.Cess";

                            GrdRG23C1[3, 24] = "Central Excise Officers initials";
                            GrdRG23C1[3, 25] = "Remarks";


                            GrdRG23C1[5, 0] = "[1]";//1
                            GrdRG23C1[5, 1] = "[2]";//2
                            GrdRG23C1[5, 2] = "[3(A)]";//3
                            GrdRG23C1[5, 3] = "[3(B)]";//4
                            GrdRG23C1[5, 4] = "[3(C)]";//5
                            GrdRG23C1[5, 5] = "[4(A)]";//6
                            GrdRG23C1[5, 6] = "[4(B)]";//7
                            GrdRG23C1[5, 7] = "[5]";//8
                            GrdRG23C1[5, 8] = "[6]";//9
                            GrdRG23C1[5, 9] = "[7]";//10
                            GrdRG23C1[5, 10] = "[8(A)]";//11
                            GrdRG23C1[5, 11] = "[8(B)]";//12
                            GrdRG23C1[5, 12] = "[8(C)]";//13
                            GrdRG23C1[5, 13] = "[9(A)]";//14
                            GrdRG23C1[5, 14] = "[9(B)]";//15
                            GrdRG23C1[5, 15] = "[9(C)]";//16
                            GrdRG23C1[5, 16] = "[10(A)]";//17
                            GrdRG23C1[5, 17] = "[10(B)]";//18
                            GrdRG23C1[5, 18] = "[10(C)]";//19
                            GrdRG23C1[5, 19] = "[11]";//20
                            GrdRG23C1[5, 20] = "[12(A)]";//21
                            GrdRG23C1[5, 21] = "[12(B)]";//22
                            GrdRG23C1[5, 22] = "[13(A)]";//23
                            GrdRG23C1[5, 23] = "[13(B)]";//24
                            GrdRG23C1[5, 24] = "[13(C)]";//25


                            GrdRG23C1.Rows[0].AllowMerging = true;
                            GrdRG23C1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23C1.Rows[1].AllowMerging = true;
                            GrdRG23C1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23C1.Rows[2].AllowMerging = true;
                            GrdRG23C1.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23C1.Rows[3].AllowMerging = true;
                            GrdRG23C1.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23C1.Rows[4].AllowMerging = true;
                            GrdRG23C1.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdRG23C1.Cols[0].AllowMerging = true;
                            GrdRG23C1.Cols[1].AllowMerging = true;
                            GrdRG23C1.Cols[2].AllowMerging = true;
                            GrdRG23C1.Cols[3].AllowMerging = true;
                            GrdRG23C1.Cols[4].AllowMerging = true;
                            GrdRG23C1.Cols[5].AllowMerging = true;
                            GrdRG23C1.Cols[6].AllowMerging = true;
                            GrdRG23C1.Cols[7].AllowMerging = true;
                            GrdRG23C1.Cols[10].AllowMerging = true;
                            GrdRG23C1.Rows[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                            GrdRG23C1.Styles[CellStyleEnum.Normal].WordWrap = true;
                            GrdRG23C1.AllowResizing = AllowResizingEnum.Rows;
                            GrdRG23C1.AutoSizeRows();

                            CellStyle s = GrdRG23C1.Styles.Add("CenterAlign");
                            s.TextAlign = TextAlignEnum.CenterCenter;
                            s = GrdRG23C1.Styles.Add("WordWrap");
                            s.WordWrap = true;

                            GrdRG23C1.ExtendLastCol = true;
                            //////GrdTrial.Cols[0].Width = GrdTrial.Cols.DefaultSize / 4;
                            GrdRG23C1.Tree.Style = TreeStyleFlags.Simple;
                            GrdRG23C1.Tree.Column = 0;


                            GrdRG23C1.Cols[0].Width = 50;
                            GrdRG23C1.Cols[1].Width = 100;
                            GrdRG23C1.Cols[2].Width = 200;
                            GrdRG23C1.Cols[3].Width = 100;
                            GrdRG23C1.Cols[4].Width = 150;
                            GrdRG23C1.Cols[5].Width = 200;
                            GrdRG23C1.Cols[6].Width = 150;
                            GrdRG23C1.Cols[7].Width = 150;
                            GrdRG23C1.Cols[8].Width = 100;
                            GrdRG23C1.Cols[9].Width = 100;
                            GrdRG23C1.Cols[10].Width = 100;
                            GrdRG23C1.Cols[11].Width = 200;
                            GrdRG23C1.Cols[15].Width = 300;
                            GrdRG23C1.Cols[16].Width = 300;
                            GrdRG23C1.Cols[17].Width = 300;
                            GrdRG23C1.Cols[18].Width = 300;
                            //GrdRG23A.Rows[3].Height = 30;
                        }
                        //else
                        //{
                        //    MessageBox.Show("No Records Found");
                        //    GrdRG23C1.Rows.Count = 6;
                        //}

                        for (int i = 0; i < DS.Rows.Count; i++)
                        {
                            GrdRG23C1.Rows.Add();

                     
                            GrdRG23C1[GrdRG23C1.Rows.Count - 1, 1] = Convert.ToDateTime(DS.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                            GrdRG23C1[GrdRG23C1.Rows.Count - 1, 5] = DS.Rows[i]["BillNo"].ToString() + " - " + Convert.ToDateTime(DS.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                                                      
                            GrdRG23C1[GrdRG23C1.Rows.Count - 1, 16] = DS.Rows[i]["InvoiceNo"].ToString() + "-" + Convert.ToDateTime(DS.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                           
                            GrdRG23C1[GrdRG23C1.Rows.Count - 1, 22] = DS.Rows[i]["ServiceTaxAmt"].ToString();
                          

                        }
                        RowHeaderNoComp(GrdRG23C1);
                      
                    }
                    else
                    {
                        MessageBox.Show("Enter TO Date", SW.strCompanyName);
                    }

                }
                else
                {
                    MessageBox.Show("Enter From Date", SW.strCompanyName);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        public void RowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 6; y++)
                {
                    GV[y + 6, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }

        private void TxtFromDt_TextChanged(object sender, EventArgs e)
        {
            try
            {
                TxttoDate.Clear();
                GrdRG23C.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxttoDate_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdRG23C.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated_1(object sender, EventArgs e)
        {
            try
            {
                if (TxttoDate.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDt.Text), Convert.ToDateTime(TxttoDate.Text), "From Date") == false)
                    {
                        TxttoDate.Text = "";
                        TxttoDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRG23CII_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Excise", "RG23CII");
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

        private void FrmRG23CII_Load(object sender, EventArgs e)
        {

        }

        private void FrmRG23CII_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void FrmRG23CII_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TbCtrlRG23CII_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlRG23CII.SelectedTab.Text == "Edit")
                {
                    
                    GrdRG23C.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    CodeGen();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                 
                        GrdRG23C.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();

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

        private void GrdSRG23CII_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSRG23CII);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSRG23CII_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSRG23CII);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSRG23CII_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSRG23CII.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdSRG23CII.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdSRG23CII.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Excise", "RG23CII");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdSRG23CII.CurrentRow.Cells[0].Value);
                        string[] no = sp.Split('/');
                        txtRGNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        txtRGNo.Text = Convert.ToString(GrdSRG23CII.CurrentRow.Cells[0].Value); 
                        TxtDate.Text = Convert.ToString(GrdSRG23CII.CurrentRow.Cells[1].Value);
                        TxtFromDt.Text = Convert.ToString(GrdSRG23CII.CurrentRow.Cells[2].Value);
                        TxttoDate.Text = Convert.ToString(GrdSRG23CII.CurrentRow.Cells[3].Value);
                        DisplayHeaderTable(Convert.ToString(GrdSRG23CII.CurrentRow.Cells[0].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdSRG23CII.CurrentRow.Cells[0].Value), "SelectDt");
                        flexigridprocess1(Convert.ToString(GrdSRG23CII.CurrentRow.Cells[0].Value), "SelectDt");
                        TbCtrlRG23CII.SelectedTab = Add;

                    }
                    else if (GrdSRG23CII.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Excise", "RG23CII");
                        StrAction = "Delete";
                        txtRGNo.Text = Convert.ToString(GrdSRG23CII.CurrentRow.Cells[0].Value);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        //if (SW.ChkReverseData("This Subcontractor PO No", "Tbl_SCDcHd", "SubContPoNo", Convert.ToString(GrdSSc.CurrentRow.Cells[0].Value), "", "", "Subcontractor DC"))
                        {
                            //if (SW.ChkReverseData("This Subcontractor PO No", "Tbl_SubConPoSchHd", "PoNo", Convert.ToString(GrdSSc.CurrentRow.Cells[0].Value), "", "", "Subcontractor PO Schedule"))
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectRG23CII("Delete", Convert.ToString(GrdSRG23CII.CurrentRow.Cells[0].Value),"","");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        //MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        TxtSRGNo.Clear();
                                        FillGrid();
                                        CodeGen();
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRGNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("RG23C");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23CII");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRGNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRGNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRGNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;

                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("RG23C");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23CII");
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

        private void TxtSRGNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("RG23C");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23CII");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRGNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSRGNo.Text != "")
                {
                    GrdSRG23CII.Rows.Clear();
                    DataTable Dt = new DataTable();
                    Dt = BL.SelectRG23CII("SelectHd","","","");
                    int row = Dt.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSRG23CII.Rows.Add();
                            GrdSRG23CII.Rows[i].Cells[0].Value = Dt.Rows[i]["RGNo"].ToString();
                            GrdSRG23CII.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdSRG23CII.Rows[i].Cells[2].Value = Convert.ToDateTime(Dt.Rows[i]["FromDate"]).ToString("dd/MM/yyyy");
                            GrdSRG23CII.Rows[i].Cells[3].Value = Convert.ToDateTime(Dt.Rows[i]["ToDate"]).ToString("dd/MM/yyyy");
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

        private void FrmRG23CII_Load_1(object sender, EventArgs e)
        {
            
            SW.SWFormColor(this);
            SW.SWDatePicker(this);
            SW.SWGridColor(GrdRG23C);
            SW.SWLabelColor(this);
            SW.SWRowHeaderNo(GrdRG23C);
            SW.SetFunctionalrights("Excise", "RG23CII");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            //BtnProcess.Enabled = false;
            CodeGen();
        }

        private void button1_Click(object sender, EventArgs e)
        {
           
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
               GrdRG23C1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }  

    }

}
    

