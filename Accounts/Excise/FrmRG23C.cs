using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Xml;
using System.IO;
using System.Collections;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmRG23C : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();

        public FrmRG23C()
        {
            InitializeComponent();
        }

        public void RowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 5; y++)
                {
                    GV[y + 5, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }

        private void FrmTrialBalance_Load(object sender, EventArgs e)
        {
           RowHeaderNoComp(GrdRG23A);
           //GrdTrial.Rows.Count = 2;
           TxtAccountYear.Text = SW.AccountYear();
           TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
           TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
           {
               TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
              
           }
          
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct  LocationCode,LocationName  from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Voucher":
                            if (TxtLocCode.Text != "")
                            {
                                SW.SWComSearch(" Select DISTINCT VoucherNo,VoucherDate from Tbl_PurchaseBillCapHd where LocationCode='" + TxtLocCode.Text +"'", "Voucher", "VoucherNo", "VoucherDate", this, "", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "Voucher":
                        TxtVouNo.Text = FrmView.listvar;
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTrialBalance_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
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

        private void FrmTrialBalance_KeyPress(object sender, KeyPressEventArgs e)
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

       

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdRG23A.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
       }

        private void BtnProcess_Click(object sender, EventArgs e)
        
        {
            if (TxtLocCode.Text != "" && TxtVouNo.Text == "")
            {
                dt = BL.SelectRG23C(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, "", TxtLocCode.Text, "Location");
                if (dt.Rows.Count > 0)
                {
                    //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                    GrdRG23A.Rows.Count = 5;
                    GrdRG23A.Rows.Fixed = 5;
                    GrdRG23A.Cols.Count = 12;
                    // allow merging (that's the whole point)

                    //set merging, dragging and freezing permissions
                    GrdRG23A.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdRG23A.AllowDragging = AllowDraggingEnum.Both;
                    GrdRG23A.AllowFreezing = AllowFreezingEnum.Both;
                   
                    for (int i = 0; i < GrdRG23A.Cols.Count; i++)
                        GrdRG23A[0, i] = "ISMART  " + SW.AccountYear().ToString();
                    for (int i = 0; i < GrdRG23A.Cols.Count; i++)
                        GrdRG23A[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy");
                    for (int i = 0; i < GrdRG23A.Cols.Count; i++)
                       

                    GrdRG23A[2, 0] = "SLNo";
                    GrdRG23A[3, 0] = "SLNo";
                    GrdRG23A[2, 1] = "Date";
                    GrdRG23A[3, 1] = "Date";
                    GrdRG23A[2, 2] = "Description Of Inputs Received";
                    GrdRG23A[3, 2] = "Description Of Inputs Received";
                    GrdRG23A[2, 3] = "Received Quantity";
                    GrdRG23A[3, 3] = "Received Quantity";
                    GrdRG23A[2, 4] = "Particulars Of GPI / ARI Bill Of Enrty / No. And Other Approved Document";
                    GrdRG23A[3, 4] = "Particulars Of GPI / ARI Bill Of Enrty / No. And Other Approved Document";
                    GrdRG23A[2, 5] = "Name And Address Of The Manufacturer / Importer / Stock -yard  From Whom The Inputs Received";
                    GrdRG23A[3, 5] = "Name And Address Of The Manufacturer / Importer / Stock -yard  From Whom The Inputs Received";
                    GrdRG23A[2, 6] = "Assessee Code";
                    GrdRG23A[3, 6] = "Assessee Code";
                    GrdRG23A[2, 7] = "Range And Division/Custom House From Whose Jurisdiction The Inputs Reveived";
                    GrdRG23A[3, 7] = "Range And Division/Custom House From Whose Jurisdiction The Inputs Reveived";
                    GrdRG23A[2, 8] = "Issued For Use In or In  Relation To The Manfacture Of  Final Product";
                    GrdRG23A[2, 9] = "Issued For Use In or In  Relation To The Manfacture Of  Final Product";
                    GrdRG23A[2, 10] = "Balance Quantity In Stock Kgs";
                    //GrdRG23A[3, 10] = "Balance Quantity In Stock Kgs";
                    GrdRG23A[2, 11] = "Remarks";
                    //GrdRG23A[3, 11] = "Remarks";

                    GrdRG23A[3, 8] = "Chit No. & Date";
                    GrdRG23A[3, 9] = "Quantity";

                    GrdRG23A[4, 0] = "[1]";
                    GrdRG23A[4, 1] = "[2]";
                    GrdRG23A[4, 2] = "[3]";
                    GrdRG23A[4, 3] = "[4]";
                    GrdRG23A[4, 4] = "[5]";
                    GrdRG23A[4, 5] = "[6]";
                    GrdRG23A[4, 6] = "[7]";
                    GrdRG23A[4, 7] = "[8]";
                    GrdRG23A[4, 8] = "[9]";
                    GrdRG23A[4, 9] = "[10]";
                    GrdRG23A[4, 10] = "[11]";

                    GrdRG23A.Rows[0].AllowMerging = true;
                    GrdRG23A.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdRG23A.Rows[1].AllowMerging = true;
                    GrdRG23A.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdRG23A.Rows[2].AllowMerging = true;
                    GrdRG23A.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdRG23A.Rows[3].AllowMerging = true;
                    GrdRG23A.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdRG23A.Rows[4].AllowMerging = true;
                    GrdRG23A.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdRG23A.Cols[0].AllowMerging = true;
                    GrdRG23A.Cols[1].AllowMerging = true;
                    GrdRG23A.Cols[2].AllowMerging = true;
                    GrdRG23A.Cols[3].AllowMerging = true;
                    GrdRG23A.Cols[4].AllowMerging = true;
                    GrdRG23A.Cols[5].AllowMerging = true;
                    GrdRG23A.Cols[6].AllowMerging = true;
                    GrdRG23A.Cols[7].AllowMerging = true;
                    GrdRG23A.Cols[8].AllowMerging = true;
                    GrdRG23A.Cols[9].AllowMerging = true;
                    GrdRG23A.Cols[10].AllowMerging = true;
                  
                    GrdRG23A.ExtendLastCol = true;
                    //////GrdTrial.Cols[0].Width = GrdTrial.Cols.DefaultSize / 4;
                    GrdRG23A.Tree.Style = TreeStyleFlags.Simple;
                    GrdRG23A.Tree.Column = 0;


                    GrdRG23A.Cols[0].Width = 50;
                    GrdRG23A.Cols[1].Width = 100;
                    GrdRG23A.Cols[2].Width = 200;
                    GrdRG23A.Cols[3].Width = 100;
                    GrdRG23A.Cols[4].Width = 150;
                    GrdRG23A.Cols[5].Width = 200;
                    GrdRG23A.Cols[6].Width = 150;
                    GrdRG23A.Cols[7].Width = 150;
                    GrdRG23A.Cols[8].Width = 100;
                    GrdRG23A.Cols[9].Width = 100;
                    GrdRG23A.Cols[10].Width = 100;
                    GrdRG23A.Cols[11].Width = 200;

                    //GrdRG23A.Rows[3].Height = 30;
                }
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdRG23A.Rows.Add();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 1] = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 2] = dt.Rows[i]["ItemName"].ToString();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 3] = dt.Rows[i]["ReceivedQty"].ToString();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 4] = dt.Rows[i]["BillNo"].ToString();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 5] = dt.Rows[i]["PartyName"].ToString();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 6] = dt.Rows[i]["EccNo"].ToString();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 7] = dt.Rows[i]["Range"].ToString() + "" + dt.Rows[i]["Devition"].ToString();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 8] = dt.Rows[i]["BillNo"].ToString() + "" + dt.Rows[i]["BillDate"].ToString();//dt.Rows[i]["OpenAmount"].ToString();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 9] = dt.Rows[i]["ReceivedQty"].ToString();
              

                }
                RowHeaderNoComp(GrdRG23A);
            }
            if (TxtLocCode.Text != "" && TxtVouNo.Text != "")
            {
                dt = BL.SelectRG23C(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, TxtVouNo.Text, TxtLocCode.Text, "Location");
                if (dt.Rows.Count > 0)
                {
                    //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                    GrdRG23A.Rows.Count = 5;
                    GrdRG23A.Rows.Fixed = 5;
                    GrdRG23A.Cols.Count = 12;
                    // allow merging (that's the whole point)

                    //set merging, dragging and freezing permissions
                    GrdRG23A.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdRG23A.AllowDragging = AllowDraggingEnum.Both;
                    GrdRG23A.AllowFreezing = AllowFreezingEnum.Both;
                    

                    for (int i = 0; i < GrdRG23A.Cols.Count; i++)
                        GrdRG23A[0, i] = "ISMART  " + SW.AccountYear().ToString();
                    for (int i = 0; i < GrdRG23A.Cols.Count; i++)
                        GrdRG23A[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy");
                    for (int i = 0; i < GrdRG23A.Cols.Count; i++)
                        //GrdRG23A[2, i] = "STOCK ACCOUNT OF INPUTS FOR USE IN OR IN RELATION TO THE MANFACTURE OF FINAL PRODUCTS  " + SW.AccountYear().ToString();
                        GrdRG23A[2, 0] = "SLNo";
                    GrdRG23A[3, 0] = "SLNo";
                    GrdRG23A[2, 1] = "Date";
                    GrdRG23A[3, 1] = "Date";
                    GrdRG23A[2, 2] = "Description Of Inputs Received";
                    GrdRG23A[3, 2] = "Description Of Inputs Received";
                    GrdRG23A[2, 3] = "Received Quantity";
                    GrdRG23A[3, 3] = "Received Quantity";
                    GrdRG23A[2, 4] = "Particulars Of GPI / ARI Bill Of Enrty / No. And Other Approved Document";
                    GrdRG23A[3, 4] = "Particulars Of GPI / ARI Bill Of Enrty / No. And Other Approved Document";
                    GrdRG23A[2, 5] = "Name And Address Of The Manufacturer / Importer / Stock -yard  From Whom The Inputs Received";
                    GrdRG23A[3, 5] = "Name And Address Of The Manufacturer / Importer / Stock -yard  From Whom The Inputs Received";
                    GrdRG23A[2, 6] = "Assessee Code";
                    GrdRG23A[3, 6] = "Assessee Code";
                    GrdRG23A[2, 7] = "Range And Division/Custom House From Whose Jurisdiction The Inputs Reveived";
                    GrdRG23A[3, 7] = "Range And Division/Custom House From Whose Jurisdiction The Inputs Reveived";
                    GrdRG23A[2, 8] = "Issued For Use In or In  Relation To The Manfacture Of  Final Product";
                    GrdRG23A[2, 9] = "Issued For Use In or In  Relation To The Manfacture Of  Final Product";
                    GrdRG23A[2, 10] = "Balance Quantity In Stock Kgs";
                    //GrdRG23A[3, 10] = "Balance Quantity In Stock Kgs";
                    GrdRG23A[2, 11] = "Remarks";
                    //GrdRG23A[3, 11] = "Remarks";

                    GrdRG23A[3, 8] = "Chit No. & Date";
                    GrdRG23A[3, 9] = "Quantity";

                    GrdRG23A[4, 0] = "[1]";
                    GrdRG23A[4, 1] = "[2]";
                    GrdRG23A[4, 2] = "[3]";
                    GrdRG23A[4, 3] = "[4]";
                    GrdRG23A[4, 4] = "[5]";
                    GrdRG23A[4, 5] = "[6]";
                    GrdRG23A[4, 6] = "[7]";
                    GrdRG23A[4, 7] = "[8]";
                    GrdRG23A[4, 8] = "[9]";
                    GrdRG23A[4, 9] = "[10]";
                    GrdRG23A[4, 10] = "[11]";

                    GrdRG23A.Rows[0].AllowMerging = true;
                    GrdRG23A.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdRG23A.Rows[1].AllowMerging = true;
                    GrdRG23A.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdRG23A.Rows[2].AllowMerging = true;
                    GrdRG23A.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdRG23A.Rows[3].AllowMerging = true;
                    GrdRG23A.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdRG23A.Rows[4].AllowMerging = true;
                    GrdRG23A.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdRG23A.Cols[0].AllowMerging = true;
                    GrdRG23A.Cols[1].AllowMerging = true;
                    GrdRG23A.Cols[2].AllowMerging = true;
                    GrdRG23A.Cols[3].AllowMerging = true;
                    GrdRG23A.Cols[4].AllowMerging = true;
                    GrdRG23A.Cols[5].AllowMerging = true;
                    GrdRG23A.Cols[6].AllowMerging = true;
                    GrdRG23A.Cols[7].AllowMerging = true;
                    GrdRG23A.Cols[8].AllowMerging = true;
                    GrdRG23A.Cols[9].AllowMerging = true;
                    GrdRG23A.Cols[10].AllowMerging = true;
                    GrdRG23A.Cols[11].AllowMerging = true;
                   
                    GrdRG23A.ExtendLastCol = true;
                    //////GrdTrial.Cols[0].Width = GrdTrial.Cols.DefaultSize / 4;
                    GrdRG23A.Tree.Style = TreeStyleFlags.Simple;
                    GrdRG23A.Tree.Column = 0;


                    GrdRG23A.Cols[0].Width = 50;
                    GrdRG23A.Cols[1].Width = 100;
                    GrdRG23A.Cols[2].Width = 200;
                    GrdRG23A.Cols[3].Width = 100;
                    GrdRG23A.Cols[4].Width = 150;
                    GrdRG23A.Cols[5].Width = 200;
                    GrdRG23A.Cols[6].Width = 150;
                    GrdRG23A.Cols[7].Width = 150;
                    GrdRG23A.Cols[8].Width = 100;
                    GrdRG23A.Cols[9].Width = 100;
                    GrdRG23A.Cols[10].Width = 100;
                    GrdRG23A.Cols[11].Width = 200;

                    //GrdRG23A.Rows[3].Height = 30;
                }
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdRG23A.Rows.Add();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 1] = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 2] = dt.Rows[i]["ItemName"].ToString();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 3] = dt.Rows[i]["ReceivedQty"].ToString();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 4] = dt.Rows[i]["BillNo"].ToString();
                    //GrdRG23A[GrdRG23A.Rows.Count - 1, 5] = dt.Rows[i]["SupplierName"].ToString();
                    //GrdRG23A[GrdRG23A.Rows.Count - 1, 6] = dt.Rows[i]["AccCode"].ToString();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 7] = dt.Rows[i]["Range"].ToString() + "" + dt.Rows[i]["Devition"].ToString();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 8] = dt.Rows[i]["BillNo"].ToString() + "" + dt.Rows[i]["BillDate"].ToString();
                    //GrdRG23A[GrdRG23A.Rows.Count - 1, 8] = dt.Rows[i]["OpenAmount"].ToString();
                    GrdRG23A[GrdRG23A.Rows.Count - 1, 9] = dt.Rows[i]["ReceivedQty"].ToString();
                   
                }
                RowHeaderNoComp(GrdRG23A);
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            //SW.SWCntrlsClear(this);
            //dt.Rows.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtVouNo.Clear();
            GrdRG23A.Rows.Count = 6;
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdRG23A.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdRG23A.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }


        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23C");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23C");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23C");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Supplier");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23C");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp6.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23C");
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

        private void TxtSubName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23C");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVouNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Voucher");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23C");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVouNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp6.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVouNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp6.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVouNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Voucher");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23C");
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

        private void TxtVouNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Voucher");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RG23C");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_Validated(object sender, EventArgs e)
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker2_Validated(object sender, EventArgs e)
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
