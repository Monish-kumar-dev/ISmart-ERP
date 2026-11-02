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
using System.Drawing.Drawing2D;
using System.Data.SqlClient;
using System.Windows.Forms.DataVisualization.Charting;

namespace SWOT_MFG
{
    public partial class FrmMaintanenceItemList : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        public FrmMaintanenceItemList()
        {
            InitializeComponent();
        }

      
       
                    

        private void BtnProcess_Click_1(object sender, EventArgs e)
        {
            LoadReport();
          
        }
        private void LoadReport()
        {
            DataTable dt = BL.SelectMaintanenceListRpt("Process",txtitemcode .Text ,txtcompanyrefno .Text ,txtserialno .Text ,txtsubgroup .Text );
            C1.Win.C1FlexGrid.CellStyle cc = this.GridnonreturnableRpt.Styles.Add("ColumnColor");
            cc.BackColor = Color.LightBlue;
            C1.Win.C1FlexGrid.CellStyle cc1 = this.GridnonreturnableRpt.Styles.Add("ColumnColor1");
            cc1.BackColor = Color.LightGreen;
            C1.Win.C1FlexGrid.CellStyle cc2 = this.GridnonreturnableRpt.Styles.Add("ColumnColor2");
            cc2.BackColor = Color.LightCoral;
            C1.Win.C1FlexGrid.CellStyle C5 = this.GridnonreturnableRpt.Styles.Add("Col");
            C5.ForeColor = Color.Red;

            C1.Win.C1FlexGrid.CellStyle C51 = this.GridnonreturnableRpt.Styles.Add("Col66");
            C51.TextAlign = TextAlignEnum.CenterCenter;
            GridnonreturnableRpt.AllowMerging = AllowMergingEnum.FixedOnly;


            //  C5.BackColor = Color.Black;
            C5.Font = new Font("Arial", 11, FontStyle.Bold);
            GridnonreturnableRpt.Rows.Count = 2;
            GridnonreturnableRpt.Rows.Fixed = 2;
            GridnonreturnableRpt.Cols.Count = 22;
            GridnonreturnableRpt.Rows[0].AllowMerging = true;
            int r = GridnonreturnableRpt.Cols.Count;
            if (dt.Rows.Count > 0)
            {

                for (int i = 1; i < r; i++)
                {

                    GridnonreturnableRpt[0, i] = "Master List of Maintainence Item List ";
                    
                }
                this.GridnonreturnableRpt.Rows[0].Style = this.GridnonreturnableRpt.Styles["Col66"];

                //SWRowHeaderNocomp(GrdSummary);
            }

            GridnonreturnableRpt[1, 0] = "SL No.";
            GridnonreturnableRpt[1, 1] = "Item code";
            GridnonreturnableRpt[1, 2] = "Item Name";
            GridnonreturnableRpt[1, 3] = "Sub Group";
            GridnonreturnableRpt[1, 4] = "Sub GroupName";
            GridnonreturnableRpt[1, 5] = "Make";
            GridnonreturnableRpt[1, 6] = "Capacity";
            GridnonreturnableRpt[1, 7] = "Model";
            GridnonreturnableRpt[1, 8] = "Manufactured Date";
            GridnonreturnableRpt[1, 9] = "Service Frequency";
            // GridnonreturnableR1t[0, 10] = "EntryDate";
            GridnonreturnableRpt[1, 10] = "Frequency Dues";
            GridnonreturnableRpt[1, 11] = "From Warrenty";
            GridnonreturnableRpt[1, 12] = "To Warrenty";
            GridnonreturnableRpt[1, 13] = "Insurance ProviderName";
            GridnonreturnableRpt[1, 14] = "From Insurance";
            GridnonreturnableRpt[1, 15] = "To  Insurance";
            GridnonreturnableRpt[1, 16] = "AMC ProviderName";
            GridnonreturnableRpt[1, 17] = "From Amc";
            GridnonreturnableRpt[1, 18] = "To Amc";
            GridnonreturnableRpt[1, 19] = "Department Name";
            GridnonreturnableRpt[1, 20] = "Specifications";
            GridnonreturnableRpt[1, 21] = "Remarks";
            // GridnonreturnableRpt[0, 14] = "DcType";
            GridnonreturnableRpt.Cols[1].Width = 150;
            GridnonreturnableRpt.Cols[2].Width = 150;
            GridnonreturnableRpt.Cols[3].Width = 75;
            GridnonreturnableRpt.Cols[4].Width = 100;
            GridnonreturnableRpt.Cols[5].Width = 150;
            GridnonreturnableRpt.Cols[6].Width = 225;
            GridnonreturnableRpt.Cols[7].Width = 80;
            GridnonreturnableRpt.Cols[8].Width = 125;
            GridnonreturnableRpt.Cols[9].Width = 125;
            GridnonreturnableRpt.Cols[10].Width = 100;
            GridnonreturnableRpt.Cols[11].Width = 150;
            GridnonreturnableRpt.Cols[12].Width = 125;
            GridnonreturnableRpt.Cols[13].Width = 130;
            GridnonreturnableRpt.Cols[14].Width = 100;
            GridnonreturnableRpt.Cols[15].Width = 100;
            GridnonreturnableRpt.Cols[16].Width = 125;
            GridnonreturnableRpt.Cols[17].Width = 100;
            GridnonreturnableRpt.Cols[18].Width = 100;
            GridnonreturnableRpt.Cols[19].Width = 100;
            GridnonreturnableRpt.Cols[20].Width = 100;
            GridnonreturnableRpt.Cols[21].Width = 100;


            GridnonreturnableRpt.Cols[1].Style = cc;
            GridnonreturnableRpt.Cols[2].Style = cc;
            GridnonreturnableRpt.Cols[3].Style = cc;
            GridnonreturnableRpt.Cols[4].Style = cc;
            GridnonreturnableRpt.Cols[5].Style = cc1;
            GridnonreturnableRpt.Cols[6].Style = cc1;
            GridnonreturnableRpt.Cols[7].Style = cc1;
            GridnonreturnableRpt.Cols[8].Style = cc1;
            GridnonreturnableRpt.Cols[9].Style = cc1;
            GridnonreturnableRpt.Cols[10].Style = cc1;
            GridnonreturnableRpt.Cols[11].Style = cc1;
            GridnonreturnableRpt.Cols[12].Style = cc1;
            GridnonreturnableRpt.Cols[13].Style = cc1;
            GridnonreturnableRpt.Cols[14].Style = cc1;
            GridnonreturnableRpt.Cols[15].Style = cc1;
            GridnonreturnableRpt.Cols[16].Style = cc1;
            GridnonreturnableRpt.Cols[17].Style = cc1;
            GridnonreturnableRpt.Cols[18].Style = cc1;
            GridnonreturnableRpt.Cols[19].Style = cc1;
            GridnonreturnableRpt.Cols[20].Style = cc1;
            GridnonreturnableRpt.Cols[21].Style = cc1;

            //String LocationCode,String ItemCode,String DCNo,String PartyCode, String Flag

            Double Qty = 0.00, Amount = 0.00, TransQty = 0.00, TransAmout = 0.00;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridnonreturnableRpt.Rows.Add();
                    GridnonreturnableRpt[i + 2, 0] = i + 1;
                    GridnonreturnableRpt[i + 2, 1] = dt.Rows[i]["Itemcode"].ToString();
                    GridnonreturnableRpt[i + 2, 2] = dt.Rows[i]["ItemName"].ToString();//Convert.ToDateTime(dt.Rows[i]["DcDate"]).ToString("dd/MM/yyyy");
                    GridnonreturnableRpt[i + 2, 3] = dt.Rows[i]["SubGroup"].ToString();
                    GridnonreturnableRpt[i + 2, 4] = dt.Rows[i]["SubGroupName"].ToString();  //Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GridnonreturnableRpt[i + 2, 5] = dt.Rows[i]["Make"].ToString();
                    GridnonreturnableRpt[i + 2, 6] = dt.Rows[i]["Capacity"].ToString();//SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    GridnonreturnableRpt[i + 2, 7] = dt.Rows[i]["Model"].ToString();  //SW.SWGet_Name("Uom", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    GridnonreturnableRpt[i + 2, 8] = Convert.ToDateTime(dt.Rows[i]["Manufactureddate"]).ToString("dd/MM/yyyy");
                    GridnonreturnableRpt[i + 2, 9] = dt.Rows[i]["ServiceFrequency"].ToString();
                    // GridnonreturnableRpt[i2 2, 10] = dt.Rows[i]["EntryDate"].ToString();
                    GridnonreturnableRpt[i + 2, 10] = dt.Rows[i]["frequencydues"].ToString();
                    GridnonreturnableRpt[i + 2, 11] = Convert.ToDateTime(dt.Rows[i]["fromWarrenty"]).ToString("dd/MM/yyyy");//SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["TransferItemcode"].ToString());
                    GridnonreturnableRpt[i + 2, 12] = Convert.ToDateTime(dt.Rows[i]["ToWarrenty"]).ToString("dd/MM/yyyy");
                    GridnonreturnableRpt[i + 2, 13] = dt.Rows[i]["InsuranceProviderName"].ToString();
                    GridnonreturnableRpt[i + 2, 14] = Convert.ToDateTime(dt.Rows[i]["fromInsurance"]).ToString("dd/MM/yyyy");
                    GridnonreturnableRpt[i + 2, 15] = Convert.ToDateTime(dt.Rows[i]["ToInsurance"]).ToString("dd/MM/yyyy");
                    GridnonreturnableRpt[i + 2, 16] = dt.Rows[i]["AMCProviderName"].ToString();
                    GridnonreturnableRpt[i + 2, 17] = Convert.ToDateTime(dt.Rows[i]["fromAmc"]).ToString("dd/MM/yyyy");
                    GridnonreturnableRpt[i + 2, 18] = Convert.ToDateTime(dt.Rows[i]["ToAmc"]).ToString("dd/MM/yyyy");
                    GridnonreturnableRpt[i + 2, 19] = dt.Rows[i]["DeptName"].ToString();
                    GridnonreturnableRpt[i + 2, 20] = dt.Rows[i]["Specifications"].ToString();
                    GridnonreturnableRpt[i + 2, 21] = dt.Rows[i]["Remarks"].ToString();

                    //GridnonreturnableRpt[i + 1, 14] = dt.Rows[i]["DcType"].ToString();


                }

                //SW.SWRowHeaderNocomp(GridnonreturnableRpt);
                GridnonreturnableRpt.AutoSizeCols();
                GridnonreturnableRpt.Rows.Add();


            }
            else
            {
                MessageBox .Show ("No Records Found");
            }
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            GridnonreturnableRpt.Clear();
            txtitemcode.Clear();
            txtItemName.Clear();
            txtserialno.Clear();
            txtcompanyrefno.Clear();
            txtsubgroup.Clear();
            txtSubGroupName.Clear();
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GridnonreturnableRpt.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GridnonreturnableRpt.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            // Margins m = pd.DefaultPageSettings.Margins;
            //m.Left = 25;
            //m.Right = 25;
            //m.Top = 25;
            //m.Bottom = 25;
            GridnonreturnableRpt.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {                    
                case "Item":
                    SW.SWComSearch("MaintenanceMasterItemList", "ITEMMASTER", "Item", txtsubgroup.Text, "", "", "", "", "", "", "", "");
                    break;
                case "SubGroup":
                    SW.SWComSearch("MaintenanceMasterItemList", "SUBGROUP", "SubGroup", txtitemcode.Text, txtcompanyrefno .Text , txtserialno .Text , "", "", "", "", "", "");
                    break;
                case "SerialNo":
                    SW.SWComSearch("MaintenanceMasterItemList", "SERIALNO", "SerialNo", txtitemcode.Text, txtsubgroup.Text, txtcompanyrefno .Text , "", "", "", "", "", "");
                    break;
                case "Companyrefno":
                    SW.SWComSearch("MaintenanceMasterItemList", "COMPANYREFNO", "Companyrefno", txtitemcode.Text, txtsubgroup.Text, txtserialno.Text, "", "", "", "", "", "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Item":
                    //TxtSCheckCode.Text = FrmViewNew.listvar;
                    txtitemcode.Text = FrmViewNew.listvar;
                    txtItemName.Text = FrmViewNew.ListSubVar;
                    break;
                case "SubGroup":
                    //TxtSCheckCode.Text = FrmViewNew.listvar;
                    txtsubgroup .Text = FrmViewNew.listvar;
                    txtSubGroupName .Text = FrmViewNew.ListSubVar;
                    //txtcompanyrefno.Text = FrmViewNew.ListSubVar1;
                    //txtserialno.Text = FrmViewNew.ListSubVar2;
                    break;
                case "SerialNo":
                    txtserialno.Text = FrmViewNew.listvar;
                    break;
                case "Companyrefno":
                    txtcompanyrefno.Text = FrmViewNew.listvar;
                    break;
            }
        }

        private void txtitemcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceListItem");
                    FrmV.ShowDialog(this);
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtitemcode_KeyDown(object sender, KeyEventArgs e)
        {
            if ( e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceListItem");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void txtitemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ( e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Item");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceListItem");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

     

      

        private void txtsubgroup_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceListItem");
                    FrmV.ShowDialog(this);
                

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtsubgroup_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                  
                        Callsearch("SubGroup");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceListItem");
                        FrmV.ShowDialog(this);
                    
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }

        }

        private void txtsubgroup_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                 Callsearch("SubGroup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceListItem");
                    FrmV.ShowDialog(this);
                

            }
        }

     

        private void txtsubgroup_TextChanged(object sender, EventArgs e)
        {
            GridnonreturnableRpt.Clear();
        }

     
        private void txtserialno_DoubleClick(object sender, EventArgs e)
        {
            if (txtitemcode.Text != "")
            {
                Callsearch("SerialNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceListItem");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Selection of Item Code is must");
            }
        }
        private void txtserialno_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    if (txtitemcode.Text != "")
                    {
                        Callsearch("SerialNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceListItem");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Selection of Item Code is must");
                    }

                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void txtserialno_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (txtitemcode.Text != "")
                {
                    Callsearch("SerialNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceListItem");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Selection of Item Code is must");
                }


            }

        }
        private void txtcompanyrefno_DoubleClick(object sender, EventArgs e)
        {
            if (txtitemcode.Text != "")
            {
                Callsearch("Companyrefno");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceListItem");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Selection of Item Code is must");
            }
        }
        private void txtcompanyrefno_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    if (txtitemcode.Text != "")
                    {
                        Callsearch("Companyrefno");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceListItem");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Selection of Item Code is must");
                    }

                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void txtcompanyrefno_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (txtitemcode.Text != "")
                {
                    Callsearch("Companyrefno");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainenceListItem");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Selection of Item Code is must");
                }


            }
        }

        private void FrmMaintanenceItemList_Load(object sender, EventArgs e)
        {

        }
    }
}
