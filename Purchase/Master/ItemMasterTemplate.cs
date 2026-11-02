using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.IO;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using Excel = Microsoft.Office.Interop.Excel;
using C1.Win.C1FlexGrid;
using System.Net;
using System.Net.Mail;

namespace SWOT_MFG
{
    public partial class ItemMasterTemplate : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtData2 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataRow DRow1;
        String StrAction, ErrorResult, TmpInc;
        String UplodeFile = "";
        string FileExtension = "";
        string Approve = "";
        String Data = "0";
        public ItemMasterTemplate(string EntryNo = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            if (!String.IsNullOrEmpty(EntryNo))
            {
                Approve = "1";
                string sp = (Convert.ToString(EntryNo));
                string[] sps;
                TabCtrlItemMasterTemplate.TabPages.Remove(Edit);
                txtloccode.Text = SW.SWGet_Name("LocationCode", "Tbl_ItemMasterTemplateHd", "EntryNo", EntryNo);
                txtlocname.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", txtloccode.Text);
                sps = sp.Split("/".ToCharArray());
                txtentryno.Text = sps[0].ToString().Substring(Convert.ToUInt16(txtloccode.Text.ToString().Length));
                txtaccyr.Text = sps[1];
                DisplayHd(EntryNo);
                DisplayDtinner(EntryNo);
                DisplayDt1(EntryNo);
                DisplayDtshow(EntryNo);
                btnsubmit.Text = "&Update";
                StrAction = "Update";
                 Data = "1";
                
                
            }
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

        private void ItemMasterTemplate_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdItemMasterTemplate);
           SW.SetFunctionalrights("Tool Maintenance", "Item Mater Drawing Upload PT");
            SW.SWRowHeaderNocomp(GrdSHun);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            DTPentrydate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

            if (Data != "1")
            {
                DtData1.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Matcode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("DrawingNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Filepath", typeof(string)));
                //DtData1.Columns.Add(new DataColumn("DrawingRevisionNo", typeof(string)));
                //DtData1.Columns.Add(new DataColumn("CreatedDate", typeof(DateTime)));
                //DtData1.Columns.Add(new DataColumn("DrawingOwner", typeof(string)));
                //DtData1.Columns.Add(new DataColumn("DrawingBy", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReleaseDate", typeof(DateTime)));
                DtData1.Columns.Add(new DataColumn("TypeOfDrawing", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SINo", typeof(int)));

                DtData1.Columns.Add(new DataColumn("RevNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MaxRevNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Release", typeof(string)));

            }
            if (Approve != "1")
            {
                GrdItemMasterTemplate.Cols[7].Visible = false;
            }
            else
            {
                GrdItemMasterTemplate.Cols[7].Visible = true;
            }
        }
        public void call()
        {
            StrAction = "Update";
            btnsubmit.Text = "&Update";
        }
        private void FillGrid()
        {
            try
            {
                GrdSHun.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectItemMasterTemplate("", "Fill");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSHun.Rows.Add();
                        GrdSHun[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
                        GrdSHun[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    }
                }
                SW.SWRowHeaderNocomp(GrdSHun);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("ItemMasterTemp", "Location", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "ItemCode":
                        SW.SWComSearch("ItemMasterTemp", "ItemNo", "ItemCode", "", "", "", "", "", "", "", "", "");
                        break;
                    case "EntryNo":
                        SW.SWComSearch("ItemMasterTemp", "EntryNo", "EntryNo", "", "", "", "", "", "", "", "", "");
                        break;
                         case "Release":
                        SW.SWComSearch("ItemMasterTemp", "Release", "Release", "", "", "", "", "", "", "", "", "");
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
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "Location":
                        txtloccode.Text = FrmViewNew.listvar;
                        txtlocname.Text = FrmViewNew.ListSubVar;
                        break;
                    case "ItemCode":
                        txtitemcode.Text = FrmViewNew.listvar;
                        txtitemname.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                        DisplayDtshow(FrmViewNew.listvar);
                        break;
                    case "EntryNo":
                        txtSEntryNo.Text = FrmViewNew.listvar;                      
                        break;

                    case "Release":
                    int RowCount1 = FlexDwgExcel.Rows.Count;
                    if ((FlexDwgExcel.Row + 1) == RowCount1)
                    {
                        
                        if (SW.SWFlexGridCheckReapted(FlexDwgExcel, FrmViewNew.listvar, 6))
                        {
                        RowCount1 = FlexDwgExcel.Rows.Count;
                        FlexDwgExcel[RowCount1 - 1, 6] = FrmViewNew.ListSubVar;
                      
                        }

                        else
                        {
                            MessageBox.Show("Employee Code Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlexDwgExcel);
                    }
                    else
                    {
                        int selectRow1 = FlexDwgExcel.Row;
                        if (SW.SWFlexGridCheckReapted(FlexDwgExcel, FrmViewNew.listvar, 6))
                        {
                            FlexDwgExcel[selectRow1, 6] = FrmViewNew.ListSubVar;
                           
                        }
                        else
                        {
                           MessageBox.Show("Employee Code Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlexDwgExcel);
                    }
                    break;

                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtshow(String EntryNo)
        {

            DataTable DT = new DataTable();
            if (Approve != "1")
            {
                GrdItemMasterTemplate.Rows.Count = 1;
            }
            DT = BL.SelectItemMasterTemplate(EntryNo, "FillShow");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdItemMasterTemplate.Rows.Add();
                    GrdItemMasterTemplate[i + 1, 1] = DT.Rows[i]["Project"].ToString();
                    GrdItemMasterTemplate[i + 1, 2] = DT.Rows[i]["PartId"].ToString();
                    GrdItemMasterTemplate[i + 1, 3] = DT.Rows[i]["SubPc"].ToString();
                    GrdItemMasterTemplate[i + 1, 4] = DT.Rows[i]["PartName"].ToString();
                    GrdItemMasterTemplate[i + 1, 5] = DT.Rows[i]["MatCode"].ToString();
                   
                }
                SW.SWRowHeaderNocomp(GrdItemMasterTemplate);
            }
        }
        protected void CodeGen()
        {
            int _intIncNo = SW.SWGetMaxCode("Tbl_ItemMasterTemplateHd", "IncNo", "", "Accyr", SWOT_MFG.MdlAuto.StrAccYear, "");
            txtentryno.Text = Convert.ToString(string.Format("{0:D4}", _intIncNo));
            DTPentrydate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            txtaccyr.Text = Convert.ToString(SW.STGenAccYear().ToString());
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

            String com = txtloccode.Text + txtentryno.Text + "/" + txtaccyr.Text;
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));  
            DtData.Columns.Add(new DataColumn("Project", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartId", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubPc", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("MatCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Approval", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
 

            for (int i = 0; i < GrdItemMasterTemplate.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Project"] = Convert.ToString(GrdItemMasterTemplate[i + 1, 1]);
                DRow["PartId"] = Convert.ToString(GrdItemMasterTemplate[i + 1, 2]);
                DRow["SubPc"] = Convert.ToString(GrdItemMasterTemplate[i + 1, 3]);
                DRow["PartName"] = Convert.ToString(GrdItemMasterTemplate[i + 1, 4]);
                DRow["MatCode"] = Convert.ToString(GrdItemMasterTemplate[i + 1, 5]);
                DRow["Approval"] = Convert.ToString(GrdItemMasterTemplate[i + 1, 7]);
                DRow["Remarks"] = Convert.ToString(GrdItemMasterTemplate[i + 1, 8]);
               // DRow["FlagType"] = Convert.ToString(GrdItemMasterTemplate[i + 1, 7]);  
               
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

              

            }

            DtAllocate1 = DtData1;
            DtInsert = BL.ItemMasterTemp(txtloccode.Text, com.ToString(), DTPentrydate.Text, txtitemcode.Text, SWOT_MFG.MdlAuto.StrAccYear, FlagType, 
                DtAllocate, DtAllocate1, txtentryno.Text,MdlAuto.StrUserName);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWFormButtonStatus(this, StrAction);

                StrAction = "Save";
                btnsubmit.Text = "&Submit";
                FillGrid();
                SW.SWCntrlsClear(this);
                txtloccode.Clear();
                txtlocname.Clear();
               SW.SetFunctionalrights("Tool Maintenance", "Item Mater Drawing Upload PT");
                StrAction = "Save";
                DtInsert.Rows.Clear();
                DtData1.Rows.Clear();
                GrdItemMasterTemplate.Rows.Count = 1;
                GrdItemMasterTemplate.Rows.Count = 2;
                FlexDwgExcel.Rows.Count = 1;
                FlexDwgExcel.Rows.Count = 2;
        
                CodeGen();
                if (Approve != "1")
                {
                    GrdItemMasterTemplate.Cols[7].Visible = false;
                }
                else
                {
                    GrdItemMasterTemplate.Cols[7].Visible = true;
                }
            }
           
        }
        public void ChangeRecord(String StrAction)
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
        
        private void btnsubmit_Click(object sender, EventArgs e)
        {
            if (btnsubmit.Text == "&Submit")
            {
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
                //btnsubmit.Enabled = false;

            }

            if (SW.ValidateForm(this))
            {
                if (SW.SWFlxGridValidate(GrdItemMasterTemplate))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }
                return;
            }
        }

        private void Btn1Cancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
           SW.SetFunctionalrights("Tool Maintenance", "Item Mater Drawing Upload PT");
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                btnsubmit.Text = "&Submit";
                GrdItemMasterTemplate.Rows.Count = 1;
                GrdItemMasterTemplate.Rows.Count = 2;
                StrAction = "Save";
                FillGrid();
                CodeGen();

            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid();
            txtSEntryNo.Focus();
            txtSEntryNo.Clear();
        }
        public void DisplayDt(String EntryNo)
        {

            DataTable DT = new DataTable();
            //if (Approve != "1")
            //{
            //    GrdItemMasterTemplate.Rows.Count = 1;
            //}
            GrdItemMasterTemplate.Rows.Count = 1;
            DT = BL.SelectItemMasterTemplate(EntryNo, "SelectDt");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdItemMasterTemplate.Rows.Add();
                    GrdItemMasterTemplate[i + 1, 1] = DT.Rows[i]["Project"].ToString();
                    GrdItemMasterTemplate[i + 1, 2] = DT.Rows[i]["PartId"].ToString();
                    GrdItemMasterTemplate[i + 1, 3] = DT.Rows[i]["SubPc"].ToString();
                    GrdItemMasterTemplate[i + 1, 4] = DT.Rows[i]["PartName"].ToString();
                    GrdItemMasterTemplate[i + 1, 5] = DT.Rows[i]["MatCode"].ToString();
                    GrdItemMasterTemplate[i + 1, 7] = DT.Rows[i]["Approval"].ToString();
                    GrdItemMasterTemplate[i + 1, 8] = DT.Rows[i]["Remarks"].ToString();                                     
                }
                SW.SWRowHeaderNocomp(GrdItemMasterTemplate);
            }
        }
        public void DisplayDt1(String EntryNo)
        {

            DataTable DT = new DataTable();
            //if (Approve != "1")
            //{
            //    GrdItemMasterTemplate.Rows.Count = 1;
            //}
            GrdItemMasterTemplate.Rows.Count = 1;
            DT = BL.SelectItemMasterTemplate(EntryNo, "SelectDt");
            int row1 = DT.Rows.Count;
            if (row1 > 0)
            {
                for (int i = 0; i < row1; i++)
                {
                    GrdItemMasterTemplate.Rows.Add();
                    GrdItemMasterTemplate[i + 1, 1] = DT.Rows[i]["Project"].ToString();
                    GrdItemMasterTemplate[i + 1, 2] = DT.Rows[i]["PartId"].ToString();
                    GrdItemMasterTemplate[i + 1, 3] = DT.Rows[i]["SubPc"].ToString();
                    GrdItemMasterTemplate[i + 1, 4] = DT.Rows[i]["PartName"].ToString();
                    GrdItemMasterTemplate[i + 1, 5] = DT.Rows[i]["MatCode"].ToString();
                    if (DtData1.Rows.Count > 0)
                    {

                        var Results = from row in DtData1.AsEnumerable()
                                      where ((row.Field<string>("Matcode") == Convert.ToString(DT.Rows[i]["MatCode"])))
                                      select row;
                         DataTable Found = new DataTable();
                    if (Results.Any())
                    {
                        Found = Results.CopyToDataTable();
                    }
                    if (Found.Rows.Count > 0)
                    {

                        GrdItemMasterTemplate[i + 1, 7] = "Pending";
                    }
                    }
                    GrdItemMasterTemplate[i + 1, 8] = DT.Rows[i]["Remarks"].ToString();
                }
                
                SW.SWRowHeaderNocomp(GrdItemMasterTemplate);
            }
        }
        public void DisplayHd(String EntryNo)
        {
            DataTable DT = BL.SelectItemMasterTemplate(EntryNo, "Select");
            if (DT.Rows.Count > 0)
            {
                string sp = EntryNo;
                string[] sps;
                sps = sp.Split("/".ToCharArray());               
                txtaccyr.Text = DT.Rows[0]["Accyr"].ToString();
                DTPentrydate.Text = Convert.ToDateTime(DT.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                txtloccode.Text = DT.Rows[0]["LocationCode"].ToString();
                txtlocname.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", txtloccode.Text);
                txtitemcode.Text = DT.Rows[0]["ItemCode"].ToString();
                txtitemname.Text = SW.SWGet_Name("ItemName", "Tbl_Itemhd", "ItemCode", DT.Rows[0]["ItemCode"].ToString());
            }

        }
        public void DisplayDtinner(String EntryNo)
        {

            //DataTable DT = new DataTable();
            //DT = BL.SelectItemMasterTemplate(EntryNo, "SelectDtInner");
            //int row = DT.Rows.Count;
            //if (row > 0)
            //{
            //    if (Approve != "1")
            //    {
                    
            //        FlexDwgExcel.Cols[6].Visible = true;
            //    }
            //    else
            //    {
                    
            //        FlexDwgExcel.Cols[6].Visible = false;
            //    }
            //    DtData1 = DT.Copy();

               
            //}
            try
            {
                DtData1.Rows.Clear();
                DtData1 = BL.SelectItemMasterTemplate(EntryNo, "SelectDtInner");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtloccode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemplate");
            FrmV.Show(this);
        }

        private void txtloccode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemplate");
                FrmV.Show(this);
            }
        }

        private void txtloccode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemplate");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void txtloccode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (btnsubmit.Text == "&Submit")
                {
                    //lblEdit.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtitemcode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ItemCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemplate");
            FrmV.Show(this);
        }

        private void txtitemcode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemplate");
                FrmV.Show(this);
            }
        }

        private void txtitemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemplate");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TabCtrlItemMasterTemplate.SelectedTab.Text == "Edit")
                {
                    if (GrdItemMasterTemplate.Rows.Count > 1)
                    {
                       SW.SetFunctionalrights("Tool Maintenance", "Item Mater Drawing Upload PT");

                        DtData1.Rows.Clear();
                        GrdItemMasterTemplate.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        GrdItemMasterTemplate.Rows.Count = 2;
                        FillGrid();

                    }
                    else
                    {
                        FillGrid();
                    }
                }

                else
                {

                    if (StrAction == "Cancel")
                    {
                       SW.SetFunctionalrights("Tool Maintenance", "Item Mater Drawing Upload PT");

                        DtData1.Rows.Clear();
                        GrdItemMasterTemplate.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        btnsubmit.Text = "&Submit";
                        GrdItemMasterTemplate.Rows.Count = 2;

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdItemMasterTemplate_Click(object sender, EventArgs e)
        {
            int SelectedRow = GrdItemMasterTemplate.Row;
            if (GrdItemMasterTemplate.ColSel == 6)
            {
                innpanel.Visible = true;
                innpanel.BringToFront();
                txtInnPartId.Text = Convert.ToString(GrdItemMasterTemplate[SelectedRow, 1]);
                txtInnPartName.Text = Convert.ToString(GrdItemMasterTemplate[SelectedRow, 5]);
                (FlexDwgExcel[FlexDwgExcel.Row, 1]) = Convert.ToString(GrdItemMasterTemplate[SelectedRow, 5]);

               // FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["PartCode"]);
                if (DtData1.Rows.Count >= 1)
               // if (DtData1.Rows.Count > 0)
                {
                    FillInnerGrid(DtData1, "DtData1");

                }
                if (FlexDwgExcel.Rows.Count == 1)
                {
                    FlexDwgExcel.Rows.Count = 1;
                    FlexDwgExcel.Rows.Count = 2;
                }
                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = txtInnPartName.Text;
                String DrawingNo = "";
                DrawingNo = SW.SWGet_Name("DN", "Tbl_ItemMasterTempDt", "MatCode", txtInnPartName.Text);
                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 2] = DrawingNo;

                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 7] = SW.SWDateNow();
               

              
            }
        }
        private void FillInnerGrid(DataTable DataTab, string st)
        {
            //try
            //{
            //    int SelectedRow = GrdItemMasterTemplate.Row;

            //    string str = null;
            //    str = DataTab.ToString();
            //    if (st == "DtData1")
            //    {
            //        FlexDwgExcel.Rows.Count = 1;
            //        int inti = 0;
            //        int intj = 0;
            //        intj = DataTab.Rows.Count;
            //        int intr = 0;
            //        intr = 0;
            //        for (inti = 0; inti <= intj - 1; inti++)
            //        {
            //            if (
            //                (DtData1.Rows[inti]["PartCode"].ToString() == Convert.ToString(GrdItemMasterTemplate[SelectedRow, 1])
            //                && DtData1.Rows[inti]["Matcode"].ToString() == Convert.ToString(GrdItemMasterTemplate[SelectedRow, 5]))
            //               )
            //            {
            //                FlexDwgExcel.Rows.Count += 1;
            //                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["PartCode"]);
            //                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 8] = Convert.ToString(DataTab.Rows[inti]["Filepath"]);
            //                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 2] = Convert.ToString(DataTab.Rows[inti]["DrawingNo"]);
            //                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = Convert.ToString(DataTab.Rows[inti]["TypeOfDrawing"]);

            //                if (Convert.ToString(DataTab.Rows[inti]["ReleaseDate"]) == "")
            //                {
            //                    FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 6] = "";
            //                }
            //                else
            //                {
            //                    FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 6] = Convert.ToDateTime(DataTab.Rows[inti]["ReleaseDate"]).ToString("dd/MM/yyyy");
            //                }
            //                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 7] = Convert.ToString(DataTab.Rows[inti]["Remarks"]);

            //                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 9] = Convert.ToDouble(DataTab.Rows[inti]["RevNo"]);
            //                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 10] = Convert.ToDouble(DataTab.Rows[inti]["MaxRevNo"]);
            //                intr += 1;
            //            }
            //        }

            //    }

            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}



            int selectedRow = FlexDwgExcel.Row;
            //if (!string.IsNullOrEmpty(Convert.ToString(GrdflxSCPO[selectedRow, 1])))
            //{
            String str = null;
            String comN="";
            str = DataTab.ToString();
            if (st == "DtData1")
            {
                FlexDwgExcel.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                      comN = txtloccode.Text + txtentryno.Text + '/' + txtaccyr.Text;
                    //if ((DtData1.Rows[inti]["Matcode"].ToString() == (txtInnPartName.Text )
                      if ((DtData1.Rows[inti]["Matcode"].ToString() == (txtInnPartName.Text)) && DtData1.Rows[inti]["EntryNo"].ToString() == comN)
                    {
                        FlexDwgExcel.Rows.Add();
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["PartCode"]);
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 9] = Convert.ToString(DataTab.Rows[inti]["Filepath"]);
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 2] = Convert.ToString(DataTab.Rows[inti]["DrawingNo"]);
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = Convert.ToString(DataTab.Rows[inti]["TypeOfDrawing"]);

                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 6] = Convert.ToString(DataTab.Rows[inti]["Release"]);

                        if (Convert.ToString(DataTab.Rows[inti]["ReleaseDate"]) == "")
                        {
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 7] = "";
                        }
                        else
                        {
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 7] = Convert.ToDateTime(DataTab.Rows[inti]["ReleaseDate"]).ToString("dd/MM/yyyy");
                        }
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 8] = Convert.ToString(DataTab.Rows[inti]["Remarks"]);

                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 10] = Convert.ToDouble(DataTab.Rows[inti]["RevNo"]);
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 11] = Convert.ToDouble(DataTab.Rows[inti]["MaxRevNo"]);
                        intr += 1;
                    }
                }
            }
            // }
        }
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    string fileName = Item;
                    fileName = fileName.Replace("/", "-");

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\ItemTemplate";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\ItemTemplate\\" + fileName + "." + sps.Last();
                    string File = Path.GetFileName(ExsitFile);

                    //if (File == fileName + "." + sps.Last())
                    //{
                    //    try
                    //    {
                    //        System.IO.File.Delete(ExsitFile);
                    //    }
                    //    catch (IOException iox)
                    //    {
                    //        Console.WriteLine(iox.Message);
                    //    }
                    //}
                    System.IO.File.Copy(sourceFile, destFile, true);
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                int SelectedRow = FlexDwgExcel.Row;
               
                //string DCNo = Convert.ToString(TxtLocationCode.Text + TxtQuotNo.Text.Trim());
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PartCode = txtInnPartId.Text;

                        string Matcode = txtInnPartName.Text;
                        if (
                            //DtData1.Rows[j - 1]["PartCode"].ToString() == PartCode &&
                            DtData1.Rows[j - 1]["Matcode"].ToString() == Matcode
                           )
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
        private void btnok_Click(object sender, EventArgs e)
        {

            String com = txtloccode.Text + txtentryno.Text + '/' + txtaccyr.Text;
            if (StrAction == "Update")
            {
               
                    com = txtloccode.Text + txtentryno.Text + '/' + txtaccyr.Text;
                
            }
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                String Path = Convert.ToString(FlexDwgExcel[i, 9]);
                String RevS = ""; Double ReVD = 0;
                RevS = Convert.ToString(FlexDwgExcel[i, 11]);
                if (!String.IsNullOrEmpty(RevS))
                {
                    ReVD = Convert.ToDouble(RevS);
                }
                else
                {
                    ReVD = 0;
                }

                if (ReVD > 0)
                {
                    string item = Convert.ToString(com.ToString()) + txtInnPartName.Text + "R -" + ReVD;
                    FileCopy(Path, item);
                    FlexDwgExcel[i, 9] = Convert.ToString(UplodeFile);
                    
                }
                else
                {
                    string item = Convert.ToString(com.ToString() + "-" + i) + txtInnPartName.Text;
                    FileCopy(Path, item);
                    FlexDwgExcel[i, 9] = Convert.ToString(UplodeFile);

                }
            }
            InnerDataDel(DtData1);
            int SelectedRow = FlexDwgExcel.Row;                   
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                DRow1 = DtData1.NewRow();             
                DRow1["PartCode"] = txtInnPartId.Text;
                DRow1["Matcode"] = txtInnPartName.Text;
                DRow1["PartCode"] = Convert.ToString(FlexDwgExcel[i, 1]);  
                DRow1["DrawingNo"] = Convert.ToString(FlexDwgExcel[i, 2]);            
                DRow1["TypeOfDrawing"] = Convert.ToString(FlexDwgExcel[i, 3]);

                DRow1["Release"] = Convert.ToString(FlexDwgExcel[i, 6]);
                DRow1["ReleaseDate"] = Convert.ToDateTime(FlexDwgExcel[i, 7]).ToString("dd/MM/yyyy");            
                DRow1["Remarks"] = Convert.ToString(FlexDwgExcel[i, 8]);
                //DRow1["DrawingBy"] = Convert.ToString(FlexDwgExcel[i, 5]);
                DRow1["Filepath"] = Convert.ToString(FlexDwgExcel[i, 9]);
                DRow1["RevNo"] = Convert.ToDouble(FlexDwgExcel[i, 10]);
                DRow1["MaxRevNo"] = Convert.ToDouble(FlexDwgExcel[i, 11]);
                DRow1["SINo"] = Convert.ToInt32(i);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }
          
                innpanel.Visible = false;
                innpanel.SendToBack();
                groupBox1.Visible = true;


        }

        private void FlexDwgExcel_Click(object sender, EventArgs e)
        {
            int selectedRow = FlexDwgExcel.Row;
            if (FlexDwgExcel.ColSel == 4)
            {
               
                    DialogResult result = openFileDialog1.ShowDialog();
                    if (result == DialogResult.OK)
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        FlexDwgExcel[selectedRow, 9] = file;
                        FileExtension = Path.GetExtension(Convert.ToString(FlexDwgExcel[selectedRow, 9]));
                    }
                
            }
            if (FlexDwgExcel.ColSel == 5)
            {
              
                    if (Convert.ToString(FlexDwgExcel[selectedRow, 9]) != "")
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 9]));
                    }
                
            }
            if (FlexDwgExcel.ColSel == 10)
            {
                int RevNo = 0;
                if(Convert.ToDouble(FlexDwgExcel[selectedRow, 11]) != 0)
                {
                FlexDwgExcel[selectedRow, 11] = Convert.ToDouble(FlexDwgExcel[selectedRow, 11]) + 1;
                }
                else
                {
                     FlexDwgExcel[selectedRow, 11] = RevNo+ 1;
                }
            }
        }

        private void FlexDwgExcel_KeyDown(object sender, KeyEventArgs e)
        {
             if(FlexDwgExcel.ColSel == 6)
             {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    Callsearch("Release");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemplate");
                    FrmV.Show(this);
                }
             }
            if (e.KeyCode == Keys.F2)
            {
                if (FlexDwgExcel.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexDwgExcel);
                    //SW.SWRowHeaderNocomp(FlexUpload);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexDwgExcel);
                //SW.SWRowHeaderNocomp(FlexUpload);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexDwgExcel, FlexDwgExcel.Cols.Count, 13);
            }

            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = txtInnPartName.Text;
            String DrawingNo = "";
            DrawingNo = SW.SWGet_Name("DN", "Tbl_ItemMasterTempDt", "MatCode", txtInnPartName.Text);
            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 2] = DrawingNo;
            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 7] = SW.SWDateNow();
        }

        private void btn2cancel_Click(object sender, EventArgs e)
        {
            innpanel.Visible = false;
            groupBox1.Visible = true;
        }

        private void GrdSHun_Click(object sender, EventArgs e)
        {
            int CurrentRow = GrdSHun.Row;

            if (GrdSHun.ColSel == 3)
            {

               SW.SetFunctionalrights("Tool Maintenance", "Item Mater Drawing Upload PT");

                StrAction = "Update";
                btnsubmit.Text = "&Update";
                string sp = (Convert.ToString(GrdSHun[CurrentRow, 1]));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                txtentryno.Text = Convert.ToString(GrdSHun[CurrentRow, 1]).Substring(sps[0].Length - 4, 4);
                DisplayHd(Convert.ToString(GrdSHun[CurrentRow, 1]));
                DisplayDt(Convert.ToString(GrdSHun[CurrentRow, 1]));
                DisplayDtinner(Convert.ToString(GrdSHun[CurrentRow, 1]));

                TabCtrlItemMasterTemplate.SelectedTab = Add;
                if (Approve != "1")
                {
                    GrdItemMasterTemplate.Cols[8].Visible = false;
                }
                else
                {
                    GrdItemMasterTemplate.Cols[8].Visible = true;
                }

            }
            else if (GrdSHun.ColSel == 4)
            {

                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {

                   SW.SetFunctionalrights("Tool Maintenance", "Item Mater Drawing Upload PT");

                    String StrDeleteErrorResult;
                    DataTable DeleteDtData = new DataTable();
                    DeleteDtData = BL.SelectItemMasterTemplate(Convert.ToString(GrdSHun[CurrentRow, 1]), "Delete");
                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);        
                    if (StrDeleteErrorResult == "547")
                    {
                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                    }
                    else if (StrDeleteErrorResult == "No Error")
                    {
                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        FillGrid();
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");

                    }
                    else
                    {
                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                    }
                }
            }
        }

        private void txtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EntryNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemplate");
            FrmV.Show(this);
        }
        

        private void txtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemplate");
                FrmV.Show(this);
            }
        }

        private void txtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemplate");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

       
        private void txtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdSHun.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectItemMasterTemplate(txtSEntryNo.Text, "TextChanged");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSHun.Rows.Add();
                        GrdSHun[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
                        GrdSHun[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    }
                }
                SW.SWRowHeaderNocomp(GrdSHun);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdItemMasterTemplate_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdItemMasterTemplate.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdItemMasterTemplate);
                    //SW.SWRowHeaderNocomp(FlexUpload);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdItemMasterTemplate);
                //SW.SWRowHeaderNocomp(FlexUpload);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdItemMasterTemplate, GrdItemMasterTemplate.Cols.Count, 13);
            }
        }

        private void txtloccode_TextChanged(object sender, EventArgs e)
        {

        }

        private void FlexDwgExcel_CellChecked(object sender, RowColEventArgs e)
        {

        }

        private void FlexDwgExcel_DoubleClick(object sender, EventArgs e)
        {
                if (FlexDwgExcel.ColSel == 6)
                {
                    Callsearch("Release");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemMasterTemplate");
                    FrmV.ShowDialog(this);
                }
         }

        }

                       
             

    
}
