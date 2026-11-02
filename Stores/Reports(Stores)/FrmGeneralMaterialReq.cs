using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class FrmGeneralMaterialReq : Form

    {
        SWOTCommon SW = new SWOTCommon();
        String StrAction, ErrorResult, TmpInc;
        int IntIncNo;
        Blayer BL = new Blayer();
        DataTable Dt = new DataTable();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();
        public FrmGeneralMaterialReq()
        {
            InitializeComponent();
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
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "LocationCode":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationname.Text = FrmView.ListSubVar;
                        break;
                    case "RequestNo":
                        TxtRequestNo.Text = FrmView.listvar;
                        break;
                    case "ItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;
                   

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void LoadReport3()
        {

            if (TxtLocationCode.Text != "")
            {
                GrdStockInward.Rows.Count = 1;
                GrdStockInward.Cols.Count = 11;
                GrdStockInward[0, 1] = "Location Code";
                GrdStockInward[0, 2] = "Issue No";
                GrdStockInward[0, 3] = "Issue Date";
                GrdStockInward[0, 4] = "Department Code";
                GrdStockInward[0, 5] = "Department Name";
                GrdStockInward[0, 6] = "Item Code";
                GrdStockInward[0, 7] = "Item Name";
                GrdStockInward[0, 8] = "Customer Part No";
                GrdStockInward[0, 9] = "Qty";
                GrdStockInward[0, 10] = "Uom";

                DtDatas = BL.SelectMatReq(TxtLocationCode.Text, TxtRequestNo.Text, TxtItemCode.Text, MdlAuto.StrAccYear, "BtnProcess1", TxtFrom.Text, TxtToDate.Text);
                if (DtDatas.Rows.Count > 0)
                {
                    for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdStockInward.Rows.Add();
                            GrdStockInward[i + 1, 1] = DtDatas.Rows[i]["LocationCode"].ToString();
                            GrdStockInward[i + 1, 2] = DtDatas.Rows[i]["RequestNo"].ToString();
                            if (DtDatas.Rows[i]["RequestDate"].ToString() != "" && DtDatas.Rows[i]["RequestDate"].ToString() != null)
                            {
                                GrdStockInward[i + 1, 3] = Convert.ToDateTime(DtDatas.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                GrdStockInward[i + 1, 3] = "";
                            }

                            GrdStockInward[i + 1, 4] = DtDatas.Rows[i]["DepartmentCode"].ToString();
                            GrdStockInward[i + 1, 5] = DtDatas.Rows[i]["DepartmentName"].ToString();
                            GrdStockInward[i + 1, 6] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdStockInward[i + 1, 7] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdStockInward[i + 1, 8] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdStockInward[i + 1, 9] = DtDatas.Rows[i]["Quantity"].ToString();
                            GrdStockInward[i + 1, 10] = DtDatas.Rows[i]["UOM"].ToString();


                        }
                        GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 9, "Total Qty");                       
                        SW.SWRowHeaderNocomp(GrdStockInward);
                        GrdStockInward.AutoSizeCols();

                    }

                }
            

            else
            {
                MessageBox.Show("Please Select LoactionCode ");
                return;
            }
        }
        //public void LoadReport1()
        //{
          
        //        if (TxtLocationCode.Text != "")
        //        {
        //            GrdStockInward.Rows.Count = 1;
        //            GrdStockInward.Cols.Count = 11;
        //            GrdStockInward[0, 1] = "Location Code";
        //            GrdStockInward[0, 2] = "Request No";
        //            GrdStockInward[0, 3] = "Request Date";
        //            GrdStockInward[0, 4] = "Department Code";
        //            GrdStockInward[0, 5] = "Department Name";
        //            GrdStockInward[0, 6] = "Item Code";
        //            GrdStockInward[0, 7] = "Item Name";
        //            GrdStockInward[0, 8] = "Customer Part No";
        //            GrdStockInward[0, 9] = "Qty";
        //            GrdStockInward[0, 10] = "Uom";
        //            //GrdStockInward[0, 11] = "Inspection Qty";


        //            DtDatas = BL.SelectMatReqVsIssues(TxtLocationCode.Text, TxtRequestNo.Text,TxtItemCode.Text, MdlAuto.StrAccYear, "BtnProcess","","");
        //            if (DtDatas.Rows.Count > 0)
        //            {
        //                for (int i = 0; i < DtDatas.Rows.Count; i++)
        //                {
        //                    GrdStockInward.Rows.Add();
        //                    GrdStockInward[i + 1, 1] = DtDatas.Rows[i]["LocationCode"].ToString();
        //                    GrdStockInward[i + 1, 2] = DtDatas.Rows[i]["RequestNo"].ToString();
        //                    if (DtDatas.Rows[i]["RequestDate"].ToString() != "" && DtDatas.Rows[i]["RequestDate"].ToString() != null)
        //                    {
        //                        GrdStockInward[i + 1, 3] = Convert.ToDateTime(DtDatas.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
        //                    }
        //                    else
        //                    {
        //                        GrdStockInward[i + 1, 3] = "";
        //                    }
        //                    //GrdStockInward[i + 1, 4] = DtDatas.Rows[i]["GRNNo"].ToString();
        //                    //if (DtDatas.Rows[i]["GRNDt"].ToString() != "" && DtDatas.Rows[i]["GRNDt"].ToString() != null)
        //                    //{
        //                    //    GrdStockInward[i + 1, 5] = Convert.ToDateTime(DtDatas.Rows[i]["GRNDt"].ToString()).ToString("dd/MM/yyyy");
        //                    //}
        //                    //else
        //                    //{
        //                    //    GrdStockInward[i + 1, 5] = "";
        //                    //}


        //                    GrdStockInward[i + 1, 4] = DtDatas.Rows[i]["DepartmentCode"].ToString();
        //                    GrdStockInward[i + 1, 5] = DtDatas.Rows[i]["DepartmentName"].ToString();
        //                    GrdStockInward[i + 1, 6] = DtDatas.Rows[i]["ItemCode"].ToString();
        //                    GrdStockInward[i + 1, 7] = DtDatas.Rows[i]["ItemName"].ToString();
        //                    GrdStockInward[i + 1, 8] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
        //                    GrdStockInward[i + 1, 9] = DtDatas.Rows[i]["Qty"].ToString();
        //                    GrdStockInward[i + 1, 10] = DtDatas.Rows[i]["Uom"].ToString();


        //                }
        //                GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 9, "Total Qty");                       
        //                SW.SWRowHeaderNocomp(GrdStockInward);
        //                GrdStockInward.AutoSizeCols();

        //            }
        //        }
     
        //    else
        //    {
        //        MessageBox.Show("Please Select LocationCode ");
        //        return;
        //    }
        //}
        public void LoadReport2()
        {

            if (TxtLocationCode.Text != "")
            {
                GrdStockInward.Rows.Count = 1;
                GrdStockInward.Cols.Count = 4;
               
                GrdStockInward[0, 1] = "Item Code";
                GrdStockInward[0, 2] = "Item Name";
                GrdStockInward[0, 3] = "Request Qty";



                DtDatas = BL.SelectMatReq(TxtLocationCode.Text, "", TxtItemCode.Text, MdlAuto.StrAccYear, "BtnProcess", TxtFrom.Text, TxtToDate.Text);
                if (DtDatas.Rows.Count > 0)
                {
                    for (int i = 0; i < DtDatas.Rows.Count; i++)
                    {
                        GrdStockInward.Rows.Add();
                        GrdStockInward[i + 1, 1] = DtDatas.Rows[i]["ItemCode"].ToString();
                        GrdStockInward[i + 1, 2] = DtDatas.Rows[i]["ItemName"].ToString();
                        GrdStockInward[i + 1, 3] = DtDatas.Rows[i]["Quantity"].ToString();
                        

                    }
                    GrdStockInward.Subtotal(AggregateEnum.Sum, 0, -1, 3, "Total Qty");
                    SW.SWRowHeaderNocomp(GrdStockInward);
                    GrdStockInward.AutoSizeCols();

                }
            }
            else
            {
                MessageBox.Show("Please Select LocationCode ");
                return;
            }
        }
        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "LocationCode":
                        {
                            if (CmbType.Text == "Summary ")
                            {
                                string str = "select distinct a.LocationCode,e.LocationName from Tbl_GenMatReqHd a,Tbl_GenMatReqDt b, Tbl_DepartmentMaster c,Tbl_ItemHd d,Tbl_Location e where  a.RequestNo=b.RequestNo and a.DepartmentCode=c.DepartmentCode and b.Itemcode=d.ItemCode and a.LocationCode=e.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtRequestNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.RequestNo=" + "'" + TxtRequestNo.Text + "'";
                                }
                               
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }

                                SW.SWComSearch(str, "LocationCode", "a.LocationCode", "e.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            else if (CmbType.Text == "Detailed")
                            {
                                string str = "select distinct a.LocationCode,e.LocationName from Tbl_GenMatReqHd a,Tbl_GenMatReqDt b, Tbl_DepartmentMaster c,Tbl_ItemHd d,Tbl_Location e where  a.RequestNo=b.RequestNo and a.DepartmentCode=c.DepartmentCode and b.Itemcode=d.ItemCode and a.LocationCode=e.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtRequestNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.RequestNo=" + "'" + TxtRequestNo.Text + "'";
                                }
                               
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }

                                SW.SWComSearch(str, "LocationCode", "a.LocationCode", "e.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
 
                            }

                            }
                        break;
                 
                    case "RequestNo":
                        {

                            if (CmbType.Text == "Detailed")
                            {
                                string str = " Select distinct a.RequestNo,a.RequestDate from Tbl_GenMatReqHd a,Tbl_GenMatReqDt b,Tbl_DepartmentMaster c,Tbl_ItemHd d where a.RequestNo=b.RequestNo and a.DepartmentCode=c.DepartmentCode and b.ItemCode=d.ItemCode  and a.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }
                               
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }

                                SW.SWComSearch(str, "RequestNo", "a.RequestNo", "a.RequestDate", this, "where", "Request No", "Request Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        
                            }
                        break;
                    case "ItemCode":
                        {


                            if (CmbType.Text == "Summary ")
                            {
                                string str = "Select distinct b.ItemCode,d.ItemName,d.CustomerPartNo from Tbl_GenMatReqHd a,Tbl_GenMatReqDt b,Tbl_ItemHd d where a.RequestNo=b.RequestNo and b.ItemCode=d.ItemCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";

                                if (TxtLocationCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                }

                                SW.SWComSearch(str, "ItemCode", "b.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Asc", "d.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmbType.Text == "Detailed")
                            {
                              
                            
                                    string str = "Select distinct b.ItemCode,d.ItemName,d.CustomerPartNo from Tbl_GenMatReqHd a,Tbl_GenMatReqDt b,Tbl_ItemHd d where a.RequestNo=b.RequestNo and b.ItemCode=d.ItemCode and a.AccYear='" + MdlAuto.StrAccYear + "'";

                                    if (TxtLocationCode.Text != "")
                                    {
                                        str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                                    }

                                    if (TxtRequestNo.Text != "")
                                    {
                                        str = str + " " + "and" + " " + "a.RequestNo=" + "'" + TxtRequestNo.Text + "'";
                                    }


                                    SW.SWComSearch(str, "ItemCode", "b.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Asc", "d.CustomerPartNo ", "Customer Part No ", "", "", "", "", "", "", "", "", "", 0, "");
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
                if (CmbType.Text != "")
                {

                    Callsearch("LocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialRequest");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please Select Report Type");
                }
            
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
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LocationCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialRequest");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Select Report Type");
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
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("LocationCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialRequest");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Select Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (CmbType.Text != "")
            {
               if (CmbType.Text == "Summary ")
                {
                    LoadReport2();
                }
                else if (CmbType.Text == "Detailed")
                {
                    LoadReport3();
                }
            }
            else
            {
                MessageBox.Show("Select Report Type");
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdStockInward.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationname.Clear();          
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtRequestNo.Clear();
            GrdStockInward.Rows.Count = 1;
           // CmbType.SelectedIndex = -1;
        }

        private void TxtInspNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("RequestNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialRequest");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("RequestNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialRequest");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Select Report Type");
                }




            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("RequestNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialRequest");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Select Report Type");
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
                if (CmbType.Text != "")
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialRequest");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select Report Type");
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
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialRequest");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Select Report Type");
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
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialRequest");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Select Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("SupplierCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialRequest");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SupplierCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialRequest");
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

        private void TxtSuppCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SupplierCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMaterialRequest");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmReceivingInspectionRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            DialogResult result;
            result = MessageBox.Show("Do you want to Exit?", "", MessageBoxButtons.YesNo);
            if (result == DialogResult.Yes)
            {
                this.Hide();
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (CmbType.Text == "Summary ")
            {
                TxtRequestNo.Visible = false;
                label1.Visible = false;
                label5.Visible = true;
                TxtFrom.Visible = true;
                TxtToDate.Visible = true;
                label2.Visible = true;
                dateTimePicker1.Visible = true;
                dateTimePicker2.Visible = true;
            }
           else if (CmbType.Text == "Detailed")
            {
                TxtRequestNo.Visible = true;
                label1.Visible = true;
                label5.Visible = true;
                TxtFrom.Visible = true;
                TxtToDate.Visible = true;
                label2.Visible = true;
                dateTimePicker1.Visible = true;
                dateTimePicker2.Visible = true;
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtToDate.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
        }

        private void FrmGeneralMaterialVsIssue_Load(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFrom);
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

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtToDate);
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

      
    }
}
