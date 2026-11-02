using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;

namespace SWOT_MFG
{

    public partial class FrmInternalWo : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc;
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        public FrmInternalWo()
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
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertCostCategory(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertCostCategory(StrFlagtype);
            }
        }

        private void InsertCostCategory(String Type)
        {
            if (Type == "Insert")
            {
                AutoColorCode();
            }
            dt.Rows.Clear();

            dt = BL.InsertInternalWo(TxtLocationCode.Text, TxtLocationCode.Text+TxtInternalWoNo.Text + '/' + TxtAccyear.Text, TxtInternalWoDate.Text, TxtWoNo.Text,
                txtCustCode.Text,txtItemcode.Text,TxtQty.Text,MdlAuto.StrUserName,TxtAccyear.Text, TmpInc, Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Tool Maintenance", "Tool Internal WoNo");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
               // FillGrid();
                AutoColorCode();
                TxtWoNo.Focus();
              
               
                //*****//
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("T005_InternalWOCallSearch", "Location", "Location", MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                    break;
                case "WorkorderNo":
                    SW.SWComSearch("T005_InternalWOCallSearch", "WorkorderNo", "WorkorderNo", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                    break;
                case "Itemcode":
                    SW.SWComSearch("T005_InternalWOCallSearch", "Itemcode", "Itemcode", TxtWoNo.Text, "", "", "", "", "", "", "", "");
                    break;
                case "InternalWo":
                    SW.SWComSearch("T005_InternalWOCallSearch", "InternalWo", "InternalWo", TxtELocationCode.Text, "", "", "", "", "", "", "", "");
                    break;
                case "EditLocation":
                    SW.SWComSearch("T005_InternalWOCallSearch", "EditLocation", "EditLocation", TxtSinternalWono.Text,"", "", "", "", "", "", "", "");
                    break;

                
              
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    AutoColorCode();
                    break;
                case "EditLocation":
                    TxtELocationCode.Text = FrmViewNew.listvar;
                    TxtELocationName.Text = FrmViewNew.ListSubVar;
                    break;
                case "WorkorderNo":
                    TxtWoNo.Text = FrmViewNew.listvar;
                    TxtWoDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    txtCustCode.Text = FrmViewNew.ListSubVar1;
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", txtCustCode.Text);
                    TxtCustOrderNo.Text = FrmViewNew.ListSubVar2;
                    if(FrmViewNew.ListSubVar3!="")
                    TxtCustDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar3).ToString("dd/MM/yyyy");
                    break;
                case "Itemcode":
                    txtItemcode.Text = FrmViewNew.listvar;
                    TxtItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", txtItemcode.Text);
                    TxtUom.Text = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", txtItemcode.Text);
                    TxtQty.Text = FrmViewNew.ListSubVar1;

                    break;
                case "InternalWo":

                    TxtSinternalWono.Text = FrmViewNew.listvar;

                    break;



            }
        }
        private void label4_Click(object sender, EventArgs e)
        {

        }

        private void TxtTempNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
            FrmV.ShowDialog(this);
        }

        private void TxtTempNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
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

        private void TxtTempNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("WorkorderNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
            FrmV.ShowDialog(this);
        }

        private void TxtWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("WorkorderNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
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

        private void TxtWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("WorkorderNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtItemcode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Itemcode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
            FrmV.ShowDialog(this);
        }

        private void txtItemcode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Itemcode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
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

        private void txtItemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Itemcode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void FrmInternalWo_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Tool Maintenance", "Tool Internal WoNo");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
         
        }
        private void AutoColorCode()
        {
            if (StrAction == "Save")
            {
                string str1;
                string TmpStr;
                con = SW.SwotConnection();
                con.Open();
                str1 = "select MAX(IncNo) INCNO from Tbl_InternalWorkOrder Where LocationCode = '"+TxtLocationCode.Text+"'";
                cmd = new SqlCommand(str1, con);
                SqlDataReader dr = cmd.ExecuteReader();
                while (dr.Read())
                {
                    TmpStr = dr["IncNo"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TmpInc = "00001";
                        String OperationCode = "" + TmpInc;
                        TxtInternalWoNo.Text = OperationCode.ToString();                     
                    }
                    else
                    {
                        TmpInc = Convert.ToString(string.Format("{0:D5}", Convert.ToInt64(TmpStr) + 1));
                        String OperationCode = "" + TmpInc.ToString();
                        TxtInternalWoNo.Text = OperationCode.ToString();               
                    }
                }

                TxtInternalWoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccyear.Text = MdlAuto.StrAccYear;
               
                SW.SwotConnection().Close();
            }
        }

        private void TxtSinternalWono_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("InternalWo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
            FrmV.ShowDialog(this);
        }

        private void TxtSinternalWono_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("InternalWo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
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

        private void TxtSinternalWono_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("InternalWo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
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
                }
                String YettoReceive;
                YettoReceive = SW.SWGet_Name("ChkReceive", "tbl_CustPo1hd", "WoNo", TxtWoNo.Text);

                if (Convert.ToString(YettoReceive) == "1")
                {
                    TxtCustOrderNo.Tag = "";
                    TxtCustDate.Tag = "";
                }
                else
                {
                    TxtCustOrderNo.Tag = "S Customer Po No";
                    TxtCustDate.Tag = "D Customer PO Date";
                }

                if (TxtWoNo.Text == "")
                {
                    MessageBox.Show("Work Order should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtWoNo.Focus();
                }

                if (txtItemcode.Text == "")
                {
                    MessageBox.Show("Item Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtWoNo.Focus();
                }
                 
                else
                {

                    if (SW.ValidateForm(this))
                    {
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Tool Maintenance", "Tool Internal WoNo");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    AutoColorCode();
                    TxtLocationCode.Focus();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSinternalWono.Clear();   
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }          
        }
        private void FillGrid()
        {
            GrdServiceMaster.Rows.Count = 1;           
            DataTable dt = new DataTable();
            dt = BL.SelectInternalWo("",TxtSinternalWono.Text, "Fill");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdServiceMaster.Rows.Add();              
                    GrdServiceMaster[i + 1, 1] = dt.Rows[i]["InternalWono"].ToString();
                    GrdServiceMaster[i + 1, 2] = Convert.ToDateTime( dt.Rows[i]["InternalWoDate"]).ToString("dd/MM/yyyy");
                    GrdServiceMaster[i + 1, 3] = dt.Rows[i]["LocationCode"].ToString();
                }
                SW.SWRowHeaderNoComp(GrdServiceMaster);
            }
        }

        private void GrdServiceMaster_Click(object sender, EventArgs e)
        {
            if (GrdServiceMaster.MouseRow > 0)
            {
                int selectedRow = GrdServiceMaster.Row;
                if (GrdServiceMaster.ColSel == 4)
                {

                    SW.SetFunctionalrights("Tool Maintenance", "Tool Internal WoNo");
                    StrAction = "Update";
                    TxtInternalWoNo.Text = Convert.ToString(GrdServiceMaster[selectedRow, 1]);
                    TxtInternalWoDate.Text = Convert.ToString(GrdServiceMaster[selectedRow, 2]);

                    TxtLocationCode.Text = Convert.ToString(GrdServiceMaster[selectedRow, 3]);
                    string sp = (Convert.ToString(GrdServiceMaster[selectedRow, 1]));
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());
                    TxtInternalWoNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                    //TxtInternalWoNo.Text = Convert.ToString(GrdServiceMaster[selectedRow, 1]).Substring(sps[0].Length - 9, 9);
                    TxtAccyear.Text = sps[1];
                    DisplayHeaderTable(Convert.ToString(GrdServiceMaster[selectedRow, 1]));
                    SW.SWFormButtonStatus(this, "Update");
                    GrdServiceMaster.Col = 1;
                    TblInternalWo.SelectedTab = Add;
                }
                else if (GrdServiceMaster.ColSel == 5)
                {

                    SW.SetFunctionalrights("Tool Maintenance", "Tool Internal WoNo");
                    //if (MdlAuto.StrDelete == "0")
                    //{
                    //    MessageBox.Show("Delete not allowed", CompanyName);
                    //    return;
                    //}
                    GrdServiceMaster.Col = 1;
                    if (SW.ChkReverseData("This Internal Work Order", "T001_ToolBomHD", "InternalWoNo", Convert.ToString(GrdServiceMaster[selectedRow, 1]), "", "", "Tool BOM"))
                    {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectInternalWo("",Convert.ToString(GrdServiceMaster[selectedRow, 1]), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);

                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
                         
                            // AutoStateCode();                               
                        }
                    }
                    
                }
            }
        }

        private void TblInternalWo_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TblInternalWo.SelectedTab.Text == "Edit")
            {
                FillGrid();
            }
            else
            {
                if (StrAction == "Cancel")
                {

                    // SW.SWCntrlsClear(this);
                   
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                   
                    // CodeGen();
                }
            }
        }
        public void DisplayHeaderTable(string PoNo)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectInternalWo("",PoNo, "Select");
            if (dt.Rows.Count > 0)
            {

                TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);        // dt.Rows[0]["SupCode"].ToString();
                TxtWoNo.Text = dt.Rows[0]["WoNo"].ToString();
                TxtWoDate.Text = Convert.ToDateTime(dt.Rows[0]["WoDate"]).ToString("dd/MM/yyyy");
                TxtAccyear.Text = dt.Rows[0]["Accyear"].ToString();
                TxtCustOrderNo.Text = dt.Rows[0]["CustPoNo"].ToString();
                TxtCustDate.Text = Convert.ToDateTime(dt.Rows[0]["CustPoDate"]).ToString("dd/MM/yyyy");
                txtCustCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", txtCustCode.Text);
                txtItemcode.Text = dt.Rows[0]["Itemcode"].ToString();
                TxtItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", txtItemcode.Text);
                TxtQty.Text = dt.Rows[0]["Quantity"].ToString();
                TxtUom.Text = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", txtItemcode.Text);
            }

        }

        private void TxtSinternalWono_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtSinternalWono.Text != "")
            //    {

            //        GrdServiceMaster.Rows.Count = 1;
            //        DataTable DS = new DataTable();
            //        string Search = Convert.ToString(TxtSinternalWono.Text);
            //        DS = BL.SelectInternalWo(Search, "TechChanged");
            //        int row = DS.Rows.Count;
            //        if (row > 0)
            //        {
            //            for (int i = 0; i < row; i++)
            //            {
            //                GrdServiceMaster.Rows.Add();
            //                GrdServiceMaster[i + 1, 1] = DS.Rows[i]["InternalWono"].ToString();
            //                GrdServiceMaster[i + 1, 2] = Convert.ToDateTime(DS.Rows[i]["InternalWoDate"]).ToString("dd/MM/yyyy");
            //                GrdServiceMaster[i + 1, 3] = DS.Rows[i]["LocationCode"].ToString();
                           

            //            }
            //        }
            //    }
            //    SW.SWRowHeaderNoComp(GrdServiceMaster);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void BtnShowAll_Click_1(object sender, EventArgs e)
        {
            try
            {
                TxtSinternalWono.Clear();
                TxtELocationCode.Clear();
                TxtELocationName.Clear();
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }      
        }

        private void button1_Click(object sender, EventArgs e)
        {
            GrdServiceMaster.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectInternalWo(TxtELocationCode.Text,TxtSinternalWono.Text, "Get");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdServiceMaster.Rows.Add();
                    GrdServiceMaster[i + 1, 1] = dt.Rows[i]["InternalWono"].ToString();
                    GrdServiceMaster[i + 1, 2] = dt.Rows[i]["InternalWoDate"].ToString();
                    GrdServiceMaster[i + 1, 3] = dt.Rows[i]["LocationCode"].ToString();
                }
            }

            SW.SWRowHeaderNocomp(GrdServiceMaster);
        }

        private void TxtELocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditLocation");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
            FrmV.ShowDialog(this);
        }

        private void TxtELocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EditLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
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

        private void TxtELocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EditLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WOInternal");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSinternalWono_DragDrop(object sender, DragEventArgs e)
        {

        }

    }
}
