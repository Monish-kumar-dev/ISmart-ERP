using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmElectricalParameterType : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        int incno = 0;
        public FrmElectricalParameterType()
        {
            InitializeComponent();
        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Item":
                    SW.SWComSearch(" select Code,ItemCategory from Tbl_ElectricParamsHd  where 1=1", "Item", "Code", "ItemCategory", this, "where", " Code", " ItemCategory", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                //case "Catagory":
                //    SW.SWComSearch("select ElectricParameter from Tbl_ElectricParamsCat   where  ElectricParameter not in (select ItemCategory from Tbl_ElectricParamsHd)", "Catagory", "ElectricParameter", "Electric Parameter", this, "where", "", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
               

            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Item":
                    TxtSAreaCode.Text = FrmView.listvar;
                    break;            
              
            }


        }
        public void Codegen()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectElectricalParameterType("", "MaxIncNo","" );

            if (Convert.ToInt32(dt.Rows[0]["IncNo"]) == 0)
            {
                 incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                txtitemcode.Text = "001";//+ Convert.ToString(String.Format("{0:D2}",incno));
            }
            else
            {
                 incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                txtitemcode.Text = Convert.ToString(String.Format("{0:D3}", incno + 1));
            }
        }
        public void combofill()
        {
            DataTable dt = new DataTable();
            dt.Rows.Clear();
            dt = BL.SelectElectricalParameterType("", "FillGrid","");
            //CmbType1.Items.Add("Select");           
            CmbType1.DisplayMember = "ElectricParameter";
            CmbType1.ValueMember = "ElectricParameter";
            CmbType1.DataSource = dt;
        }
        public void combofillType()
        {
            DataTable dt45 = new DataTable();
            dt45.Rows.Clear();
            dt45 = BL.SelectElectricalParameterType("", "Type", CmbType1.Text);
           // CmbType.DisplayMember = "Type";
            CmbType.DisplayMember = "Type";
            CmbType.ValueMember = "Type";
            CmbType.DataSource = dt45;      
        }
        private void FrmElectricalParameterType_Load(object sender, EventArgs e)
        {
            Codegen();
            combofill();
            combofillType();
            FillGrid();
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
                if (txtitemcode.Text == "")
                {
                    MessageBox.Show(" Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtitemcode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            Codegen();
                            combofill();
                            combofillType();
                            FillGrid();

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
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertEdata(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertEdata(StrFlagtype);
            }
        }

        private void InsertEdata(String Type)
        {
            DataTable DtData = new DataTable();
            DataRow DRow;

            DataTable DtAllocate = new DataTable();
            DtData.Columns.Add(new DataColumn("Code", typeof(String)));
            DtData.Columns.Add(new DataColumn("Specification", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(String)));
            DtData.Rows.Clear();

            string incNo = txtitemcode.Text;
            int inc = Convert.ToInt32(incNo);
            for (int i = 0; i < GrdArea.Rows .Count  - 1; i++)
            {
                DRow = DtData.NewRow();

                DRow["Code"] = txtitemcode.Text;
                DRow["Specification"] = GrdArea[i + 1, 1]; 
                
                DRow["SINO"] = Convert.ToInt16(i + 1);

                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtAllocate = DtData;
            if (Type == "Insert")
            {
                Codegen();
                dt = BL.ElectricalParameterType("Insert", txtitemcode.Text, CmbType1.Text, incno, SWOT_MFG.MdlAuto.StrUserName,
                    (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, CmbType.Text);
            }
            else if (Type == "Update")
            {
                dt = BL.ElectricalParameterType("Update", txtitemcode.Text, CmbType1.Text, incno, SWOT_MFG.MdlAuto.StrUserName,
                   (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate,CmbType.Text);

            }
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "ElectricItem");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                txtitemcode.Focus();
                DtAllocate.Rows.Clear();
                DtData.Rows.Clear();
                GrdArea.Rows.Count = 1;
                GrdArea.Rows.Count = 2;
                combofill();
                combofillType();
               // FillGrid();

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                   // SW.SetFunctionalrights("Warehouse", "Area");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                   // TxtElectriccatName.Focus();
                    Codegen();
                    GrdArea.Rows.Count = 1;
                    GrdArea.Rows.Count = 2;
                    CmbType1.Enabled = true;
                    combofill();
                    combofillType();
                    //FillGrid();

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

        private void GrdArea_LeaveCell(object sender, EventArgs e)
        {
           
            
          
        }

        private void GrdArea_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void GrdArea_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdArea, GrdArea.Cols.Count, 13);
            }
            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdArea);
                SW.SWRowHeaderNocomp(GrdArea);
            }
            else if (e.KeyCode == Keys.F2)
            {
                if (GrdArea.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdArea);
                    SW.SWRowHeaderNocomp(GrdArea);
                }
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {

        }

        private void TxtSAreaCode_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtSAreaCode_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtSAreaCode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtSAreaCode_DoubleClick_1(object sender, EventArgs e)
        {
            Callsearch("Item");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalParameterType");
            FrmV.ShowDialog(this);
        }

        private void TxtSAreaCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalParameterType");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSAreaCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalParameterType");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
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
            DataTable dt1 = new DataTable();
             dt1.Rows.Clear();
            FlxElectrical.Rows.Count = 1;
            dt1 = BL.SelectElectricalParameterType(TxtSAreaCode.Text, "ShowAll","");

            for (int i = 0; i < dt1.Rows.Count; i++)
            {
                FlxElectrical.Rows.Add();
                //FlxElectrical[i + 1, 0] = i + 1;
                FlxElectrical[i + 1, 1] = dt1.Rows[i]["Code"].ToString();
                FlxElectrical[i + 1, 2] = dt1.Rows[i]["ItemCategory"].ToString();
            }

            SW.SWRowHeaderNocomp(FlxElectrical);


        }

        private void BtnShowAll_Click_1(object sender, EventArgs e)
        {
            
            DataTable dt1 = new DataTable();
           // dt1.Rows.Clear();
            FlxElectrical.Rows.Count = 1;
            dt1 = BL.SelectElectricalParameterType(TxtSAreaCode.Text , "ShowAll","");
            
            for (int i = 0; i < dt1.Rows.Count ; i++)
            {
                FlxElectrical.Rows.Add();
                //FlxElectrical[i + 1, 0] = i + 1;
                FlxElectrical[i + 1, 1] = dt1.Rows[i]["Code"].ToString();
                FlxElectrical[i + 1, 2] = dt1.Rows[i]["ItemCategory"].ToString();
            }

            SW.SWRowHeaderNocomp(FlxElectrical);
        }

        private void FlxElectrical_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FlxElectrical .Row;
                //if (FlxElectrical.MouseRow > 0)
                //{
                if (selectedRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FlxElectrical[selectedRow, 1]) != "")
                        {
                            if (FlxElectrical.ColSel == 3)
                            {

                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";                               
                                DisplayHeader();
                                DisplayDt();
                                CmbType1.Enabled = false;
                                tabControl1.SelectedTab = tabPage1;

                                SW.SWFormButtonStatus(this, "Update");
                            }
                            else if (FlxElectrical.ColSel == 4)
                            {
                                //MessageBox.Show("Delete not allowed");
                                String c = "", c1 = "";
                                c = Convert.ToString(FlxElectrical[selectedRow, 2]).ToString();
                                c1 = c + "%";
                               
                               
                                if (SW.ChkReverseData1("This Category is moved to component master", "tbl_itemhd", "ItemName", c1, "", "", "") == true)
                                {

                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();

                                        DeleteDtData = BL.SelectElectricalParameterType(Convert.ToString(FlxElectrical[selectedRow, 1]).ToString(), "Delete","");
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
                                        FillGrid();

                                        Codegen();

                                        StrAction = "Save";
                                        BtnSubmit.Text = "&Submit";
                                    }
                                    // FrmUOM_Activated("", e);
                                    // SW.SetFunctionalrights("Warehouse", "Area");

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

        public void DisplayHeader()
        {
            DataTable t1 = new DataTable();
            int selectedRow = FlxElectrical.Row;
            t1.Rows.Clear();
            GrdArea.Rows.Count = 1;
            //CmbType1.Text = "";
            t1 = BL.SelectElectricalParameterType(FlxElectrical[selectedRow, 1].ToString(), "SelectHd","");
            for (int i = 0; i < t1.Rows.Count; i++)
            {
                txtitemcode.Text = t1.Rows[i]["Code"].ToString();
                CmbType1.DataSource = null;
                CmbType1.Items.Clear();
                string a = t1.Rows[i]["ItemCategory"].ToString();
                CmbType1.Text = a;
                CmbType.DataSource = null;
                CmbType.Items.Clear();
                string b = t1.Rows[i]["CategoryType"].ToString();
                CmbType.Text = b;
                
            }
        }

        public void DisplayDt()
        {
            DataTable t2 = new DataTable();        
           
            int selectedRow = FlxElectrical.Row;
            t2.Rows.Clear();
            GrdArea.Rows.Count = 1;
            t2 = BL.SelectElectricalParameterType(FlxElectrical[selectedRow, 1].ToString(), "SelectDt","");
            for (int i = 0; i < t2.Rows.Count; i++)
            {
                GrdArea.Rows.Add();
                GrdArea[i + 1, 0] = i + 1;
                GrdArea[i + 1, 1] = t2.Rows[i]["Specification"].ToString();
          
            }
        }

        private void txtelectriccat_DoubleClick(object sender, EventArgs e)
        {
            //Callsearch("Catagory");
            //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalParameterType");
            //FrmV.ShowDialog(this);
    

        }

        private void txtelectriccat_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void button2_Click(object sender, EventArgs e)
        {
            DataTable dt2 = new DataTable();
            dt2.Rows.Clear();
            dt2 = BL.SelectElectricalParameterType(TxtSAreaCode.Text, "Show","");
            FlxElectrical.Rows.Count = 1;
            for (int i = 0; i < dt2.Rows.Count; i++)
            {
                FlxElectrical.Rows.Add();
                //FlxElectrical[i + 1, 0] = i + 1;
                FlxElectrical[i + 1, 1] = dt2.Rows[i]["Code"].ToString();
                FlxElectrical[i + 1, 2] = dt2.Rows[i]["ItemCategory"].ToString();
            }

            SW.SWRowHeaderNocomp(FlxElectrical);
           
        }

        private void CmbType1_SelectedIndexChanged(object sender, EventArgs e)
        {
            combofillType();
           // CmbType.SelectedIndex = -1;
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void CmbType_MouseDown(object sender, MouseEventArgs e)
        {
            //if (CmbType1.Text == "")
            //{
            //    CmbType.Items.Clear();
            //    CmbType.Refresh();
            //    MessageBox.Show("Select The Category");

            //}
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
           // CmbType.SelectedIndex = -1;
         
          
        }

        private void comboBox1_SelectedIndexChanged_1(object sender, EventArgs e)
        {
          
           // combofillType();
            
        }

        private void CmbType1_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
    }
}
