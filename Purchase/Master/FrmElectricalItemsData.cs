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
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmElectricalItemsData : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        //private int ItemChecked = 4;
        DataTable dt = new DataTable();
        DataTable dt1 = new DataTable();
        String UplodeFile = "";
        string FileExtension = "";
        string DrawingPath = "";
        SaveFileDialog sfd = new SaveFileDialog();
      //  int inc = 0;
        int incno = 0;
        public FrmElectricalItemsData()
        {
            InitializeComponent();
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Item":
                    SW.SWComSearch(" select ItemCode,ItemName from Tbl_ItemCatHd ", "Item", "ItemCode", "ItemName", this, "", " ItemCode", "ItemName", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "UOM":
                    SW.SWComSearch(" select UOMCode ,UOMName  from Tbl_UOM  ", "UOM", "UOMCode", "UOMName", this, "", " UOMCode", "UOMName", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
               

            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Item":
                    TxtSAreaCode.Text = FrmView.listvar;
                    break;
                case "UOM":
                    txtuom.Text = FrmView.listvar;
                    break;
         
            }


        }
        public void combofill()
        {
            DataTable dt = new DataTable();
            dt.Rows.Clear();
            dt = BL.SelectElectricItemData("", "FillGrid1","");
            CmbType.DisplayMember = "ItemCategory";
            CmbType.ValueMember = "ItemCategory";
            CmbType.DataSource = dt;
        }
        private void FrmElectricalItemsData_Load(object sender, EventArgs e)
        {
            CmbType.Text = "Registor";
            Codegen();
            FillGrid();
            combofill();
            panel1.AutoScroll = true;
            ComboItemfill();
            Item();
            //Column checkboxCol = FlxElectricSpec.Cols[ItemChecked];
            //checkboxCol.DataType = typeof(Boolean);
            //checkboxCol.Width = 75;          
            
           
        }
        private void FillGrid()
        {
            dt.Rows.Clear();

            dt = BL.SelectElectricItemData("", "FillGrid","");
            GrdArea.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdArea.Rows.Add();
                    GrdArea[i + 1, 0] = i + 1;
                    GrdArea[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString ();
                    GrdArea[i + 1, 2] = dt.Rows[i]["ItemName"].ToString ();
                }
            }
           
         
        }
        public void Codegen()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectElectricItemData("", "MaxIncNo", CmbType .Text);
           // CmbType.Text = "Registor";+
            string params1 = "", para1 = "";
            if (CmbType.Text.Length > 4)
            {
                params1 = CmbType.Text;
                para1 = params1.Substring(0, 3);
            }
            else
            {
                para1 = CmbType.Text;
            }

            if (Convert.ToInt32(dt.Rows[0]["IncNo"]) == 0)
            {
                 incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                TxtElectricitemCode.Text = para1 + "001";//+ Convert.ToString(String.Format("{0:D2}",incno));
            }
            else
            {
                
                 incno = Convert.ToInt32(dt.Rows[0]["IncNo"]) ;
                TxtElectricitemCode.Text = para1 + Convert.ToString(String.Format("{0:D3}", incno));
            }
        }

     
        private void TxtValue_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Value");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtvoltage_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Voltage");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtpackage_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Package");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txttolerance_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Tolerance");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void txtothres_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Others");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Type");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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
                }
                if (TxtElectricitemCode.Text == "")
                {
                    MessageBox.Show(" Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtElectricitemCode.Focus();
                }
                else
                {
                if (SW.ValidateForm(this))
                {
                    //if (StrAction == "Save")
                    //{
                        for (int i = 1; i < FlxElectricSpec.Rows.Count; i++)
                        {
                            //if (Convert.ToBoolean(FlxElectricSpec[i, 4]) == true)
                            //{
                            String Approved = Convert.ToString(FlxElectricSpec[i, 4]);
                            String ChkApproved = "";
                            if ((Approved == "True") && (Convert.ToString(FlxElectricSpec[i, 3]) == ""))
                            {
                                //if (SW.SWFlxGridValidate(FlxElectricSpec))
                                //{
                                //if (Convert.ToString(FlxElectricSpec[i, 3]) != "")
                                //{
                                    MessageBox.Show("ShortName Should Not be Empty", SW.strCompanyName);
                                    return;
                                //}                               

                            }
                            else
                            {
                                FlxElectricSpec.Tag = "SOOO";
                            }

                        }
                    //}
                      
                        //if (SW.SWFlxGridValidate(FlxElectricSpec))
                        //{
                     
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                // Codegen();
                                FlxElectricSpec.Rows.Count = 1;
                                FillGrid();
                                //pictureBox1.Image = null;

                            }
                    //}
                       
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

        public byte[] imageToByteArray(System.Drawing.Image imageIn)
        {
            MemoryStream ms = new MemoryStream();
            imageIn.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg );
            return ms.ToArray();
        }

        public Image byteArrayToImage(byte[] byteArrayIn)
        {
            MemoryStream ms = new MemoryStream(byteArrayIn);
            Image returnImage = Image.FromStream(ms);
            return returnImage;
        }

        private void InsertEdata(String Type)
        {
            byte[] img;

            if (pictureBox1.Image != null)
            {

                img = imageToByteArray(pictureBox1.Image);
            }

            DataTable DtData = new DataTable();
            DataRow DRow;
            string incNo = "";
            DataTable DtAllocate = new DataTable();
            DtData.Columns.Add(new DataColumn("Code", typeof(String)));
            DtData.Columns.Add(new DataColumn("Specification", typeof(String)));
            DtData.Columns.Add(new DataColumn("Value", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(String)));
            DtData.Columns.Add(new DataColumn("ShortName", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemOrder", typeof(String)));
            DtData.Rows.Clear();
            DtAllocate.Rows.Clear();
           // FlxElectricSpec.Rows.Count = 1
          
            for (int i = 1; i < FlxElectricSpec.Rows.Count; i++)
            {
                //if (Convert.ToBoolean(FlxElectricSpec[i, 4]) == true)
                //{
                    String Approved = Convert.ToString(FlxElectricSpec[i, 4]);
                    String ChkApproved = "";
                    if (Approved == "True")
                    {
                        ChkApproved = "1";
                    }
                    else if (Approved == "False")
                    {
                        ChkApproved = "0";
                    }
                    DRow = DtData.NewRow();
                    DRow["Code"] = TxtElectricitemCode.Text;
                    DRow["Specification"] = FlxElectricSpec[i , 1];
                    DRow["Value"] = FlxElectricSpec[i , 2];
                    DRow["SINO"] = Convert.ToInt16(i + 1);
                    DRow["ShortName"] = FlxElectricSpec[i , 3];
                    DRow["ItemOrder"] = ChkApproved;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                //}
            }
            DtAllocate = DtData;
            string a = "",c="", aa = "", bb="",itemname = "", spec = "";
            int count = 0; int length = 0;
            for ( int k = 1; k < FlxElectricSpec.Rows.Count; k++)
            {
                if (Convert.ToBoolean(FlxElectricSpec[k, 4]) == true)
                {
                    String Approved = Convert.ToString(FlxElectricSpec[k, 4]);
                    String ChkApproved;
                    if (Approved == "True")
                    {
                        ChkApproved = "1";
                    }
                    else
                    {
                        ChkApproved = "0";
                    }
                    count++;
                    if (FlxElectricSpec[k, 3] != null)
                    {
                        length = FlxElectricSpec[k, 3].ToString().Length;
                    }

                    if (length > 0)
                    {
                        if (FlxElectricSpec[k, 3] != null)
                        {
                            if (count == 0)
                            {

                                a += FlxElectricSpec[k, 3].ToString();

                            }
                            else
                            {
                                a = a.Trim() + "-" + FlxElectricSpec[k , 3].ToString().Trim();
                                a = a.Trim();
                            }
                        }
                    } 
                                     
                }
            }      
         
            aa = CmbType.Text;
            bb = CmbItem.Text;
            itemname = aa +"-"+bb+"-"+ ""+a;
            txtelectricitemname.Text = itemname;
            
                if (Type == "Insert")
                {
                    if (SW.ChkReverseDatarptchk("This Component", "Tbl_ItemCatHd", "ItemName", txtelectricitemname.Text, "", "", ""))
                    {
                        
                        MemoryStream ms = new MemoryStream();
                        Codegen();
                        //int len = TxtElectricitemCode.Text.Length;
                        //if (len > 4)
                        //{
                        //    incNo = TxtElectricitemCode.Text.Substring(3, 3);
                        //}
                        //else
                        //{
                        //    incNo = TxtElectricitemCode.Text.Substring(1, 3);
                        //}
                        
                        // inc = Convert.ToInt32(incNo);
                        if (txtprice.Text == "")
                        {
                            txtprice.Text = "0.0";
                        }

                        //dt = BL.ElectricItemData(TxtElectricitemCode.Text, txtelectricitemname.Text, CmbType.Text,
                        //       incno, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                        //       "Insert", DtAllocate, TxtCert1.Text, txtuom.Text, Convert.ToDouble(txtprice.Text));

                        if (pictureBox1.Image != null)
                        {
                            dt = BL.ElectricItemData(TxtElectricitemCode.Text, txtelectricitemname.Text, CmbType.Text,
                                incno, SWOT_MFG.MdlAuto.StrUserName,(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                                "Insert", DtAllocate, txtuom.Text, Convert.ToDouble(txtprice.Text), CmbItem.Text
                                );
                        }
                        else
                        {
                            dt = BL.ElectricItemData(TxtElectricitemCode.Text, txtelectricitemname.Text, CmbType.Text,
                       incno, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                       "Insert", DtAllocate, txtuom.Text, Convert.ToDouble(txtprice.Text), CmbItem.Text);
                        }

                        StrErrorResult = BL.checkErrorinDatatable(dt);
                        if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                        {
                            // MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            SW.SWCntrlsClear(this);
                            // SW.SetFunctionalrights("Marketing", "ElectricItem");
                            StrAction = "Save";
                            SW.SWFormButtonStatus(this, "Save");
                            TxtElectricitemCode.Focus();
                            DtAllocate.Rows.Clear();
                            DtData.Rows.Clear();
                            //combofill();
                            //ComboItemfill();
                            FlxElectricSpec.Rows.Count = 1;
                            //FillGrid();

                        }
                        else
                        {
                            MessageBox.Show("Item Code already exists");
                        }
                    }
                }
                else if (Type == "Update")
                 {
                    double price = 0;
                    if (txtprice.Text != "")
                    {
                        price = Convert .ToDouble ( txtprice.Text);
                    }


                    //dt = BL.ElectricItemData(TxtElectricitemCode.Text, txtelectricitemname.Text, CmbType.Text,
                    //        incno, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                    //        "Update", DtAllocate, TxtCert1.Text, txtuom.Text, price);

                    MemoryStream ms = new MemoryStream();
                    if (pictureBox1.Image != null)
                    {

                        dt = BL.ElectricItemData(TxtElectricitemCode.Text, txtelectricitemname.Text, CmbType.Text,
                               incno, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                               "Update", DtAllocate, txtuom.Text, price, CmbItem.Text);
                    }
                    else
                    {

                        dt = BL.ElectricItemData(TxtElectricitemCode.Text, txtelectricitemname.Text, CmbType.Text,
                           incno, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                           "Update", DtAllocate, txtuom.Text, price, CmbItem.Text);

                    }
                    StrErrorResult = BL.checkErrorinDatatable(dt);
                    if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                    {
                        // MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        SW.SWCntrlsClear(this);
                        // SW.SetFunctionalrights("Marketing", "ElectricItem");
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        TxtElectricitemCode.Focus();
                        DtAllocate.Rows.Clear();
                        DtData.Rows.Clear();
                        FlxElectricSpec.Rows.Count = 1;
                        //FillGrid();

                    }
                    else
                    {
                        //MessageBox.Show("Error Result :" + StrErrorResult.ToString());
                        MessageBox.Show("Item Code already exists");
                    }
                   
                }

                SW.SWCntrlsClear(this);
                // SW.SetFunctionalrights("Marketing", "ElectricItem");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtElectricitemCode.Focus();
                DtAllocate.Rows.Clear();
                DtData.Rows.Clear();
                FlxElectricSpec.Rows.Count = 1;


            

        }

        private void textBox1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Type");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Type");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void txtpackage_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Package");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void txtpackage_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Package");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void TxtValue_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Value");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void TxtValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Value");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void txtvoltage_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Voltage");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void txtvoltage_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Voltage");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void txttolerance_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Tolerance");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void txttolerance_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Tolerance");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void txtothres_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Others");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void txtothres_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Others");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //DataTable dt = new DataTable();
            //dt.Rows.Clear();
            //dt = BL.SelectElectricItemData(CmbType.Text, "FillGrid3", "");
            //CmbType.DisplayMember = "ItemCategory";
            //CmbType.ValueMember = "ItemCategory";
            //CmbType.DataSource = dt;
            //combofill();
            ComboItemfill();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    //SW.SetFunctionalrights("Warehouse", "Area");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FlxElectricSpec.Rows.Count = 1;
                    FlxElectricSpec.Rows.Count = 2;
                        //Codegen();
                   // FillGrid();
                   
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

        private void tabPage1_Click(object sender, EventArgs e)
        {

        }

        private void TxtSAreaCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Item");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
            FrmV.ShowDialog(this);
        }

        private void GrdArea_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = GrdArea .Row;
                if (selectedRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(GrdArea[selectedRow, 1]) != "")
                        {
                            if (GrdArea.ColSel == 3)
                            {
                               
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                DataTable dt1 = new DataTable();
                                dt1.Rows.Clear();
                                TxtElectricitemCode.Clear();
                                txtelectricitemname.Clear();
                                TxtCert1.Clear();
                                FlxElectricSpec.Rows.Count = 1;
                                dt1 = BL.SelectElectricItemData(GrdArea[selectedRow, 1].ToString (), "Select","");
                                for (int i = 0; i < dt1.Rows.Count; i++)
                                {
                                    CmbType.Text = dt1.Rows[i]["ItemCategory"].ToString();
                                  TxtElectricitemCode .Text = dt1.Rows[i]["ItemCode"].ToString();
                                  txtelectricitemname .Text = dt1.Rows [i]["ItemName"].ToString ();                                 
                                   // TxtCert1 .Text =dt1.Rows [i]["HeatNoRequired"].ToString ();
                                    txtuom.Text = dt1.Rows[i]["UOM"].ToString();
                                    txtprice.Text = dt1.Rows[i]["Cost"].ToString();
                                 
                                }
                                Displaydt();
                                
                                tabControl1 .SelectedTab = tabPage1;
                               
                                SW.SWFormButtonStatus(this, "Update");
                            }
                            else if (GrdArea.ColSel == 4)
                            {
                                String c = "", c1 = "";
                                c = Convert.ToString(GrdArea[selectedRow, 1]).ToString();
                                c1 = c + "%";
                                if (SW.ChkReverseData1("This Category is ", "tbl_bomdt", "MaterialCode", c1, "", "", "") == true)
                                {

                                    if (SW.ChkReverseData1("This Category is ", "tbl_bomhd", "PartCode", c1, "", "", "") == true)
                                    {

                                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            String StrDeleteErrorResult;
                                            DataTable DeleteDtData = new DataTable();

                                            DeleteDtData = BL.SelectElectricItemData(Convert.ToString(GrdArea[selectedRow, 1]).ToString(), "Delete", "");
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
                                    }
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

        public void Displaydt()
        {
          
            DataTable t2 = new DataTable();
            int selectedRow = GrdArea.Row;
            t2.Rows.Clear();
            FlxElectricSpec.Rows.Count = 1;
            t2 = BL.SelectElectricItemData(GrdArea[selectedRow, 1].ToString(), "SelectDt", "");
            if (t2.Rows.Count > 0)
            {
                for (int i = 0; i < t2.Rows.Count; i++)
                {
                    FlxElectricSpec.Rows.Add();
                    FlxElectricSpec[i + 1, 0] = i + 1;
                    FlxElectricSpec[i + 1, 1] = t2.Rows[i]["Specification"].ToString();
                    FlxElectricSpec[i + 1, 2] = t2.Rows[i]["Value"].ToString();
                    FlxElectricSpec[i + 1, 3] = t2.Rows[i]["ShortName"].ToString();
                    if (Convert.ToString(t2.Rows[i]["ItemOrder"]).ToString() == "1")
                    {
                        FlxElectricSpec[i + 1, 4] = true;
                    }
                    else if (Convert.ToString(t2.Rows[i]["ItemOrder"]).ToString() == "0")
                    {
                        FlxElectricSpec[i + 1, 4]= false;
                    }
                }
            }
            //else
            //{
            //    dt1.Rows.Clear();
            //    FlxElectricSpec.Rows.Count = 1;
            //    dt1 = BL.SelectElectricItemData(CmbType.Text, "FillGrid2", "");
            //    for (int i = 0; i < dt1.Rows.Count; i++)
            //    {
            //        FlxElectricSpec.Rows.Add();

            //        FlxElectricSpec[i + 1, 1] = dt1.Rows[i]["Specification"].ToString();

            //    }
            //}
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            DataTable dt2 = new DataTable();
            dt2.Rows.Clear();

            dt2 = BL.SelectElectricItemData(TxtSAreaCode.Text, "Select","");
            GrdArea.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt2.Rows.Count; i++)
                {
                    GrdArea.Rows.Add();
                    GrdArea[i + 1, 0] = i + 1;
                    GrdArea[i + 1, 1] = dt2.Rows[i]["ItemCode"].ToString();
                    GrdArea[i + 1, 2] = dt2.Rows[i]["ItemName"].ToString();
                }
            }
           
         
      
        }

        private void TxtSAreaCode_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void TxtSAreaCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void c1FlexGrid1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxElectricSpec);
                SW.SWRowHeaderNocomp(FlxElectricSpec);
            }
            else if (e.KeyCode == Keys.F2)
            {
                if (GrdArea.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxElectricSpec);
                    SW.SWRowHeaderNocomp(FlxElectricSpec);
                }
            }
           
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
                    //sps = sp.Split(".".ToCharArray());
                    //string fileName = Item;
                    sps = sp.Split("\\".ToCharArray());
                    string fileName = sps[5].ToString ();

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\Inspection";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\ElectricalProducts\\" + fileName + "." + sps.Last();
                    string File = Path.GetFileName(ExsitFile);

                    if (File == fileName + "." + sps.Last())
                    {
                        try
                        {
                            System.IO.File.Delete(ExsitFile);
                        }
                        catch (IOException iox)
                        {
                            Console.WriteLine(iox.Message);
                        }
                    }
                    System.IO.File.Copy(sourceFile, destFile, true);
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }


        private void BtnBrowse1_Click(object sender, EventArgs e)
        {
            
            if (TxtElectricitemCode.Text != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                
                if (result == DialogResult.OK) // Test result.
                {
                    

                    string file = openFileDialog1.FileName;
                    Image image = Image.FromFile(file);
                    pictureBox1.Image = image;

                    String filename = DialogResult.ToString();
                    TxtCert1.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert1.Text));
                }
                if (TxtCert1.Text != "")
                {
                    String Path = Convert.ToString(TxtCert1.Text);
                    string item = Convert.ToString(TxtElectricitemCode .Text + '-' + MdlAuto .StrAccYear  );
                    //string item = Convert.ToString(txtelectricitemname .Text + '-' + MdlAuto.StrAccYear);
                    FileCopy(Path, item);
                    
                    TxtCert1.Text = Convert.ToString(UplodeFile);
                }
            }
        }
        
        private void BtnPreview1_Click(object sender, EventArgs e)
        {
                 if (Convert.ToString(TxtCert1.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(TxtCert1.Text));
                }
            

        }

        private void txtuom_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("UOM");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void txtuom_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("UOM");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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

        private void txtuom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("UOM");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElectricalItemsData");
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
        public void Item()
        {
            DataTable dt = new DataTable();
            dt.Rows.Clear();
            FlxElectricSpec.Rows.Count = 1;
            dt = BL.SelectElectricItemData(CmbType.Text, "Item",CmbItem.Text);
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                FlxElectricSpec.Rows.Add();
                FlxElectricSpec[i + 1, 1] = dt.Rows[i]["Specification"].ToString();

            }
            SW.SWRowHeaderNocomp(FlxElectricSpec);
            Codegen();
        }

        private void txtprice_KeyPress(object sender, KeyPressEventArgs e)
        {
           
            SW.AllowNumeric(txtprice ,e );
        }
        public void ComboItemfill()
        {
            DataTable dt = new DataTable();
            dt.Rows.Clear();
            dt = BL.SelectElectricItemData(CmbType.Text,"FillGrid2", "");
            CmbItem.DisplayMember = "CategoryType";
            CmbItem.ValueMember = "CategoryType";
            CmbItem.DataSource = dt;
        }

        private void CmbItem_SelectedIndexChanged(object sender, EventArgs e)
        {
            Item();
           
        }

    }
}
