using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class frmMCSprint : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        
    
        public frmMCSprint()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void frmMCSprint_Load(object sender, EventArgs e)
        {
            try
            {
                //SW.SWFormColor(this);
                TxtFromSlNo.Enabled = true;
                TxtToSlNo.Enabled = true;
                TxtQuantity.Enabled = false;
                LblProdCategory.ForeColor = this.ForeColor;
                LblProdName .ForeColor = this.ForeColor;
                BtnSubmit.Enabled = false;
                //if (DateTime.Now.Month != 1 && DateTime.Now.Month != 2)
                //{

                //    if (DateTime.Now.AddMonths(-2).Month < 10)
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.Year.ToString().Substring(2, 2) + "0" + (DateTime.Now.AddMonths(-2).Month.ToString()));
                //    }
                //    else 
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.Year.ToString().Substring(2, 2) + (DateTime.Now.AddMonths(-2).Month.ToString()));
                //    }
                    
                //    if (DateTime.Now.AddMonths(-1).Month < 10)
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.Year.ToString().Substring(2, 2) + "0" + (DateTime.Now.AddMonths(-1).Month.ToString()));
                //    }
                //    else
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.Year.ToString().Substring(2, 2) + (DateTime.Now.AddMonths(-1).Month.ToString()));
                //    }

                //    if (DateTime.Now.Month < 10)
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.Year.ToString().Substring(2, 2) + "0" + DateTime.Now.Month.ToString());
                //    }
                //    else 
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.Year.ToString().Substring(2, 2) + DateTime.Now.Month.ToString());
                //    }
                //}
                //else if (DateTime.Now.Month == 1)
                //{
                //    if (DateTime.Now.AddMonths(-2).Month < 10)
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.AddYears(-2).Year.ToString().Substring(2, 2) + "0" + (DateTime.Now.AddMonths(-2).Month.ToString()));
                //    }
                //    else
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.AddYears(-2).Year.ToString().Substring(2, 2) + (DateTime.Now.AddMonths(-2).Month.ToString()));
                //    }

                //    if (DateTime.Now.AddMonths(-1).Month < 10)
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.AddYears(-1).Year.ToString().Substring(2, 2) + "0" + (DateTime.Now.AddMonths(-1).Month.ToString()));
                //    }
                //    else
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.AddYears(-1).Year.ToString().Substring(2, 2) + (DateTime.Now.AddMonths(-1).Month.ToString()));
                //    }
                //    if (DateTime.Now.AddMonths(-1).Month < 10)
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.AddYears(-1).Year.ToString().Substring(2, 2) +"0"+ (DateTime.Now.AddMonths(-1).Month.ToString()));
                //    }
                //    else
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.AddYears(-1).Year.ToString().Substring(2, 2) + (DateTime.Now.AddMonths(-1).Month.ToString()));
                //    }

                //    if (DateTime.Now.Month < 10)
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.Year.ToString().Substring(2, 2) + "0" + DateTime.Now.Month.ToString());
                //    }
                //    else
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.Year.ToString().Substring(2, 2) + DateTime.Now.Month.ToString());
                //    }
                //}
                //else if (DateTime.Now.Month == 2)
                //{
                //    if (DateTime.Now.AddMonths(-2).Month < 10)
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.AddYears(-1).Year.ToString().Substring(2, 2) + "0" + (DateTime.Now.AddMonths(-2).Month.ToString()));
                //    }
                //    else
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.AddYears(-1).Year.ToString().Substring(2, 2) + (DateTime.Now.AddMonths(-2).Month.ToString()));
                //    }

                //    if (DateTime.Now.AddMonths(-1).Month < 10)
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.Year.ToString().Substring(2, 2) + "0" + (DateTime.Now.AddMonths(-1).Month.ToString()));
                //    }
                //    else
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.Year.ToString().Substring(2, 2) + (DateTime.Now.AddMonths(-1).Month.ToString()));
                //    }

                //    if (DateTime.Now.Month < 10)
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.Year.ToString().Substring(2, 2) + "0" + DateTime.Now.Month.ToString());
                //    }
                //    else
                //    {
                //        cmbBatchNo.Items.Add(DateTime.Now.Year.ToString().Substring(2, 2) + DateTime.Now.Month.ToString());
                //    }
                //}
                ////cmbBatchNo.Enabled = false;
                //cmbBatchNo.SelectedIndex = cmbBatchNo.Items.Count - 1; 
            }            
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void TxtProdName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MCSprint");
                        FrmV.ShowDialog(this);
                        //CodeGen();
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

        //private void ChkManual_CheckedChanged(object sender, EventArgs e)
        //{
        //    if (ChkManual.Checked == true)
        //    {
        //        cmbBatchNo.Enabled = true;
        //        TxtMRP.Enabled = true;
        //        TxtMRP.ReadOnly = false;
        //        TxtPPC.Enabled = true;
        //        TxtFromSlNo.Enabled = true;
        //        //TxtToSlNo.Enabled = true;
        //    }
        //    else
        //    {
        //        cmbBatchNo.SelectedIndex = cmbBatchNo.Items.Count - 1;   
        //        cmbBatchNo.Enabled = false ;
        //        TxtMRP.Enabled = false ;
        //        TxtPPC.Enabled = false;
        //        TxtFromSlNo.Enabled = false;
        //        //TxtToSlNo.Enabled = false;
        //    }
        //}

        private void TxtProdName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MCSprint");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    //CodeGen();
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

        private void TxtProdCategory_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Category");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MCSprint");
                        FrmV.ShowDialog(this);
                        //CodeGen();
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

        private void TxtProdCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MCSprint");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    //CodeGen();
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

        public void Callsearch(string _strOpt)
        {
            //String StrSql;
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Category":
                    //SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct SubGroupCode,SubGroupName from Tbl_ItemSubGroup where MainGroupCode='FG'", "Category", "SubGroupCode", "SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Item":
                    //   SW.SWComSearch("select a.ProductCode,a.ProductName,b.UOM,b.Cost from  ViwWoVsInvPnd a, ViwItem b  where a.ProductCode=b.ItemCode and a.CustCode='"+ TxtCustCode.Text +"' ", "product", "a.ProductCode", "a.ProductName", this, "where", "Product Code", "Product Name ", "Desc", "b.UOM", "UOM", "b.Cost", "Cost", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct ItemCode,ItemName,UOM,Model from ViwItem Where MainGroup = 'FG' and SubGroup = '" + TxtProdCategoryCode.Text  + "'", "Item", "ItemCode", "ItemName", this, "where", "Product Code", "Product Name ", "Desc", "UOM", "UOM", "Model", "Model", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                string strPPC;
                string strMRP;
                string strBurners;
                string strStickerType;
                string strLastNo;
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "Category":
                        TxtProdCategoryCode.Text = FrmView.listvar;
                        TxtProdCategory.Text = FrmView.ListSubVar;

                        TxtProdCode.Text = string.Empty;
                        TxtProdName.Text = string.Empty;
                        TxtModel.Text = string.Empty;
                        TxtPPC.Text = string.Empty;
                        TxtMRP.Text = string.Empty;
                        TxtBurners.Text = string.Empty;  
                        break;

                    case "Item":

                        String lsPricePanelNo;
                        if (cmbState.Text == "TAMILNADU")
                        {
                            lsPricePanelNo = "W.H-C00100001/2014-2015";
                        }
                        else if (cmbState.Text == "KERALA")
                        {
                            lsPricePanelNo = "W.H-C00400001/2015-2016";
                        }
                        else
                        {
                            lsPricePanelNo = "W.H-C00400001/2015-2016";
                        }

                        TxtProdCode.Text = FrmView.listvar;
                        TxtProdName.Text = FrmView.ListSubVar;
                        TxtModel.Text = FrmView.ListSubVar2;
                        SqlConnection con = SW.SwotConnection();
                        con.Open();
                        SqlCommand cmd = new SqlCommand("Select Convert(Nvarchar,PPC) As PPC,Convert(Nvarchar,MRP) As MRP,Convert(Nvarchar,IsNull(Burners,0)) As Burners from Tbl_StickerConfig Where ItemStatus = 'A' and ItemCode = '" + TxtProdCode.Text + "'", con);
                        SqlDataReader TheReader = cmd.ExecuteReader();
                        if (TheReader.Read())
                        {
                            strPPC = TheReader.GetString(0);
                            strMRP = "0";
                            strBurners = TheReader.GetString(2);
                            TxtPPC.Text = strPPC;
                            TxtMRP.Text = strMRP;
                            TxtBurners.Text = strBurners;  
                        }
                        TheReader.Close();

                        cmd = new SqlCommand("Select Convert(Nvarchar,MRP) As MRP from Tbl_PanelPriceDt Where PanelNo = '" + lsPricePanelNo + "' and ItemCode = '" + TxtProdCode.Text + "'", con);
                        TheReader = cmd.ExecuteReader();
                        if (TheReader.Read())
                        {                            
                            strMRP = TheReader.GetString(0);
                            TxtMRP.Text = strMRP;
                        }
                        TheReader.Close();
                        
                        strStickerType = "MCS";

                        if (cmbStickerType.Text == "Master Carton Sticker")
                        {
                            strStickerType = "MCS";
                        }

                        if (cmbStickerType.Text == "Serial Number Sticker")
                        {
                            strStickerType = "SLN";
                        }
                        if (cmbStickerType.Text == "MRP Sticker")
                        {
                            strStickerType = "MRP";
                        }

                        //SqlCommand cmd1 = new SqlCommand("Select Convert(Nvarchar, IsNull(Max(Convert(Numeric,EndNo)),0) +1 )  from Tbl_StickerPrintLog Where SubGroupCode = '" + TxtProdCategoryCode.Text + "' and BatchPfx = '" + txtBatchNo.Text + "' and StickerType = '" + strStickerType + "'", con);
                        //SqlDataReader TheReader1 = cmd1.ExecuteReader();
                        //if (TheReader1.Read())
                        //{
                        //    strLastNo = TheReader1.GetString(0);                            
                        //    TxtFromSlNo.Text = strLastNo;
                        //    //TxtToSlNo.Text = Convert.ToString(Convert.ToDouble(strLastNo) + (Convert.ToDouble(TxtQuantity.Text) - 1));
                        //}
                        //TheReader1.Close();

                        con.Close();
                        break;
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                string StrGenType;
                //if (ChkManual.Checked == true)
                //{
                //    StrGenType = "Manual";
                //}
                //else
                //{
                //    StrGenType = "Auto";
                //}
                String lsReprint;
                if (chkRePrint.Checked)
                {
                    lsReprint = "Y";
                }
                else
                {
                    lsReprint = "N";
                }
                if (FlexAvilSlNo.Rows <= 1)
                {
                    MessageBox.Show("Invalid Range, There is no available serial numbers in selected range !!", "Sticker Print", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    return;
                }

                int rcount;
                String StrBatchV;
                StrBatchV = "20" + txtBatchNo.Text;
                SqlConnection conV = SW.SwotConnection();
                conV.Open();

                SqlCommand cmdV = new SqlCommand("Select Count(*) from Tbl_SlNoAllocationHd Where ItemCode = '" + TxtProdCode.Text + "' and BatchNo = '" + StrBatchV + "' and StartNo <= '" + TxtFromSlNo.Text + "' and EndNo >= '" + TxtToSlNo.Text + "'", conV);
                rcount = Convert.ToInt32(cmdV.ExecuteScalar());
                dt.Rows.Clear();
                conV.Close();

                if (rcount <= 0)
                {
                    MessageBox.Show("Invalid Range, Please check Start and End numbers!!", "Sticker Print", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    return;
                }


                StrGenType = "Auto";
                if (cmbStickerType.Text == "Master Carton Sticker")
                {
                    String StrBatch;
                    dt.Rows.Clear();
                    string str;
                    rcount = 0;
                    StrBatch = txtBatchNo.Text;
                    SqlConnection conc = SW.SwotConnection();
                    conc.Open();

                    SqlCommand cmdc = new SqlCommand("Select Count(*) from Tbl_StickerPrintLog Where isNull(Locked,'N') = 'Y' and StickerType = 'MCS' and (Convert(Numeric, StartNo) Between '" + TxtFromSlNo.Text + "' and '" + TxtToSlNo.Text + "' or Convert(Numeric, EndNo) Between '" + TxtFromSlNo.Text + "' and '" + TxtToSlNo.Text + "') and MfdPfx = 'CH1' and BatchPfx = '" + StrBatch + "' and SubGroupCode = '" + TxtProdCategoryCode.Text + "'", conc);
                    rcount = Convert.ToInt32(cmdc.ExecuteScalar());
                    dt.Rows.Clear();
                    conc.Close();

                    if (rcount > 0)
                    {
                        MessageBox.Show("Few stickers are already printed. Reprint not allowed!!", "Sticker Print", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                        return;
                    }

                    //StrBatch = (Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"));

                    //StrBatch = "1406";
                    //dt = BL.SelectMCSprint(TxtProdCategoryCode.Text, TxtProdCode.Text, TxtProdName.Text, TxtModel.Text, "CH1", StrBatch, TxtQuantity.Text, "MCS");
                    dt = BL.SelectStickerPrint(TxtProdCategoryCode.Text, TxtProdCode.Text, TxtProdName.Text, TxtModel.Text, "CH1", StrBatch, TxtQuantity.Text, TxtFromSlNo.Text, TxtToSlNo.Text, TxtPPC.Text, TxtMRP.Text, StrGenType, SWOT_MFG.MdlAuto.StrUserName, "MCS", cmbState.Text, lsReprint);
                    if (dt.Rows.Count > 0)
                    {
                        try
                        {
                            SW.SWCntrlsClear(this);
                            StrAction = "Save";
                            SW.SWFormButtonStatus(this, "Save");
                            cmbStickerType.Focus();

                            C1.Win.C1BarCode.C1QRCode barcode = new C1.Win.C1BarCode.C1QRCode();
                            //Barcode settings
                            str = "";
                            DataTable Dt1 = new DataTable();
                            SqlConnection con = SW.SwotConnection();
                            con.Open();
                            String cmd = "Select ItemCode,Replace(BarCodeString,'*','') As BarCodeString from Tbl_StickerPrintLog Where SlNoStatus = 'A'  and StickerType = 'MCS'";
                            //SqlDataReader TheReader = cmd.ExecuteReader();
                            SqlDataAdapter da = new SqlDataAdapter();
                            da = new SqlDataAdapter(cmd, con);
                            da.Fill(Dt1);

                            for (int i = 0; i < Dt1.Rows.Count; i++)
                            {
                                //Set the value to encode
                                barcode.Text = Dt1.Rows[i]["BarCodeString"].ToString();

                                byte[] imgbyte;

                                //Converting C1Barcode Image to Byte[]
                                using
                                (System.IO.MemoryStream ms = new System.IO.MemoryStream())
                                {
                                    (barcode.GetImage(System.Drawing.Imaging.ImageFormat.Png)).Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
                                    imgbyte = ms.ToArray();
                                }

                                SqlCommand cmd1 = new SqlCommand("Update Tbl_StickerPrintLog Set BarCodeImage = @Image Where SlNoStatus = 'A' and StickerType = 'MCS' and Replace(BarCodeString,'*','') = '" + Dt1.Rows[i]["BarCodeString"].ToString() + "'", con);
                                cmd1.Parameters.Add("@Image", SqlDbType.Image).Value = imgbyte;
                                cmd1.ExecuteNonQuery();

                                //cmd1.Parameters.Add("@Image", imgbyte);
                                ////Generate the barcode image and store it into the Barcode Column
                                //row.Barcode = imgbyte;
                            }

                            con.Close();


                            String strFormula = "";
                            //strFormula = ("({Tbl_MCSprint.SlNoStatus} = '") + TxtEmployeeCode.Text + "')";
                            strFormula = "{Tbl_StickerPrintLog.SlNoStatus}='A' and {Tbl_StickerPrintLog.StickerType}='MCS'";
                            //strFormula = strFormula + " and ({Tbl_EmployeeIncomeTaxHt.AccountingYear}='" + MdlAuto.StrAccYear + "')";
                            FrmRptView frmreport1 = new FrmRptView("Reports\\MCSprint.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Sticker Configuration not found for Selected Product!!", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    }

                }

                if (cmbStickerType.Text == "MRP Sticker")
                {
                    String StrBatch;
                    dt.Rows.Clear();
                    StrBatch = txtBatchNo.Text;

                    rcount = 0;
                    StrBatch = txtBatchNo.Text;
                    SqlConnection conc = SW.SwotConnection();
                    conc.Open();

                    SqlCommand cmdc = new SqlCommand("Select Count(*) from Tbl_StickerPrintLog Where isNull(Locked,'N') = 'Y' and StickerType = 'MRP' and (Convert(Numeric, StartNo) Between '" + TxtFromSlNo.Text + "' and '" + TxtToSlNo.Text + "' or Convert(Numeric, EndNo) Between '" + TxtFromSlNo.Text + "' and '" + TxtToSlNo.Text + "') and MfdPfx = 'CH1' and BatchPfx = '" + StrBatch + "' and SubGroupCode = '" + TxtProdCategoryCode.Text + "'", conc);
                    rcount = Convert.ToInt32(cmdc.ExecuteScalar());
                    dt.Rows.Clear();
                    conc.Close();

                    if (rcount > 0)
                    {
                        MessageBox.Show("Few stickers are already printed. Reprint not allowed!!", "Sticker Print", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                        return;
                    }


                    //StrBatch = (Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"));
                    //StrBatch = "1406";
                    //dt = BL.SelectMCSprint(TxtProdCategoryCode.Text, TxtProdCode.Text, TxtProdName.Text, TxtModel.Text, "CH1", StrBatch, TxtQuantity.Text, "MRP");
                    dt = BL.SelectStickerPrint(TxtProdCategoryCode.Text, TxtProdCode.Text, TxtProdName.Text, TxtModel.Text, "CH1", StrBatch, TxtQuantity.Text, TxtFromSlNo.Text, TxtToSlNo.Text, TxtPPC.Text, TxtMRP.Text, StrGenType, SWOT_MFG.MdlAuto.StrUserName, "MRP", cmbState.Text, lsReprint);
                    if (dt.Rows.Count > 0)
                    {

                        try
                        {
                            C1.Win.C1BarCode.C1QRCode barcode = new C1.Win.C1BarCode.C1QRCode();
                            //Barcode settings
                            string str;
                            DataTable Dt1 = new DataTable();
                            SqlConnection con = SW.SwotConnection();
                            con.Open();
                            String cmd = "Select ItemCode,Replace(BarCodeString,'*','') As BarCodeString from Tbl_StickerPrintLog Where SlNoStatus = 'A'  and StickerType = 'MRP'";
                            //SqlDataReader TheReader = cmd.ExecuteReader();
                            SqlDataAdapter da = new SqlDataAdapter();
                            da = new SqlDataAdapter(cmd, con);
                            da.Fill(Dt1);

                            for (int i = 0; i < Dt1.Rows.Count; i++)
                            {
                                //Set the value to encode
                                barcode.Text = Dt1.Rows[i]["ItemCode"].ToString() + Dt1.Rows[i]["BarCodeString"].ToString();

                                byte[] imgbyte;

                                //Converting C1Barcode Image to Byte[]
                                using
                                (System.IO.MemoryStream ms = new System.IO.MemoryStream())
                                {
                                    (barcode.GetImage(System.Drawing.Imaging.ImageFormat.Png)).Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
                                    imgbyte = ms.ToArray();
                                }

                                SqlCommand cmd1 = new SqlCommand("Update Tbl_StickerPrintLog Set BarCodeImage = @Image Where SlNoStatus = 'A' and StickerType = 'MRP' and Replace(BarCodeString,'*','') = '" + Dt1.Rows[i]["BarCodeString"].ToString() + "'", con);
                                cmd1.Parameters.Add("@Image", SqlDbType.Image).Value = imgbyte;
                                cmd1.ExecuteNonQuery();

                                //cmd1.Parameters.Add("@Image", imgbyte);
                                ////Generate the barcode image and store it into the Barcode Column
                                //row.Barcode = imgbyte;
                            }

                            con.Close();

                            String strFormula = "";
                            //strFormula = ("({Tbl_MCSprint.SlNoStatus} = '") + TxtEmployeeCode.Text + "')";
                            strFormula = "{Tbl_StickerPrintLog.SlNoStatus}='A'  and {Tbl_StickerPrintLog.StickerType}='MRP'";
                            //strFormula = strFormula + " and ({Tbl_EmployeeIncomeTaxHt.AccountingYear}='" + MdlAuto.StrAccYear + "')";
                            if (TxtProdCategory.Text == "WET GRINDER")
                            {
                                //FrmRptView frmreport1 = new FrmRptView("Reports\\MRPStickerTTG_Sample.rpt", strFormula, "Bt", "", "", 0, "");
                                FrmRptView frmreport1 = new FrmRptView("Reports\\MRPStickerTTG.rpt", strFormula, "Bt", "", "", 0, "");
                                frmreport1.Show();
                            }
                            else
                            {
                                FrmRptView frmreport1 = new FrmRptView("Reports\\MRPSticker.rpt", strFormula, "Bt", "", "", 0, "");
                                frmreport1.Show();
                            }
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Sticker Configuration not found for Selected Product!!", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    }
                }

                if (cmbStickerType.Text == "Serial Number Sticker")
                {
                    String StrBatch;
                    dt.Rows.Clear();
                    StrBatch = txtBatchNo.Text;

                    rcount = 0;
                    StrBatch = txtBatchNo.Text;
                    SqlConnection conc = SW.SwotConnection();
                    conc.Open();

                    SqlCommand cmdc = new SqlCommand("Select Count(*) from Tbl_StickerPrintLog Where isNull(Locked,'N') = 'Y' and StickerType = 'SLN' and (Convert(Numeric, StartNo) Between '" + TxtFromSlNo.Text + "' and '" + TxtToSlNo.Text + "' or Convert(Numeric, EndNo) Between '" + TxtFromSlNo.Text + "' and '" + TxtToSlNo.Text + "') and MfdPfx = 'CH1' and BatchPfx = '" + StrBatch + "' and SubGroupCode = '" + TxtProdCategoryCode.Text + "'", conc);
                    rcount = Convert.ToInt32(cmdc.ExecuteScalar());
                    dt.Rows.Clear();
                    conc.Close();

                    if (rcount > 0)
                    {
                        MessageBox.Show("Few stickers are already printed. Reprint not allowed!!", "Sticker Print", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                        return;
                    }

                    //StrBatch = (Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"));
                    //StrBatch = "1406";
                    //dt = BL.SelectMCSprint(TxtProdCategoryCode.Text, TxtProdCode.Text, TxtProdName.Text, TxtModel.Text, "CH1", StrBatch, TxtQuantity.Text, "SLN");
                    dt = BL.SelectStickerPrint(TxtProdCategoryCode.Text, TxtProdCode.Text, TxtProdName.Text, TxtModel.Text, "CH1", StrBatch, TxtQuantity.Text, TxtFromSlNo.Text, TxtToSlNo.Text, TxtPPC.Text, TxtMRP.Text, StrGenType, SWOT_MFG.MdlAuto.StrUserName, "SLN", cmbState.Text, lsReprint);
                    if (dt.Rows.Count > 0)
                    {

                        String strFormula = "";
                        //strFormula = ("({Tbl_MCSprint.SlNoStatus} = '") + TxtEmployeeCode.Text + "')";
                        strFormula = "{Tbl_StickerPrintLog.SlNoStatus}='A'  and {Tbl_StickerPrintLog.StickerType}='SLN'";
                        //strFormula = strFormula + " and ({Tbl_EmployeeIncomeTaxHt.AccountingYear}='" + MdlAuto.StrAccYear + "')";

                        if (TxtProdCategory.Text == "GAS STOVE")
                        {
                            if (TxtBurners.Text == "2")
                            {
                                if (TxtProdCode.Text == "FG-GS0001-AC" || TxtProdCode.Text == "FG-GS0017-AB")
                                {
                                    FrmRptView frmreport1 = new FrmRptView("Reports\\SlNoGS2BISI.rpt", strFormula, "Bt", "", "", 0, "");
                                    frmreport1.Show();
                                }
                                else
                                {
                                    FrmRptView frmreport1 = new FrmRptView("Reports\\SlNoGS2B.rpt", strFormula, "Bt", "", "", 0, "");
                                    frmreport1.Show();
                                }
                            }
                            else if (TxtBurners.Text == "3")
                            {
                                FrmRptView frmreport1 = new FrmRptView("Reports\\SlNoGS3B.rpt", strFormula, "Bt", "", "", 0, "");
                                frmreport1.Show();
                            }
                            else if (TxtBurners.Text == "4")
                            {
                                FrmRptView frmreport1 = new FrmRptView("Reports\\SlNoGS4B.rpt", strFormula, "Bt", "", "", 0, "");
                                frmreport1.Show();
                            }
                        }
                        else if (TxtProdCategory.Text == "WET GRINDER")
                        {
                            if (TxtProdCode.Text == "FG-WG0003-AA" || TxtProdCode.Text == "FG-WG0005-AA" || TxtProdCode.Text == "FG-WG0006-AA")
                            {
                                FrmRptView frmreport1 = new FrmRptView("Reports\\SlNoTTG_110V.rpt", strFormula, "Bt", "", "", 0, "");
                                frmreport1.Show();
                            }
                            else
                            {
                                FrmRptView frmreport1 = new FrmRptView("Reports\\SlNoTTG.rpt", strFormula, "Bt", "", "", 0, "");
                                frmreport1.Show();
                            }
                            //System.Drawing.Printing.PrinterSettings printersettings = new System.Drawing.Printing.PrinterSettings();
                            //printersettings.PrinterName = "ZDesigner ZT230-200dpi ZPL";



                            //if (TxtBurners.Text == "2")
                            //{
                            //    FrmRptView frmreport1 = new FrmRptView("Reports\\SlNoGS2B.rpt", strFormula, "Bt", "", "", 0, "");
                            //    frmreport1.Show();
                            //}
                            //else if (TxtBurners.Text == "3")
                            //{
                            //    FrmRptView frmreport1 = new FrmRptView("Reports\\SlNoGS3B.rpt", strFormula, "Bt", "", "", 0, "");
                            //    frmreport1.Show();
                            //}
                            //else if (TxtBurners.Text == "4")
                            //{
                            //    FrmRptView frmreport1 = new FrmRptView("Reports\\SlNoGS4B.rpt", strFormula, "Bt", "", "", 0, "");
                            //    frmreport1.Show();
                            //}
                        }
                        else
                        {
                            //FrmRptView frmreport1 = new FrmRptView("Reports\\MRPSticker.rpt", strFormula, "Bt", "", "", 0, "");
                            //frmreport1.Show();
                            MessageBox.Show("Sticker Configuration not found for Selected Product!!", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Stickers Not Gererated!!", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtProdCategory.Focus();                                         
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void frmMCSprint_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
                this.BtnCancel.Text = "&Cancel";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void frmMCSprint_Activated(object sender, EventArgs e)
        {
            try
            {
                
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
                BtnCancel.Text = "&Cancel";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void TxtQuantity_TextChanged(object sender, EventArgs e)
        //{
        //    CalcQuantity();
        //}
        
        private void TxtFromSlNo_TextChanged(object sender, EventArgs e)
        {
            CalcQuantity();
        }

        private void TxtToSlNo_TextChanged(object sender, EventArgs e)
        {
            CalcQuantity();
        }

        private void CalcQuantity()
        {
            try
            {
                double ldFromNo;
                double ldToNo;

                if (TxtFromSlNo.Text != "")
                {
                    try
                    {
                        ldFromNo = Convert.ToDouble(TxtFromSlNo.Text);
                        ldToNo = Convert.ToDouble(TxtToSlNo.Text);
                    }
                    catch (Exception ex)
                    {
                        ldFromNo = 0;
                        ldToNo = 0;
                    }
                }
                else
                {
                    ldFromNo = 0;
                    ldToNo = 0;
                }

                TxtQuantity.Text = Convert.ToString((ldToNo - ldFromNo) + 1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void TxtBurners_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar)
       && !char.IsDigit(e.KeyChar)
       && e.KeyChar != '.')
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if (e.KeyChar == '.'
                && (sender as TextBox).Text.IndexOf('.') > -1)
            {
                e.Handled = true;
            }
        }

        private void TxtMRP_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar)
       && !char.IsDigit(e.KeyChar)
       && e.KeyChar != '.')
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if (e.KeyChar == '.'
                && (sender as TextBox).Text.IndexOf('.') > -1)
            {
                e.Handled = true;
            }
        }

        private void TxtQuantity_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar)
       && !char.IsDigit(e.KeyChar)
       && e.KeyChar != '.')
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if (e.KeyChar == '.'
                && (sender as TextBox).Text.IndexOf('.') > -1)
            {
                e.Handled = true;
            }
        }

        private void TxtFromSlNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar)
       && !char.IsDigit(e.KeyChar)
       && e.KeyChar != '.')
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if (e.KeyChar == '.'
                && (sender as TextBox).Text.IndexOf('.') > -1)
            {
                e.Handled = true;
            }
        }

        private void btnCheck_Click(object sender, EventArgs e)
        {
            lpLoadSlNo();
        }

        private void lpLoadSlNo()
        {
            try
            {
                DataTable Dt = new DataTable();
                SqlConnection con = SW.SwotConnection();
                con.Open();
                String BatchPfx = "20" + txtBatchNo.Text; 
                String cmd = "Select IncNo, AllocationNo,AllocationDate,JobCardNo,JobCardDate,StartNo,EndNo,AllocationQty from Tbl_SlNoAllocationHd Where ItemCode = '" + TxtProdCode.Text + "' and BatchNo = '" + BatchPfx + "' Order By IncNo";
                //SqlDataReader TheReader = cmd.ExecuteReader();
                SqlDataAdapter da = new SqlDataAdapter();
                da = new SqlDataAdapter(cmd, con);
                da.Fill(Dt);
                if (Dt.Rows.Count > 0)
                {
                    BtnSubmit.Enabled = true;
                    FlexAvilSlNo.Rows = 1;
                    FlexAvilSlNo.FixedRows = 1;
                    FlexAvilSlNo.Cols = 7;
                    FlexAvilSlNo[0, 0] = "Allocation No.";
                    FlexAvilSlNo[0, 1] = "Date";
                    FlexAvilSlNo[0, 2] = "Job Card No";
                    FlexAvilSlNo[0, 3] = "Date";
                    FlexAvilSlNo[0, 4] = "Start No.";
                    FlexAvilSlNo[0, 5] = "End No.";
                    FlexAvilSlNo[0, 6] = "Qty.";
                    FlexAvilSlNo.set_ColWidth(0, 180);
                    FlexAvilSlNo.set_ColWidth(1, 80);
                    FlexAvilSlNo.set_ColWidth(2, 230);
                    FlexAvilSlNo.set_ColWidth(3, 80);
                    FlexAvilSlNo.set_ColWidth(4, 60);
                    FlexAvilSlNo.set_ColWidth(5, 60);
                    FlexAvilSlNo.set_ColWidth(6, 60);
                    FlexAvilSlNo.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FlexAvilSlNo.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    FlexAvilSlNo.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, FlexAvilSlNo.Cols - 1, true);
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        FlexAvilSlNo.Rows = FlexAvilSlNo.Rows + 1;
                        FlexAvilSlNo[FlexAvilSlNo.Rows - 1, 0] = Dt.Rows[i]["AllocationNo"].ToString();
                        FlexAvilSlNo[FlexAvilSlNo.Rows - 1, 1] = Convert.ToDateTime(Dt.Rows[i]["AllocationDate"]).ToString("dd-MM-yyyy");
                        FlexAvilSlNo[FlexAvilSlNo.Rows - 1, 2] = Dt.Rows[i]["JobCardNo"].ToString();
                        FlexAvilSlNo[FlexAvilSlNo.Rows - 1, 3] = Convert.ToDateTime(Dt.Rows[i]["JobCardDate"]).ToString("dd-MM-yyyy");
                        FlexAvilSlNo[FlexAvilSlNo.Rows - 1, 4] = Dt.Rows[i]["StartNo"].ToString();
                        FlexAvilSlNo[FlexAvilSlNo.Rows - 1, 5] = Dt.Rows[i]["EndNo"].ToString();
                        FlexAvilSlNo[FlexAvilSlNo.Rows - 1, 6] = Dt.Rows[i]["AllocationQty"].ToString();
                    }
                }
                else
                {
                    BtnSubmit.Enabled = false;
                    MessageBox.Show("There is no serial number(s) alloted in the selected batch and model!!", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);      
                }

            }
            catch (Exception ex)
            {
 
            }
        }

        private void cmbState_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtProdCategory.Text = String.Empty;
            TxtProdCategoryCode.Text = String.Empty;
            TxtProdName.Text = String.Empty;
            TxtProdCode.Text = String.Empty;
        }

        private void FlexAvilSlNo_RowColChange(object sender, EventArgs e)
        {
            try
            {
                TxtFromSlNo.Text = Convert.ToString(FlexAvilSlNo[FlexAvilSlNo.Row, 4]);
                TxtToSlNo.Text = Convert.ToString(FlexAvilSlNo[FlexAvilSlNo.Row, 5]);
                TxtQuantity.Text = Convert.ToString(FlexAvilSlNo[FlexAvilSlNo.Row, 6]);
            }
            catch (Exception ex)
            {
 
            }
        }

 
    
        //private void cmbStickerType_SelectedIndexChanged(object sender, EventArgs e)
        //{
           
        //    if (cmbStickerType.Text == "MRP Sticker")
        //    {
        //        //lblMRP.Enabled = true;
        //        TxtMRP.Enabled = true; 
        //    }
        //    else
        //    {
        //        //lblMRP.Enabled = false;
        //        TxtMRP.Enabled = false; 
        //    }
        //}

        //private void TxtProdCategory_Leave(object sender, EventArgs e)
        //{
        //    if (cmbStickerType.Text == "Serial Number Sticker")
        //    {
        //        if (TxtProdCategory.Text == "GAS STOVE")
        //        {
        //            //lblBurners.Enabled = true;
        //            TxtBurners.Enabled = true;
        //        }
        //        else
        //        {
        //            //lblBurners.Enabled = false;
        //            TxtBurners.Enabled = false;
        //        }
        //    }
        //    else
        //    {
        //        //lblBurners.Enabled = false;
        //        TxtBurners.Enabled = false;
        //    }
        //}
        
    }
}
