using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Reflection;
using System.Resources;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Net;
using System.Diagnostics;
namespace SWOT_MFG
{
    public partial class FrmFlashReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc, ErrorResult;
        SqlConnection con;
        SqlCommand cmd;
        DataTable DtAllocate = new DataTable();
        DataTable DtInsert = new DataTable();
        int IntIncNo;
        DataTable Dt2;
        DataTable dt = new DataTable();

        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        public FrmFlashReport()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
           
        }

        private void FrmFlashReport_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SetFunctionalrights("Quality", "Flash Report");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtInspection.Focus();
            GrdSupplier.Rows.Count = 1;
            GrdSupplier.Rows.Count = 2;
            //CodeGen();
            //FillGrid();
            txtPrepared.Text = MdlAuto.StrUserName;
            SW.SWRowHeaderNocomp(GrdFlash);
            cmbtype.SelectedIndex = -1;
        }
        
   
 
        
        private void CodeGen()
        {
            try
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_FlashSuppRptHd", "IncNo", "", "TypeN", cmbtype.Text, "");
                if (cmbtype.Text == "Supplier")
                {
                    TxtFlashNo.Text = "FLS" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
                }
                else if (cmbtype.Text == "SubContractor")
                {
                    TxtFlashNo.Text = "FLSC" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
                }
                else if (cmbtype.Text == "Customer")
                {
                    TxtFlashNo.Text = "FLC" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
                }
                TxtAccyear.Text = MdlAuto.StrAccYear;
                txtFD.Text = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                txtLcode.Focus();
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
           try
            {
                //GrdSupplier.Rows.Count = 1;
                //GrdSupplier.Rows.Count = 2;
                DataTable dt = new DataTable();
                dt = BL.SelectFlash("FillGrid", "", "", "", "", "", Cmbxtyp.Text, CurrentPageIndex.ToString(), CmbPageSize.Text);
                if (dt.Rows.Count > 0)
                {
                    GrdSupplier.DataSource = dt;
                    SW.SWRowHeaderNocomp(GrdSupplier);
                }
                else
                {
                    GrdSupplier.DataSource = dt;
                    GrdSupplier.Refresh();
                }

                    //for (int i = 0; i < dt.Rows.Count; i++)
                    //{
                    //    GrdSupplier.Rows.Add();
                    //    GrdSupplier[i + 1, 2] = dt.Rows[i]["FlashNo"].ToString();
                    //    GrdSupplier[i + 1, 3] = dt.Rows[i]["InspNo"].ToString();
                    //    GrdSupplier[i + 1, 4] = dt.Rows[i]["GRNNo"].ToString();
                    //}
                

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }


            //if (Cmbxtyp.Text == "Supplier")
            //{
                
            //}
            //else if (Cmbxtyp.Text == "SubContractor")
            //{
            //    try
            //    {
            //        DataTable DT = new DataTable();
            //        DT = BL.FlashRBTDelete("Fill", "", "", "", MdlAuto.StrAccYear, Cmbxtyp.Text, TxtInspection.Text);
                   
            //        if (DT.Rows.Count > 0)
            //        {
            //            GrdSupplier.Rows.Count = 1;
            //            for (int i = 0; i < DT.Rows.Count; i++)
            //            {
            //                GrdSupplier.Rows.Add();
            //                GrdSupplier[i + 1, 2] = DT.Rows[i]["FlashNo"].ToString();
            //                GrdSupplier[i + 1, 3] = DT.Rows[i]["InspNo"].ToString();
            //                GrdSupplier[i + 1, 4] = DT.Rows[i]["GRNNo"].ToString();
            //            }
            //        }

            //    }
            //    catch (Exception ex)
            //    {
            //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}


            //else if (Cmbxtyp.Text == "Customer")
            //{
            //    try
            //    {
            //        DataTable DT = new DataTable();
            //        DT = BL.FlashRBTDelete("Fill", "", "", "", MdlAuto.StrAccYear, Cmbxtyp.Text, TxtInspection.Text);

            //        if (DT.Rows.Count > 0)
            //        {
            //            GrdSupplier.Rows.Count = 1;
            //            for (int i = 0; i < DT.Rows.Count; i++)
            //            {
            //                GrdSupplier.Rows.Add();
            //                GrdSupplier[i + 1, 2] = DT.Rows[i]["FlashNo"].ToString();
            //                GrdSupplier[i + 1, 3] = DT.Rows[i]["InspNo"].ToString();
            //                GrdSupplier[i + 1, 4] = DT.Rows[i]["GRNNo"].ToString();
            //            }
            //        }

            //    }
            //    catch (Exception ex)
            //    {
            //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}
            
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
                if (txtLcode.Text == "")
                {
                    MessageBox.Show("LocationCode should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtLcode.Focus();
                    return;
                }
                if (TxtInspection.Text == "")
                {
                    MessageBox.Show("InspectionNo should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtInspection.Focus();
                    return;
                }
                if (txtApproved.Text == "")
                {
                    MessageBox.Show("Approved By should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtApproved.Focus();
                    return;
                }
                if (txtPrepared.Text == "")
                {
                    MessageBox.Show("Prepared By should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtPrepared.Focus();
                    return;
                }
                if (TxtGrnNo.Text == "")
                {
                    MessageBox.Show("GrnNo should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtGrnNo.Focus();
                    return;
                }
                if (TxtSuppliercode.Text == "")
                {
                    MessageBox.Show("Suppliercode should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtSuppliercode.Focus();
                    return;
                }
                if (TxtProduct.Text == "")
                {
                    MessageBox.Show("ProductCode should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtProduct.Focus();
                    return;
                }
                if (txtFD.Text == "")
                {
                    MessageBox.Show("FlashDate should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtInspection.Focus();
                    return;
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

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String StrFlagtype = "";
                if (StrAction == "Save")
                {
                    StrFlagtype = "Insert";
                    InsertTable(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
                    InsertTable(StrFlagtype);
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            //}
            //else if (cmbtype.Text == "SubContractor")
            //{
            //    try
            //    {

            //        String StrFlagtype = "";
            //        if (StrAction == "Save")
            //        {
            //            StrFlagtype = "Insert";
            //            InsertTable(StrFlagtype);
            //        }
            //        else if (StrAction == "Update")
            //        {
            //            StrFlagtype = "Update";
            //            InsertTable(StrFlagtype);
            //        }

            //    }
            //    catch (Exception ex)
            //    {
            //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}


            //else if (cmbtype.Text == "Customer")
            //{
            //    try
            //    {

            //        String StrFlagtype = "";
            //        if (StrAction == "Save")
            //        {
            //            StrFlagtype = "Insert";
            //            InsertTable(StrFlagtype);
            //        }
            //        else if (StrAction == "Update")
            //        {
            //            StrFlagtype = "Update";
            //            InsertTable(StrFlagtype);
            //        }

            //    }
            //    catch (Exception ex)
            //    {
            //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}


        }
        private void InsertTable(String Flagtype)
        {
            try
            {
                string com;
                DataTable DtData = new DataTable();
                if (StrAction == "Save")
                {
                    CodeGen();
                     com = txtLcode.Text + TxtFlashNo.Text + "/" + TxtAccyear.Text;
                }
                else
                {
                     com = TxtFlashNo.Text;
                }
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("FlashNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("Problemdefectseen", typeof(string)));
                DtData.Columns.Add(new DataColumn("OCC", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
                for (int i = 0; i < GrdFlash.Rows.Count - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["FlashNo"] = Convert.ToString(com);
                    DRow["Problemdefectseen"] = Convert.ToString(GrdFlash[i + 1, 1]);
                    DRow["OCC"] = Convert.ToString(GrdFlash[i + 1, 2]);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                String sChknp;
                if (Chknp.Checked == true)
                {
                    sChknp = "1";
                }
                else
                {
                    sChknp = "0";
                }
                string schkrp;
                if (chkrp.Checked == true)
                {
                    schkrp = "1";
                }
                else
                {
                    schkrp = "0";
                }
                String schkrai;
                if (chkrai.Checked == true)
                {
                    schkrai = "1";
                }
                else
                {
                    schkrai = "0";
                }
                String schksend;
                if (chksend.Checked == true)
                {
                    schksend = "1";
                }
                else
                {
                    schksend = "0";
                }
                string scheckBox1;
                if (checkBox1.Checked == true)
                {
                    scheckBox1 = "1";
                }
                else
                {
                    scheckBox1 = "0";
                }
                string schckAconcession;
                if (chckAconcession.Checked == true)
                {
                    schckAconcession = "1";
                }
                else
                {
                    schckAconcession = "0";
                }
                String SChckRA;
                if (ChckRA.Checked == true)
                {
                    SChckRA = "1";
                }
                else
                {
                    SChckRA = "0";
                }
                String sChckrs;
                if (Chckrs.Checked == true)
                {
                    sChckrs = "1";
                }
                else
                {
                    sChckrs = "0";
                }


                DtInsert = BL.SupplierFlash(com.ToString(), txtFD.Text, txtLcode.Text, txtLocationName.Text, TxtInspection.Text, Txtid.Text, TxtAccyear.Text, TxtGrnNo.Text, TxtGd.Text, TxtSuppliercode.Text, TxtSupplierName.Text, TxtProduct.Text, Txtproductname.Text, txtDC.Text, TxtDCdt.Text, txtgroup.Text, txtUom.Text, txtRejQty.Text, TxtSample.Text, txtPrepared.Text, txtApproved.Text, textBox1.Text, sChknp, schkrp, schkrai, schksend, scheckBox1, schckAconcession, SChckRA, sChckrs,
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Flagtype, IntIncNo.ToString(),
                DtAllocate, cmbtype.Text, TxtRewrk.Text, txtinsQty.Text, txtAcpQty.Text, txtCondQty.Text, txtreturn.Text,CmbEscalation.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Flash No" + " " + Convert.ToString(TxtFlashNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


                    SW.SWFormButtonStatus(this, StrAction);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtFlashNo.ReadOnly = true;
                    DtData.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    GrdFlash.Rows.Count = 1;
                    GrdFlash.Rows.Count = 2;
                    txtPrepared.Text = MdlAuto.StrUserName;
                    cmbtype.SelectedIndex = -1;
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

            //if (cmbtype.Text == "Supplier")
            //{
          
        //    }
        //    else if (cmbtype.Text == "SubContractor")
        //    {
        //        try
        //        {
        //            //if (StrAction == "Save")
        //            //{
        //            //    CodeGen();
        //            //}
        //            DataRow DRow = null;
        //            DataTable Dt2 = new DataTable();

        //            DataTable DtInsert = new DataTable();
        //            DataTable DtData = new DataTable();
        //            DataTable DtAllocate = new DataTable();
        //            DtAllocate.Rows.Clear();
        //            string com = txtLcode.Text + TxtFlashNo.Text + "/" + TxtAccyear.Text;
        //            DtData.Columns.Add(new DataColumn("Problemdefectseen", typeof(String)));
        //            DtData.Columns.Add(new DataColumn("OCC", typeof(String)));
        //            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
        //            for (int i = 0; i < GrdFlash.Rows.Count - 1; i++)
        //            {
        //                DRow = DtData.NewRow();
        //                DRow["Problemdefectseen"] = Convert.ToString(GrdFlash[i + 1, 1]);
        //                DRow["OCC"] = Convert.ToString(GrdFlash[i + 1, 1]);
        //                DRow["SINO"] = Convert.ToInt32(i + 1);
        //                DtData.Rows.Add(DRow);
        //                DtAllocate = DtData;
        //            }

        //            String sChknp;
        //            if (Chknp.Checked == true)
        //            {
        //                sChknp = "1";
        //            }
        //            else
        //            {
        //                sChknp = "0";
        //            }
        //            string schkrp;
        //            if (chkrp.Checked == true)
        //            {
        //                schkrp = "1";
        //            }
        //            else
        //            {
        //                schkrp = "0";
        //            }
        //            String schkrai;
        //            if (chkrai.Checked == true)
        //            {
        //                schkrai = "1";
        //            }
        //            else
        //            {
        //                schkrai = "0";
        //            }
        //            String schksend;
        //            if (chksend.Checked == true)
        //            {
        //                schksend = "1";
        //            }
        //            else
        //            {
        //                schksend = "0";
        //            }
        //            string scheckBox1;
        //            if (checkBox1.Checked == true)
        //            {
        //                scheckBox1 = "1";
        //            }
        //            else
        //            {
        //                scheckBox1 = "0";
        //            }
        //            string schckAconcession;
        //            if (chckAconcession.Checked == true)
        //            {
        //                schckAconcession = "1";
        //            }
        //            else
        //            {
        //                schckAconcession = "0";
        //            }
        //            String SChckRA;
        //            if (ChckRA.Checked == true)
        //            {
        //                SChckRA = "1";
        //            }
        //            else
        //            {
        //                SChckRA = "0";
        //            }
        //            String sChckrs;
        //            if (Chckrs.Checked == true)
        //            {
        //                sChckrs = "1";
        //            }
        //            else
        //            {
        //                sChckrs = "0";
        //            }




        //                DtInsert = BL.GetFlashRbt(com.ToString(), txtFD.Text, txtLcode.Text, txtLocationName.Text, TxtInspection.Text, Txtid.Text, SWOT_MFG.MdlAuto.StrAccYear, IntIncNo.ToString(), TxtGrnNo.Text, TxtGd.Text, TxtSuppliercode.Text,
        //                TxtSupplierName.Text, txtgroup.Text, TxtProduct.Text, Txtproductname.Text, txtUom.Text, txtRejQty.Text, TxtRewrk.Text, TxtSample.Text, txtPrepared.Text, txtApproved.Text, sChknp, schkrp, schkrai, schksend, scheckBox1, schckAconcession, SChckRA, sChckrs,
        //                textBox1.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), txtDC.Text, TxtDCdt.Text, Flagtype, DtAllocate, cmbtype.Text);
  
                    
        //            ErrorResult = BL.checkErrorinDatatable(DtInsert);
        //            if (ErrorResult == "No Error")
        //            {
        //                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

        //                SW.SetFunctionalrights("Quality", "Flash Report");
        //                SW.SWFormButtonStatus(this, StrAction);
        //                StrAction = "Save";
        //                BtnSubmit.Text = "&Submit";
        //                TxtFlashNo.ReadOnly = true;
        //                DtData.Rows.Clear();
        //                //CodeGen();
        //                GrdFlash.Clear();
        //                SW.SWCntrlsClear(this);
        //            }
        //            else
        //            {
        //                MessageBox.Show("Error Result :" + ErrorResult.ToString());
        //            }
        //        }
        //        catch (Exception Ex)
        //        {
        //            MessageBox.Show(Ex.Message.ToString());
        //        }                        
        //    }


        //    else if (cmbtype.Text == "Customer")
        //    {
        //        try
        //        {
        //            //if (StrAction == "Save")
        //            //{
        //            //    CodeGen();
        //            //}
        //            DataRow DRow = null;
        //            DataTable Dt2 = new DataTable();

        //            DataTable DtInsert = new DataTable();
        //            DataTable DtData = new DataTable();
        //            DataTable DtAllocate = new DataTable();
        //            DtAllocate.Rows.Clear();
        //            string com = txtLcode.Text + TxtFlashNo.Text + "/" + TxtAccyear.Text;
        //            DtData.Columns.Add(new DataColumn("Problemdefectseen", typeof(String)));
        //            DtData.Columns.Add(new DataColumn("OCC", typeof(String)));
        //            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
        //            for (int i = 0; i < GrdFlash.Rows.Count - 1; i++)
        //            {
        //                DRow = DtData.NewRow();
        //                DRow["Problemdefectseen"] = Convert.ToString(GrdFlash[i + 1, 1]);
        //                DRow["OCC"] = Convert.ToString(GrdFlash[i + 1, 1]);
        //                DRow["SINO"] = Convert.ToInt32(i + 1);
        //                DtData.Rows.Add(DRow);
        //                DtAllocate = DtData;
        //            }

        //            String sChknp;
        //            if (Chknp.Checked == true)
        //            {
        //                sChknp = "1";
        //            }
        //            else
        //            {
        //                sChknp = "0";
        //            }
        //            string schkrp;
        //            if (chkrp.Checked == true)
        //            {
        //                schkrp = "1";
        //            }
        //            else
        //            {
        //                schkrp = "0";
        //            }
        //            String schkrai;
        //            if (chkrai.Checked == true)
        //            {
        //                schkrai = "1";
        //            }
        //            else
        //            {
        //                schkrai = "0";
        //            }
        //            String schksend;
        //            if (chksend.Checked == true)
        //            {
        //                schksend = "1";
        //            }
        //            else
        //            {
        //                schksend = "0";
        //            }
        //            string scheckBox1;
        //            if (checkBox1.Checked == true)
        //            {
        //                scheckBox1 = "1";
        //            }
        //            else
        //            {
        //                scheckBox1 = "0";
        //            }
        //            string schckAconcession;
        //            if (chckAconcession.Checked == true)
        //            {
        //                schckAconcession = "1";
        //            }
        //            else
        //            {
        //                schckAconcession = "0";
        //            }
        //            String SChckRA;
        //            if (ChckRA.Checked == true)
        //            {
        //                SChckRA = "1";
        //            }
        //            else
        //            {
        //                SChckRA = "0";
        //            }
        //            String sChckrs;
        //            if (Chckrs.Checked == true)
        //            {
        //                sChckrs = "1";
        //            }
        //            else
        //            {
        //                sChckrs = "0";
        //            }



        //              DtInsert = BL.GetFlashRbt(com.ToString(), txtFD.Text, txtLcode.Text, txtLocationName.Text, TxtInspection.Text, Txtid.Text, SWOT_MFG.MdlAuto.StrAccYear, IntIncNo.ToString(), TxtGrnNo.Text, TxtGd.Text, TxtSuppliercode.Text,
        //              TxtSupplierName.Text, txtgroup.Text, TxtProduct.Text, Txtproductname.Text, txtUom.Text, txtRejQty.Text, TxtRewrk.Text, TxtSample.Text, txtPrepared.Text, txtApproved.Text, sChknp, schkrp, schkrai, schksend, scheckBox1, schckAconcession, SChckRA, sChckrs,
        //              textBox1.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), txtDC.Text, TxtDCdt.Text, Flagtype, DtAllocate, cmbtype.Text);
  

        //            ErrorResult = BL.checkErrorinDatatable(DtInsert);
        //            if (ErrorResult == "No Error")
        //            {
        //                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

        //                SW.SetFunctionalrights("Quality", "Flash Report");
        //                SW.SWFormButtonStatus(this, StrAction);
        //                StrAction = "Save";
        //                BtnSubmit.Text = "&Submit";
        //                TxtFlashNo.ReadOnly = true;
        //                DtData.Rows.Clear();
        //                //CodeGen();
        //                GrdFlash.Clear();
        //                SW.SWCntrlsClear(this);
        //            }
        //            else
        //            {
        //                MessageBox.Show("Error Result :" + ErrorResult.ToString());
        //            }
        //        }
        //        catch (Exception Ex)
        //        {
        //            MessageBox.Show(Ex.Message.ToString());
        //        }
        //    }





        //}

        //private void DTP3_Validated(object sender, EventArgs e)
        //{
        //    //try
        //    //{
        //    //    if (TxtDCdt.Text != "")
        //    //    {
        //    //        if (SW.EntryDtChkGrt("Bill Date", Convert.ToDateTime(TxtInspDate.Text), Convert.ToDateTime(TxtDCdt.Text), "InspDt") == false)
        //    //        {
        //    //            TxtDCdt.Text = "";
        //    //            TxtDCdt.Focus();
        //    //        }
        //    //    }
        //    //}
        //    //catch (Exception Ex)
        //    //{
        //    //    MessageBox.Show(Ex.Message.ToString());
        //    //}
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

            try
            {
                SW.SetFunctionalrights("Quality", "Flash Report");
                StrAction = "Cancel";
                txtPrepared.Text = MdlAuto.StrUserName;
                cmbtype.SelectedIndex = -1;
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }



            //if (cmbtype.Text == "Supplier")
            //{
                
        //    }
        //    else if (cmbtype.Text == "SubContractor")
        //    {
        //        try
        //        {
        //            SW.SetFunctionalrights("Quality", "Flash Report Supplier");
        //            StrAction = "Cancel";
        //            if (SW.SWCallSave(this, StrAction))
        //            {
        //                StrAction = "Cancel";
        //                SW.SWFormButtonStatus(this, StrAction);
        //                SW.SWCntrlsClear(this);
        //                StrAction = "Save";
        //                CodeGen();
        //            }
        //        }
        //        catch (Exception ex)
        //        {
        //            System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //            System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //            BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //            MessageBox.Show(ex.Message.ToString());
        //        }
        //    }


        //    else if (cmbtype.Text == "Customer")
        //    {
        //        try
        //        {
        //            SW.SetFunctionalrights("Quality", "Flash Report Supplier");
        //            StrAction = "Cancel";
        //            if (SW.SWCallSave(this, StrAction))
        //            {
        //                StrAction = "Cancel";
        //                SW.SWFormButtonStatus(this, StrAction);
        //                SW.SWCntrlsClear(this);
        //                StrAction = "Save";
        //                CodeGen();
        //            }
        //        }
        //        catch (Exception ex)
        //        {
        //            System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //            System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //            BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //            MessageBox.Show(ex.Message.ToString());
        //        }
        //    }

        //}

        //private void FrmFlashReport_FormClosing(object sender, FormClosingEventArgs e)
        //{
        //    if (cmbtype.Text == "Supplier")
        //    {
        //        try
        //        {
        //            //SW.SetFunctionalrights("Accounts", "Incentive Master");
        //            e.Cancel = true;
        //            BtnCancel_Click("Cancel", e);
        //            SW.SWFormButtonStatus(this, "Exit");
        //        }
        //        catch (Exception ex)
        //        {
        //            MessageBox.Show(ex.Message.ToString());
        //        }
        //    }
        //    else if (cmbtype.Text == "SubContractor")
        //    {
        //        try
        //        {
        //            e.Cancel = true;
        //            BtnCancel_Click("Cancel", e);
        //            SW.SWFormButtonStatus(this, "Exit");
        //        }
        //        catch (Exception ex)
        //        {
        //            MessageBox.Show(ex.Message.ToString());
        //        }
        //    }

        //    else if (cmbtype.Text == "Customer")
        //    {
        //        try
        //        {
        //            e.Cancel = true;
        //            BtnCancel_Click("Cancel", e);
        //            SW.SWFormButtonStatus(this, "Exit");
        //        }
        //        catch (Exception ex)
        //        {
        //            MessageBox.Show(ex.Message.ToString());
        //        }
        //    }

        }

        private void TxtInspection_DoubleClick(object sender, EventArgs e)
        {
            if (cmbtype.Text == "Supplier")
            {
                   try
                   {
                     Callsearch("Inspection");
                     SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                     FrmV.Show(this);
                   }
                   catch (Exception Ex)
                   {
                     MessageBox.Show(Ex.Message.ToString());
                   }
            }

            else if (cmbtype.Text == "SubContractor")
            {
                try
                {
                    Callsearch("InspectionN");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                    FrmV.Show(this);
                }
                catch (Exception Ex)
                {
                    MessageBox.Show(Ex.Message.ToString());
                }
            }


            else if (cmbtype.Text == "Customer")
            {
                try
                {
                    Callsearch("InspectionN");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                    FrmV.Show(this);
                }
                catch (Exception Ex)
                {
                    MessageBox.Show(Ex.Message.ToString());
                }
            }


        }
        public void Callsearch(string _strOpt)
        {
            if (cmbtype.Text == "Supplier")
            {

              switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("PurchaseCallSearch", "Location", "Location", "", "", "", "", "", "", "", "", "");
                        break;


                    case "Inspection":
                        SW.SWComSearch("PurchaseCallSearch", "INSPECTION", "Inspection", txtLcode.Text, TxtSuppliercode.Text, "","" , "", "", "", "", "");
                        break;

                    case "APPBY":
                        SW.SWComSearch("PurchaseCallSearch", "APPBY", "APPBY", "", "", "", "", "", "", "", "", "");
                        break;
                    case "SuppCode":
                        SW.SWComSearch("PurchaseCallSearch", "FLASHSUPPCODE", "SuppCode", txtLcode.Text, "", "", "", "", "", "", "", "");
                        break;

                  

                }
            }


            else if (cmbtype.Text == "SubContractor")
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("PurchaseCallSearch", "Location", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Supconcode":
                        SW.SWComSearch("PurchaseCallSearch", "FLASHSUPCONCO", "Supconcode", txtLcode.Text, "", "", "", "", "", "", "", "");
                        break;
                    case "InspectionN":
                        SW.SWComSearch("PurchaseCallSearch", "FLASHINSPECTIONCON", "InspectionN", txtLcode.Text, TxtSuppliercode.Text, "", "", "", "", "", "", "");
                        break;
                    case "APPBY":
                        SW.SWComSearch("PurchaseCallSearch", "APPBY", "APPBY", "", "", "", "", "", "", "", "", "");
                        break;

                }
            }

            else if (cmbtype.Text == "Customer")
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("PurchaseCallSearch", "Location", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Supconcode":
                        SW.SWComSearch("PurchaseCallSearch", "FLASHCUSIN", "Supconcode", txtLcode.Text, "", "", "", "", "", "", "", "");
                        break;
                    case "InspectionN":
                        SW.SWComSearch("PurchaseCallSearch", "FLASHINSPECTIONNEW", "InspectionN", txtLcode.Text, TxtSuppliercode.Text, "", "", "", "", "", "", "");
                        break;
                    case "APPBY":
                        SW.SWComSearch("PurchaseCallSearch", "APPBY", "APPBY", "", "", "", "", "", "", "", "", "");
                        break;

                }
            }

            switch (_strOpt)
            {
                case "Flash":
                    SW.SWComSearch("PurchaseCallSearch", "FLASH", "Flash", Cmbxtyp.Text, "", "", "", "", "", "", "", "");
                    break;
            }

            //else if (Cmbxtyp.Text == "Supplier")
            //{
                //switch (_strOpt)
                //{
                    
            //    }
            //}

         

            //else if (Cmbxtyp.Text == "SubContractor")
            //{
            //    switch (_strOpt)
            //    {
            //        case "FlashN":
            //            SW.SWComSearch("PurchaseCallSearch", "FLASHNOPN", "FlashN", "", "", "", "", "", "", "", "", "");
            //            break;
            //    }
 
            //}


            //else if (Cmbxtyp.Text == "Customer")
            //{
            //    switch (_strOpt)
            //    {
            //        case "FlashN":
            //            SW.SWComSearch("PurchaseCallSearch", "FLASHNOPN", "FlashN", "", "", "", "", "", "", "", "", "");
            //            break;
            //    }

            //}
            
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            if (cmbtype.Text == "Supplier")
            {


                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Inspection":
                        TxtInspection.Text = FrmViewNew.listvar;
                        TxtGrnNo.Text = FrmViewNew.ListSubVar;
                        TxtProduct.Text = FrmViewNew.ListSubVar1;
                        txtDC.Text = FrmViewNew.ListSubVar2;
                        GrdFlash.Rows.Count = 1;
                        DataTable dts = new DataTable();
                        dts = BL.SelectFlash("Inspection", "", "", "", MdlAuto.StrAccYear, txtLcode.Text, FrmViewNew.listvar, "", "");
                        if (dts.Rows.Count > 0)
                        {

                            txtRejQty.Text = dts.Rows[0]["RejQty"].ToString();
                            TxtRewrk.Text = dts.Rows[0]["ReworkQty"].ToString();
                            txtUom.Text = dts.Rows[0]["UOM"].ToString();
                            txtgroup.Text = dts.Rows[0]["GroupCode"].ToString();
                            Txtproductname.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar1);
                            Txtid.Text = Convert.ToDateTime(dts.Rows[0]["InspDt"]).ToString("dd/MM/yyyy");
                            TxtGd.Text = Convert.ToDateTime(dts.Rows[0]["GRNDt"]).ToString("dd/MM/yyyy");
                            txtDC.Text = dts.Rows[0]["BillNo"].ToString();
                            TxtDCdt.Text = Convert.ToDateTime(dts.Rows[0]["BillDt"]).ToString("dd/MM/yyyy");
                            txtinsQty.Text = dts.Rows[0]["InspectionQty"].ToString();
                            txtAcpQty.Text = dts.Rows[0]["AcceptedQty"].ToString();
                            txtCondQty.Text = dts.Rows[0]["ConditionAcptQty"].ToString();
                            txtreturn.Text = dts.Rows[0]["ReturnPartyQty"].ToString();
                

                            TxtSample.Text = "0.00";
                            GrdFlash.Rows.Count = 2;
                            SW.SWRowHeaderNocomp(GrdFlash);

                        }

                        break;

                    case "Location":
                        txtLcode.Text = FrmViewNew.listvar;
                        txtLocationName.Text = FrmViewNew.ListSubVar;
                        CodeGen();
                        break;
                    case "APPBY":
                        txtApproved.Text = FrmViewNew.ListSubVar;
                        break;


                    case "SuppCode":
                        TxtSuppliercode.Text = FrmViewNew.listvar;
                        TxtSupplierName.Text = FrmViewNew.ListSubVar;

                                    TxtInspection.Clear();
                            TxtGrnNo.Clear();
                            TxtProduct.Clear();
                            txtDC.Clear();
                            txtgroup.Clear();
                            //TxtSupplierName.Clear();
                            Txtid.Clear();
                            Txtproductname.Clear();
                            TxtDCdt.Clear();
                            TxtSample.Clear();
                            txtUom.Clear();
                            txtinsQty.Clear();
                            txtAcpQty.Clear();
                            txtCondQty.Clear();
                            txtRejQty.Clear();
                            TxtRewrk.Clear();
                            txtreturn.Clear();
                            TxtGd.Clear();

                        break;

                    case "Flash":
                        txtsflashNo.Text = FrmViewNew.listvar;
                        break;

                }
            }





            else if (cmbtype.Text == "SubContractor")
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        txtLcode.Text = FrmViewNew.listvar;
                        txtLocationName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Supconcode":
                        TxtSuppliercode.Text = FrmViewNew.listvar;
                        TxtSupplierName.Text = FrmViewNew.ListSubVar;
                         TxtInspection.Clear();
                            TxtGrnNo.Clear();
                            TxtProduct.Clear();
                            txtDC.Clear();
                            txtgroup.Clear();
                            //TxtSupplierName.Clear();
                            Txtid.Clear();
                            Txtproductname.Clear();
                            TxtDCdt.Clear();
                            TxtSample.Clear();
                            txtUom.Clear();
                            txtinsQty.Clear();
                            txtAcpQty.Clear();
                            txtCondQty.Clear();
                            txtRejQty.Clear();
                            TxtRewrk.Clear();
                            txtreturn.Clear();
                            TxtGd.Clear();
                        break;

                    case "InspectionN":
                        TxtInspection.Text = FrmViewNew.listvar;
                        TxtGrnNo.Text = FrmViewNew.ListSubVar;
                        TxtProduct.Text = FrmViewNew.ListSubVar1;
                        txtDC.Text = FrmViewNew.ListSubVar2;
                        GrdFlash.Rows.Count = 1;
                        DataTable dts = new DataTable();
                        dts = BL.SelectFlash("ReturnHd", "", "", "", MdlAuto.StrAccYear, txtLcode.Text, FrmViewNew.listvar, "", "");
                        if (dts.Rows.Count > 0)
                        {

                            txtRejQty.Text = dts.Rows[0]["RejctQty"].ToString();
                            TxtRewrk.Text = dts.Rows[0]["ReworkQty"].ToString();
                            txtUom.Text = dts.Rows[0]["UOM"].ToString();
                            txtgroup.Text = dts.Rows[0]["ProdCode"].ToString();
                            Txtproductname.Text = dts.Rows[0]["ProdName"].ToString();
                            Txtid.Text = Convert.ToDateTime(dts.Rows[0]["InspDt"]).ToString("dd/MM/yyyy");
                            TxtGd.Text = Convert.ToDateTime(dts.Rows[0]["GRNDt"]).ToString("dd/MM/yyyy");
                            txtDC.Text = dts.Rows[0]["SCDcNo"].ToString();
                            TxtDCdt.Text = Convert.ToDateTime(dts.Rows[0]["SCDcDate"]).ToString("dd/MM/yyyy");
                            TxtSample.Text = dts.Rows[0]["SampleQty"].ToString();
                            txtinsQty.Text = dts.Rows[0]["InpectionQty"].ToString();
                            txtAcpQty.Text = dts.Rows[0]["AccptQty"].ToString();
                            txtCondQty.Text = dts.Rows[0]["CondAccQty"].ToString();
                            GrdFlash.Rows.Count = 2;
                            SW.SWRowHeaderNocomp(GrdFlash);
                           

                        }

                        break;

                    case "APPBY":
                        txtApproved.Text = FrmViewNew.ListSubVar;
                        break;
                   

                }
            }


            else if (cmbtype.Text == "Customer")
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        txtLcode.Text = FrmViewNew.listvar;
                        txtLocationName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Supconcode":
                        TxtSuppliercode.Text = FrmViewNew.listvar;
                        TxtSupplierName.Text = FrmViewNew.ListSubVar;
                        TxtInspection.Clear();
                        TxtGrnNo.Clear();
                        TxtProduct.Clear();
                        txtDC.Clear();
                        txtgroup.Clear();
                        //TxtSupplierName.Clear();
                        Txtid.Clear();
                        Txtproductname.Clear();
                        TxtDCdt.Clear();
                        TxtSample.Clear();
                        txtUom.Clear();
                        txtinsQty.Clear();
                        txtAcpQty.Clear();
                        txtCondQty.Clear();
                        txtRejQty.Clear();
                        TxtRewrk.Clear();
                        txtreturn.Clear();
                        TxtGd.Clear();
                        break;

                    case "InspectionN":
                        TxtInspection.Text = FrmViewNew.listvar;
                        TxtGrnNo.Text = FrmViewNew.ListSubVar;
                        TxtProduct.Text = FrmViewNew.ListSubVar1;
                        txtDC.Text = FrmViewNew.ListSubVar2;
                        GrdFlash.Rows.Count = 1;
                        DataTable dts = new DataTable();
                        dts = BL.SelectFlash("CustIns", "", "", "", MdlAuto.StrAccYear, txtLcode.Text, TxtInspection.Text, "", "");
                        if (dts.Rows.Count > 0)
                        {

                            txtRejQty.Text = dts.Rows[0]["RejQty"].ToString();
                            TxtRewrk.Text = dts.Rows[0]["ReworkQty"].ToString();
                            txtUom.Text = dts.Rows[0]["UOM"].ToString();
                            txtgroup.Text = dts.Rows[0]["Category"].ToString();
                            Txtproductname.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar1);
                            Txtid.Text = Convert.ToDateTime(dts.Rows[0]["InspDt"]).ToString("dd/MM/yyyy");
                            TxtGd.Text = Convert.ToDateTime(dts.Rows[0]["GRNDt"]).ToString("dd/MM/yyyy");
                            txtDC.Text = dts.Rows[0]["BillNo"].ToString();
                            TxtDCdt.Text = Convert.ToDateTime(dts.Rows[0]["BillDt"]).ToString("dd/MM/yyyy");
                            TxtSample.Text = dts.Rows[0]["SampleQty"].ToString();
                            txtinsQty.Text = dts.Rows[0]["InspectionQty"].ToString();
                            txtAcpQty.Text = dts.Rows[0]["AcceptedQty"].ToString();
                            txtCondQty.Text = dts.Rows[0]["ConditionAcptQty"].ToString();
                            //txtreturn.Text = dts.Rows[0]["ReturnPartyQty"].ToString();
                            GrdFlash.Rows.Count = 2;
                            SW.SWRowHeaderNocomp(GrdFlash);

                        }

                        break;
                    case "APPBY":
                        txtApproved.Text = FrmViewNew.ListSubVar;
                        break;


                }
            }
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Flash":
                        txtsflashNo.Text = FrmViewNew.listvar;
                        break;

            }

            //else if (Cmbxtyp.Text == "Supplier")
            //{
            //    switch (SWOT_MFG.MdlAuto.Tmpfield)
            //    {
                 
            //    }
            //}
            //else if (Cmbxtyp.Text == "SubContractor")
            //{
            //    switch (SWOT_MFG.MdlAuto.Tmpfield)
            //    {
            //        case "FlashN":
            //            txtsflashNo.Text = FrmViewNew.listvar;
            //            break;
            //    }
            //}


            //else if (Cmbxtyp.Text == "Customer")
            //{
            //    switch (SWOT_MFG.MdlAuto.Tmpfield)
            //    {
            //        case "FlashN":
            //            txtsflashNo.Text = FrmViewNew.listvar;
            //            break;
            //    }
            //}
            
        }

        private void txtLcode_DoubleClick(object sender, EventArgs e)
        {

            if (cmbtype.Text == "")
            {
                MessageBox.Show("Type Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                cmbtype.Focus();
                return;
            }
            else
            {
                try
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                    FrmV.Show(this);
                }
                catch (Exception Ex)
                {
                    MessageBox.Show(Ex.Message.ToString());
                }
            }
        }

        private void DtpF_ValueChanged(object sender, EventArgs e)
        {
            if (cmbtype.Text == "Supplier")
            {
                try
                {
                    txtFD.Text = Convert.ToDateTime(DtpF.Text).ToString("dd/MM/yyyy");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }


            else if (cmbtype.Text == "SubContractor")
            {
                try
                {
                    txtFD.Text = Convert.ToDateTime(DtpF.Text).ToString("dd/MM/yyyy");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }


            else if (cmbtype.Text == "Customer")
            {
                try
                {
                    txtFD.Text = Convert.ToDateTime(DtpF.Text).ToString("dd/MM/yyyy");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
        }

        private void txtFD_KeyDown(object sender, KeyEventArgs e)
        {

            if (cmbtype.Text == "Supplier")
            {
                e.Handled = true;
            }
            else if (cmbtype.Text == "SubContractor")
            {
                e.Handled = true;
            }

            else if (cmbtype.Text == "Customer")
            {
                e.Handled = true;
            }
        }

        private void txtApproved_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("APPBY");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void txtApproved_Enter(object sender, EventArgs e)
        {
            //if (cmbtype.Text == "Supplier")
            //{
            //    LblHelp1.Visible = true;
            //}
            //else if (cmbtype.Text == "SubContractor")
            //{
            //    LblHelp1.Visible = true;
            //}

            //else if (cmbtype.Text == "Customer")
            //{
                
            //}
            LblHelp1.Visible = true;
        }

        private void txtgroup_TextChanged(object sender, EventArgs e)
        {

        }

        private void tbCntrl_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbCntrl.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    SW.SWRowHeaderNocomp(GrdSupplier);
                   // GrdSupplier.Rows.Count = 1;
                    //GrdSupplier.Rows.Count = 2;
                    txtsflashNo.Clear();
                    Cmbxtyp.Text = "Supplier";
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    cmbtype.SelectedIndex = -1;
                    //TxtPageNo.Text = "1";
                    FillGrid();
                    if (Convert.ToDouble(GrdSupplier.Rows.Count) > 1)
                    {
                        txtsflashNo.Clear();
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        FillGrid();
                    }
                    else
                    {

                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        FillGrid();
                    }
                    //CodeGen();
                    
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {

                        StrAction = "Save";
                        //CodeGen();
                        txtPrepared.Text = MdlAuto.StrUserName;

                    }
                }
                SW.SWRowHeaderNocomp(GrdSupplier);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdSupplier_Click(object sender, EventArgs e)
        {
            //try
            //{
            //    int selectedRow = GrdSupplier.Row;
            //    if (Convert.ToString(GrdSupplier[selectedRow, 2]) != "")
            //    {
            //        if (GrdSupplier.ColSel == 5)
            //        {
            //              SW.SetFunctionalrights("Quality", "Flash Report");
            //                StrAction = "Update";
            //                tbCntrl.SelectedTab = tbAdd;
            //                string sp = Convert.ToString(GrdSupplier[selectedRow, 2]);
            //                string[] sps;
            //                sps = sp.Split("/".ToCharArray());
            //                //TxtFlashNo.Text = sps[0].Substring(11, 6);
            //                //TxtAccyear.Text = sps[1];
            //                DisplayHeaderTable(Convert.ToString(GrdSupplier[selectedRow, 2]));
            //                DisplayDtTable(Convert.ToString(GrdSupplier[selectedRow, 2]));
            //                SW.SWFormButtonStatus(this, "Update");
            //                BtnSubmit.Enabled = true;
            //                tbCntrl.Focus();
            //                GrdSupplier.Col = 1;
            //                LblSupCon.Visible = false;
            //                LblSupname.Visible = false;
            //                //lblRewrk.Visible = false;
            //                //TxtRewrk.Visible = false;
            //                LblSupplierCode.Visible = true;
            //                lblSuppliername.Visible = true;                   
            //        }


            //        else if (GrdSupplier.ColSel == 6)
            //        {
            //            GrdSupplier.Col = 1;

            //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //            {
            //                String StrDeleteErrorResult;
            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.SelectFlash("Delete", GrdSupplier[selectedRow, 2].ToString(), "", "", "", "", "", "", "");
            //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                if (StrDeleteErrorResult == "547")
            //                {
            //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                }
            //                else if (StrDeleteErrorResult == "No Error")
            //                {
            //                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
            //                }
            //                else
            //                {
            //                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                }

            //                FillGrid();
            //                SW.SWCntrlsClear(this);
            //                SW.SWFormButtonStatus(this, "Save");
            //                BtnSubmit.Text = "&Submit";
            //                StrAction = "Save";
            //                //Cmbxtyp.Text = "SubContractor";

            //            }
            //        }
            //    }
            //    SW.SWRowHeaderNocomp(GrdSupplier);
            //}
        

            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
            
        }

        public void DisplayHeaderTable(string FlashNo)
        {

            int CurrentRow = GrdSupplier.Row;
            DataTable DT = new DataTable();
            DT = BL.SelectFlash("SelectHd", FlashNo, "", "", "", "", Cmbxtyp.Text, "", "");
            if (DT.Rows.Count > 0)
            {
                tbCntrl.SelectedTab = tbAdd;
                lblRewrk.Visible = true;
                TxtRewrk.Visible = true;
                //cmbtype.Text = "Supplier";
                cmbtype.Text = DT.Rows[0]["TypeN"].ToString();
                txtLcode.Text = DT.Rows[0]["LocationCode"].ToString();
                txtLocationName.Text = DT.Rows[0]["LocationName"].ToString();
                TxtFlashNo.Text = DT.Rows[0]["FlashNo"].ToString();
                TxtAccyear.Text = DT.Rows[0]["Accyr"].ToString();
                txtFD.Text = Convert.ToDateTime(DT.Rows[0]["FlashDt"]).ToString("dd/MM/yyyy");
                Txtid.Text = Convert.ToDateTime(DT.Rows[0]["InspDt"]).ToString("dd/MM/yyyy");
                TxtGd.Text = Convert.ToDateTime(DT.Rows[0]["GRNDt"]).ToString("dd/MM/yyyy");
                TxtInspection.Text = DT.Rows[0]["InspNo"].ToString();
                TxtGrnNo.Text = DT.Rows[0]["GRNNo"].ToString();
                TxtSuppliercode.Text = DT.Rows[0]["SupCode"].ToString();
                TxtProduct.Text = DT.Rows[0]["ProdCode"].ToString();
                txtDC.Text = DT.Rows[0]["DCNo"].ToString();
                TxtDCdt.Text = Convert.ToDateTime(DT.Rows[0]["DCDt"]).ToString("dd/MM/yyyy");
                txtRejQty.Text = DT.Rows[0]["RejQty"].ToString();
                TxtSupplierName.Text = DT.Rows[0]["SupName"].ToString();
                Txtproductname.Text = DT.Rows[0]["ProdName"].ToString();
                txtgroup.Text = DT.Rows[0]["GroupCode"].ToString();
                TxtSample.Text = DT.Rows[0]["SampleQty"].ToString();
                txtUom.Text = DT.Rows[0]["UOM"].ToString();
                txtPrepared.Text = DT.Rows[0]["PreparedBy"].ToString();
                txtApproved.Text = DT.Rows[0]["Approvedby"].ToString();
                txtinsQty.Text = DT.Rows[0]["InspectionQty"].ToString();
                txtAcpQty.Text = DT.Rows[0]["AcceptedQty"].ToString();
                txtCondQty.Text = DT.Rows[0]["ConditionAcptQty"].ToString();
                txtreturn.Text = DT.Rows[0]["ReturnPartyQty"].ToString();
                TxtRewrk.Text = DT.Rows[0]["RewrkQty"].ToString();
                CmbEscalation.Text = DT.Rows[0]["Escalation"].ToString();
                 
                //Convert.ToDateTime(dts.Rows[0]["InspDt"]).ToString("dd/MM/yyyy");

                if (Convert.ToString(DT.Rows[0]["ChkNew"].ToString()) == "1")
                {
                    Chknp.Checked = true;
                }
                else
                {
                    Chknp.Checked = false;
                }
                if (Convert.ToString(DT.Rows[0]["ChkRpt"].ToString()) == "1")
                {
                    chkrp.Checked = true;
                }
                else
                {
                    chkrp.Checked = false;
                }
                if (Convert.ToString(DT.Rows[0]["ChkRptAft"].ToString()) == "1")
                {
                    chkrai.Checked = true;
                }
                else
                {
                    chkrai.Checked = false;
                }
                if (Convert.ToString(DT.Rows[0]["ChkRplySlip"].ToString()) == "1")
                {
                    checkBox1.Checked = true;
                }
                else
                {
                    checkBox1.Checked = false;
                }
                if (Convert.ToString(DT.Rows[0]["ChkCall"].ToString()) == "1")
                {
                    chksend.Checked = true;
                }
                else
                {
                    chksend.Checked = false;
                }
                if (Convert.ToString(DT.Rows[0]["ChkAcpt"].ToString()) == "1")
                {
                    chckAconcession.Checked = true;
                }
                else
                {
                    chckAconcession.Checked = false;
                }
                if (Convert.ToString(DT.Rows[0]["ChkRjt"].ToString()) == "1")
                {
                    ChckRA.Checked = true;
                }
                else
                {
                    ChckRA.Checked = false;
                }
                if (Convert.ToString(DT.Rows[0]["ChkRewrk"].ToString()) == "1")
                {
                    Chckrs.Checked = true;
                }
                else
                {
                    Chckrs.Checked = false;
                }


            }
        }




        //    if (Cmbxtyp.Text == "Supplier")
        //    {
              
        //    }
        //    else if (Cmbxtyp.Text == "SubContractor")
        //    {
        //        try
        //        {
        //            int CurrentRow = GrdSupplier.Row;
        //            DataTable DT = new DataTable();
        //            DT = BL.FlashRBTDelete("SelectHD", FlashNo, "", "", "", "", "");
        //            if (DT.Rows.Count > 0)
        //            {
        //                //tbCntrl.SelectedTab = tbAdd;
        //                cmbtype.Text = DT.Rows[0]["TypeN"].ToString();
        //                txtLcode.Text = DT.Rows[0]["LocationCode"].ToString();
        //                txtLocationName.Text = DT.Rows[0]["LocationName"].ToString();
        //                //TxtFlashNo.Text = DT.Rows[0]["FlashNo"].ToString();
        //                txtFD.Text = (Convert.ToDateTime(DT.Rows[0]["FlashDt"]).ToString("dd/MM/yyyy"));
        //                TxtInspection.Text = DT.Rows[0]["InspNo"].ToString();
        //                Txtid.Text = Convert.ToDateTime(DT.Rows[0]["InspDt"]).ToString("dd/MM/yyyy");
        //                //Txtid.Text = Convert.ToDateTime(DT.Rows[0]["InspDt"]).ToString("dd/MM/yyyy");
        //                TxtGrnNo.Text = DT.Rows[0]["GRNNo"].ToString();
        //                TxtGd.Text = Convert.ToDateTime(DT.Rows[0]["GRNDt"]).ToString("dd/MM/yyyy");
        //                TxtSuppliercode.Text = DT.Rows[0]["SCCode"].ToString();
        //                TxtSupplierName.Text = DT.Rows[0]["SCName"].ToString();
        //                TxtAccyear.Text = DT.Rows[0]["Accyr"].ToString();
        //                txtDC.Text = DT.Rows[0]["DCNo"].ToString();
        //                TxtDCdt.Text = Convert.ToDateTime(DT.Rows[0]["DCDate"]).ToString("dd/MM/yyyy");
        //                TxtProduct.Text = DT.Rows[0]["ProdCode"].ToString();
        //                Txtproductname.Text = DT.Rows[0]["ProdName"].ToString();
        //                txtgroup.Text = DT.Rows[0]["Category"].ToString();
        //                txtUom.Text = DT.Rows[0]["UOM"].ToString();
        //                txtRejQty.Text = DT.Rows[0]["RejctQty"].ToString();
        //                TxtRewrk.Text = DT.Rows[0]["ReworkQty"].ToString();
        //                TxtSample.Text = DT.Rows[0]["SampleQty"].ToString();
        //                txtPrepared.Text = DT.Rows[0]["PreparedBy"].ToString();
        //                txtApproved.Text = DT.Rows[0]["AccptBy"].ToString();
        //                textBox1.Text = DT.Rows[0]["Remarks"].ToString();
        //                //TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
        //                //TxtLocationName.Text = DT.Rows[0]["LocationName"].ToString();
        //                String ChkFlagnew;
        //                ChkFlagnew = Convert.ToString(DT.Rows[0]["Chk1New"].ToString());
        //                if (Convert.ToString(ChkFlagnew) == Convert.ToString("1"))
        //                {
        //                    Chknp.Checked = true;
        //                }
        //                else
        //                {
        //                    Chknp.Checked = false;
        //                }
        //                String ChkFlag;
        //                ChkFlag = Convert.ToString(DT.Rows[0]["ChkRpt"].ToString());
        //                if (Convert.ToString(ChkFlag) == Convert.ToString("1"))
        //                {
        //                    chkrp.Checked = true;
        //                }
        //                else
        //                {
        //                    chkrp.Checked = false;
        //                }
        //                String ChkFlag1;
        //                ChkFlag1 = Convert.ToString(DT.Rows[0]["ChkReptAI"].ToString());
        //                if (Convert.ToString(ChkFlag1) == Convert.ToString("1"))
        //                {
        //                    chkrai.Checked = true;
        //                }
        //                else
        //                {
        //                    chkrai.Checked = false;
        //                }
        //                String ChkFlag2;
        //                ChkFlag2 = Convert.ToString(DT.Rows[0]["ChkSendBack"].ToString());
        //                if (Convert.ToString(ChkFlag2) == Convert.ToString("1"))
        //                {
        //                    chksend.Checked = true;
        //                }
        //                else
        //                {
        //                    chksend.Checked = false;
        //                }
        //                String ChkFlag3;
        //                ChkFlag3 = Convert.ToString(DT.Rows[0]["ChkPlease"].ToString());
        //                if (Convert.ToString(ChkFlag3) == Convert.ToString("1"))
        //                {
        //                    checkBox1.Checked = true;
        //                }
        //                else
        //                {
        //                    checkBox1.Checked = false;
        //                }
        //                String ChkFlag4;
        //                ChkFlag4 = Convert.ToString(DT.Rows[0]["ChkAccep"].ToString());
        //                if (Convert.ToString(ChkFlag4) == Convert.ToString("1"))
        //                {
        //                    chckAconcession.Checked = true;
        //                }
        //                else
        //                {
        //                    chckAconcession.Checked = false;
        //                }
        //                String ChkFlag5;
        //                ChkFlag5 = Convert.ToString(DT.Rows[0]["ChkRej"].ToString());
        //                if (Convert.ToString(ChkFlag5) == Convert.ToString("1"))
        //                {
        //                    ChckRA.Checked = true;
        //                }
        //                else
        //                {
        //                    ChckRA.Checked = false;
        //                }
        //                String ChkFlag6;
        //                ChkFlag6 = Convert.ToString(DT.Rows[0]["ChkRewk"].ToString());
        //                if (Convert.ToString(ChkFlag6) == Convert.ToString("1"))
        //                {
        //                    Chckrs.Checked = true;
        //                }
        //                else
        //                {
        //                    Chckrs.Checked = false;
        //                }

        //            }
        //        }
        //        catch (Exception ex)
        //        {
        //            MessageBox.Show(ex.Message.ToString());
        //        }
        //    }


        //    else if (Cmbxtyp.Text == "Customer")
        //    {
        //        try
        //        {
        //            int CurrentRow = GrdSupplier.Row;
        //            DataTable DT = new DataTable();
        //            DT = BL.FlashRBTDelete("SelectHD", FlashNo, "", "", "", "", "");
        //            if (DT.Rows.Count > 0)
        //            {
        //                tbCntrl.SelectedTab = tbAdd;
        //                cmbtype.Text = DT.Rows[0]["TypeN"].ToString();
        //                txtLcode.Text = DT.Rows[0]["LocationCode"].ToString();
        //                txtLocationName.Text = DT.Rows[0]["LocationName"].ToString();
        //                //TxtFlashNo.Text = DT.Rows[0]["FlashNo"].ToString();
        //                txtFD.Text = (Convert.ToDateTime(DT.Rows[0]["FlashDt"]).ToString("dd/MM/yyyy"));
        //                TxtInspection.Text = DT.Rows[0]["InspNo"].ToString();
        //                Txtid.Text = Convert.ToDateTime(DT.Rows[0]["InspDt"]).ToString("dd/MM/yyyy");
        //                //Txtid.Text = Convert.ToDateTime(DT.Rows[0]["InspDt"]).ToString("dd/MM/yyyy");
        //                TxtGrnNo.Text = DT.Rows[0]["GRNNo"].ToString();
        //                TxtGd.Text = Convert.ToDateTime(DT.Rows[0]["GRNDt"]).ToString("dd/MM/yyyy");
        //                TxtSuppliercode.Text = DT.Rows[0]["SCCode"].ToString();
        //                TxtSupplierName.Text = DT.Rows[0]["SCName"].ToString();
        //                TxtAccyear.Text = DT.Rows[0]["Accyr"].ToString();
        //                txtDC.Text = DT.Rows[0]["DCNo"].ToString();
        //                TxtDCdt.Text = Convert.ToDateTime(DT.Rows[0]["DCDate"]).ToString("dd/MM/yyyy");
        //                TxtProduct.Text = DT.Rows[0]["ProdCode"].ToString();
        //                Txtproductname.Text = DT.Rows[0]["ProdName"].ToString();
        //                txtgroup.Text = DT.Rows[0]["Category"].ToString();
        //                txtUom.Text = DT.Rows[0]["UOM"].ToString();
        //                txtRejQty.Text = DT.Rows[0]["RejctQty"].ToString();
        //                TxtRewrk.Text = DT.Rows[0]["ReworkQty"].ToString();
        //                TxtSample.Text = DT.Rows[0]["SampleQty"].ToString();
        //                txtPrepared.Text = DT.Rows[0]["PreparedBy"].ToString();
        //                txtApproved.Text = DT.Rows[0]["AccptBy"].ToString();
        //                textBox1.Text = DT.Rows[0]["Remarks"].ToString();
        //                //TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
        //                //TxtLocationName.Text = DT.Rows[0]["LocationName"].ToString();
        //                String ChkFlagnew;
        //                ChkFlagnew = Convert.ToString(DT.Rows[0]["Chk1New"].ToString());
        //                if (Convert.ToString(ChkFlagnew) == Convert.ToString("1"))
        //                {
        //                    Chknp.Checked = true;
        //                }
        //                else
        //                {
        //                    Chknp.Checked = false;
        //                }
        //                String ChkFlag;
        //                ChkFlag = Convert.ToString(DT.Rows[0]["ChkRpt"].ToString());
        //                if (Convert.ToString(ChkFlag) == Convert.ToString("1"))
        //                {
        //                    chkrp.Checked = true;
        //                }
        //                else
        //                {
        //                    chkrp.Checked = false;
        //                }
        //                String ChkFlag1;
        //                ChkFlag1 = Convert.ToString(DT.Rows[0]["ChkReptAI"].ToString());
        //                if (Convert.ToString(ChkFlag1) == Convert.ToString("1"))
        //                {
        //                    chkrai.Checked = true;
        //                }
        //                else
        //                {
        //                    chkrai.Checked = false;
        //                }
        //                String ChkFlag2;
        //                ChkFlag2 = Convert.ToString(DT.Rows[0]["ChkSendBack"].ToString());
        //                if (Convert.ToString(ChkFlag2) == Convert.ToString("1"))
        //                {
        //                    chksend.Checked = true;
        //                }
        //                else
        //                {
        //                    chksend.Checked = false;
        //                }
        //                String ChkFlag3;
        //                ChkFlag3 = Convert.ToString(DT.Rows[0]["ChkPlease"].ToString());
        //                if (Convert.ToString(ChkFlag3) == Convert.ToString("1"))
        //                {
        //                    checkBox1.Checked = true;
        //                }
        //                else
        //                {
        //                    checkBox1.Checked = false;
        //                }
        //                String ChkFlag4;
        //                ChkFlag4 = Convert.ToString(DT.Rows[0]["ChkAccep"].ToString());
        //                if (Convert.ToString(ChkFlag4) == Convert.ToString("1"))
        //                {
        //                    chckAconcession.Checked = true;
        //                }
        //                else
        //                {
        //                    chckAconcession.Checked = false;
        //                }
        //                String ChkFlag5;
        //                ChkFlag5 = Convert.ToString(DT.Rows[0]["ChkRej"].ToString());
        //                if (Convert.ToString(ChkFlag5) == Convert.ToString("1"))
        //                {
        //                    ChckRA.Checked = true;
        //                }
        //                else
        //                {
        //                    ChckRA.Checked = false;
        //                }
        //                String ChkFlag6;
        //                ChkFlag6 = Convert.ToString(DT.Rows[0]["ChkRewk"].ToString());
        //                if (Convert.ToString(ChkFlag6) == Convert.ToString("1"))
        //                {
        //                    Chckrs.Checked = true;
        //                }
        //                else
        //                {
        //                    Chckrs.Checked = false;
        //                }

        //            }
        //        }
        //        catch (Exception ex)
        //        {
        //            MessageBox.Show(ex.Message.ToString());
        //        }
        //    }
        //}
        public void DisplayDtTable(string FlashNo)
        {
              int CurrentRow = GrdSupplier.Row;

              DataTable dt = BL.SelectFlash("SelectDt", GrdSupplier[CurrentRow, 1].ToString(), "", "", "", "", "", "", "");
                int row = dt.Rows.Count;

                if (dt.Rows.Count > 0)
                {
                    GrdFlash.Rows.Count = 1;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdFlash.Rows.Add();
                        GrdFlash[i + 1, 1] = dt.Rows[i]["Problemdefectseen"].ToString();
                        GrdFlash[i + 1, 2] = dt.Rows[i]["OCC"].ToString();
                    }
                }
                else
                {
                   // GrdSupplier.Rows.Count = 1;
                    //GrdSupplier.Rows.Count = 2;
                }
         
        //    //else if (Cmbxtyp.Text == "SubContractor")
        //    //{
        //    //    try
        //    //    {
        //    //        int CurrentRow = GrdSupplier.Row;
        //    //        DataTable dt = new DataTable();
        //    //        dt = BL.FlashRBTDelete("SelectDt", FlashNo, "", "", "", "", "");
        //    //        int row = dt.Rows.Count;
        //    //        if (row > 0)
        //    //        {
        //    //            GrdFlash.Rows.Count = 1;
        //    //            for (int i = 0; i < dt.Rows.Count; i++)
        //    //            {
        //    //                GrdSupplier.Rows.Add();
        //    //                GrdSupplier[i + 1, 1] = dt.Rows[i]["Problem/defect seen"].ToString();
        //    //                GrdSupplier[i + 1, 2] = dt.Rows[i]["OCC"].ToString();

        //    //            }
        //    //        }
        //    //    }

        //    //    catch (Exception ex)
        //    //    {
        //    //        MessageBox.Show(ex.Message.ToString());
        //    //    }
        //    //}


        //    //else if (Cmbxtyp.Text == "Customer")
        //    //{
        //    //    try
        //    //    {
        //    //        int CurrentRow = GrdSupplier.Row;
        //    //        DataTable dt = new DataTable();
        //    //        dt = BL.FlashRBTDelete("SelectDt", FlashNo, "", "", "", "", "");
        //    //        int row = dt.Rows.Count;
        //    //        if (row > 0)
            //        {
            //            GrdFlash.Rows.Count = 1;
            //            for (int i = 0; i < dt.Rows.Count; i++)
            //            {
            //                GrdSupplier.Rows.Add();
            //                GrdSupplier[i + 1, 1] = dt.Rows[i]["Problem/defect seen"].ToString();
            //                GrdSupplier[i + 1, 2] = dt.Rows[i]["OCC"].ToString();

            //            }
            //        }
            //    }

            //    catch (Exception ex)
            //    {
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}
        }

        private void txtLcode_Enter(object sender, EventArgs e)
        {

            //if (BtnSubmit.Text == "&Submit")
            //{
            //    label11.Visible = true;
            //}
           
            //else if (cmbtype.Text == "SubContractor")
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        label11.Visible = true;
            //    }
            //}

            //else if (cmbtype.Text == "Customer")
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        label11.Visible = true;
            //    }
            //}
        label11.Visible = true;
        }




        private void txtLcode_KeyDown(object sender, KeyEventArgs e)
        {

            if (cmbtype.Text == "")
            {
                MessageBox.Show("Type Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                cmbtype.Focus();
                return;
            }
            else
            {
                try
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                }
                catch (Exception Ex)
                {
                    MessageBox.Show(Ex.Message.ToString());
                }
               
            }
        }

        private void txtLcode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (cmbtype.Text == "")
            {
                MessageBox.Show("Type Should not to Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                cmbtype.Focus();
                return;
            }
            else
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                        FrmV.Show(this);
                        e.Handled = true;
                }
            }
            
        }

        private void txtLcode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label11.Visible = false;

            }


            //if (cmbtype.Text == "Supplier")
            //{
              
           // }
            //else if (cmbtype.Text == "SubContractor")
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        label11.Visible = false;

            //    }
            //}

            //else if (cmbtype.Text == "Customer")
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        label11.Visible = false;

            //    }
            //}

        }

        private void txtApproved_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("APPBY");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }


            //if (cmbtype.Text == "Supplier")
            //{
               
                //}
                //else if (cmbtype.Text == "SubContractor")
                //{
                //    int keyCode = (int)Keys.F1;
                //    if ((int)e.KeyCode == keyCode)
                //    {
                //        Callsearch("AppByN");
                //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                //        FrmV.Show(this);
                //    }
                //    else
                //    {
                //        e.SuppressKeyPress = false;
                //    }
                //}

                //else if (cmbtype.Text == "Customer")
                //{
                //    int keyCode = (int)Keys.F1;
                //    if ((int)e.KeyCode == keyCode)
                //    {
                //        Callsearch("AppByN");
                //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                //        FrmV.Show(this);
                //    }
                //    else
                //    {
                //        e.SuppressKeyPress = false;
                //    }
                //}
            // }

        }

        private void txtApproved_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("APPBY");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                FrmV.Show(this);
                e.Handled = true;
            }


            //if (cmbtype.Text == "Supplier")
            //{

           // }
            //else if (cmbtype.Text == "SubContractor")
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("AppByN");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
            //        FrmV.Show(this);
            //        e.Handled = true;
            //    }
            //}

            //else if (cmbtype.Text == "Customer")
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("AppByN");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
            //        FrmV.Show(this);
            //        e.Handled = true;
            //    }
            //}

        }

        private void txtApproved_Leave(object sender, EventArgs e)
        {
            //if (cmbtype.Text == "Supplier")
            //{
            //    LblHelp1.Visible = false;
            //}
            //else if (cmbtype.Text == "SubContractor")
            //{
            //    LblHelp1.Visible = false;
            //}

            //else if (cmbtype.Text == "Customer")
            //{
            //    LblHelp1.Visible = false;
            //}

            LblHelp1.Visible = false;
        }

        private void TxtInspection_Enter(object sender, EventArgs e)
        {
            //if (cmbtype.Text == "Supplier")
            //{
            //    label12.Visible = true;
            //}
            //else if (cmbtype.Text == "SubContractor")
            //{
            //    label12.Visible = true;
            //}

            //else if (cmbtype.Text == "Customer")
            //{
            //    label12.Visible = true;
            //}

            label12.Visible = true;

        }

        private void TxtInspection_Leave(object sender, EventArgs e)
        {
            //if (cmbtype.Text == "Supplier")
            //{
            //    label12.Visible = false;
            //}
            //else if (cmbtype.Text == "SubContractor")
            //{
            //    label12.Visible = false;
            //}

            //else if (cmbtype.Text == "Customer")
            //{
            //    label12.Visible = false;
            //}
            label12.Visible = false;
        }

        private void TxtInspection_KeyDown(object sender, KeyEventArgs e)
        {
            if (cmbtype.Text == "Supplier")
            {

                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Inspection");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            else if (cmbtype.Text == "SubContractor")
            {

                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InspectionN");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            else if (cmbtype.Text == "Customer")
            {

                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InspectionN");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true; 
            }



            //if (cmbtype.Text == "Supplier")
            //{
               
            //}
            //else if (cmbtype.Text == "SubContractor")
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("InspectionN");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
            //            FrmV.Show(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //            e.Handled = true;
            //        }
            //    }
            //    e.Handled = true;
            //}


            //else if (cmbtype.Text == "Customer")
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("InspectionN");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
            //            FrmV.Show(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //            e.Handled = true;
            //        }
            //    }
            //    e.Handled = true;
            //}


        }

        private void TxtInspection_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (cmbtype.Text == "Supplier")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Inspection");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else if (cmbtype.Text == "Subcontractor")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("InspectionN");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else if (cmbtype.Text == "Customer")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("InspectionN");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }

            //if (cmbtype.Text == "Supplier")
            //{
               
            //}
            //else if (cmbtype.Text == "SubContractor")
            //{

            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("InspectionN");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
            //        FrmV.Show(this);
            //        e.Handled = true;
            //    }
            //}

            //else if (cmbtype.Text == "Customer")
            //{

            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("InspectionN");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
            //        FrmV.Show(this);
            //        e.Handled = true;
            //    }
            //}


        }

        private void txtsflashNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Flash");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }


            //if (Cmbxtyp.Text == "Supplier")
            //{
              
            //}
            //else if (Cmbxtyp.Text == "SubContractor")
            //{
            //    try
            //    {
            //        Callsearch("FlashN");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
            //        FrmV.Show(this);
            //    }
            //    catch (Exception Ex)
            //    {
            //        MessageBox.Show(Ex.Message.ToString());
            //    }
            //}


            //else if (Cmbxtyp.Text == "Customer")
            //{
            //    try
            //    {
            //        Callsearch("FlashN");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
            //        FrmV.Show(this);
            //    }
            //    catch (Exception Ex)
            //    {
            //        MessageBox.Show(Ex.Message.ToString());
            //    }
            //}


        }

        private void txtsflashNo_Enter(object sender, EventArgs e)
        {
            //if (Cmbxtyp.Text == "Supplier")
            //{
            //    label10.Visible = true;
            //}
            //else if (Cmbxtyp.Text == "SubContractor")
            //{
            //    label10.Visible = true;
            //}

            //else if (Cmbxtyp.Text == "Customer")
            //{
            //    label10.Visible = true;
            //}
            label10.Visible = true;
        }

        private void txtsflashNo_Leave(object sender, EventArgs e)
        {
            //if (Cmbxtyp.Text == "Supplier")
            //{
            //    label10.Visible = false;
            //}
            //else if (Cmbxtyp.Text == "SubContractor")
            //{
            //    label10.Visible = false;
            //}

            //else if (Cmbxtyp.Text == "Customer")
            //{
            //    label10.Visible = false;
            //}
            label10.Visible = false;

        }

        private void txtsflashNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
               /* if (txtsflashNo.Text != "")
                {
                   // GrdSupplier.Rows.Count = 1;
                    SqlConnection con;
                    con = SW.SwotConnection();
                    DataSet DS = new DataSet();
                    SqlDataAdapter SDA = new SqlDataAdapter();
                    SDA = new SqlDataAdapter("Select Distinct FlashNo,InspNo,GRNNo From Tbl_FlashSuppRptHD Where FlashNo='" + FrmViewNew.listvar + "'", con);
                    SDA.Fill(DS, "Tbl_FlashSuppRptHD");
                    int row = DS.Tables[0].Rows.Count;
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSupplier.Rows.Add();
                            //GrdSupplier[i + 1, 1] = DS.Tables[0].Rows[i].ItemArray[0].ToString();
                            GrdSupplier[i + 1, 2] = DS.Tables[0].Rows[i].ItemArray[0].ToString();
                            GrdSupplier[i + 1, 3] = DS.Tables[0].Rows[i].ItemArray[1].ToString();
                            GrdSupplier[i + 1, 4] = DS.Tables[0].Rows[i].ItemArray[2].ToString();
                        }
                    }
                }
                SW.SWRowHeaderNocomp(GrdSupplier);*/
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }


            //if (Cmbxtyp.Text == "Supplier")
            //{
               
            //}
            //else if (Cmbxtyp.Text == "SubContractor")
            //{
            //    try
            //    {
            //        if (txtsflashNo.Text != "")
            //        {
            //            GrdSupplier.Rows.Count = 1;
            //            SqlConnection con;
            //            con = SW.SwotConnection();
            //            DataSet DS = new DataSet();
            //            SqlDataAdapter SDA = new SqlDataAdapter();
            //            SDA = new SqlDataAdapter("Select Distinct FlashNo,InspNo,GRNNo From Tbl_FlashSCRbtHD  Where FlashNo='" + FrmViewNew.listvar + "'", con);
            //            SDA.Fill(DS, "Tbl_FlashSCRbtHD");
            //            int row = DS.Tables[0].Rows.Count;
            //            if (DS.Tables[0].Rows.Count > 0)
            //            {
            //                for (int i = 0; i < row; i++)
            //                {
            //                    GrdSupplier.Rows.Add();
            //                    GrdSupplier[i + 1, 2] = DS.Tables[0].Rows[i].ItemArray[0].ToString();
            //                    GrdSupplier[i + 1, 3] = DS.Tables[0].Rows[i].ItemArray[1].ToString();
            //                    GrdSupplier[i + 1, 4] = DS.Tables[0].Rows[i].ItemArray[2].ToString();
            //                }
            //            }
            //        }
            //        SW.SWRowHeaderNocomp(GrdSupplier);
            //    }
            //    catch (Exception ex)
            //    {
            //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}


            //else if (Cmbxtyp.Text == "Customer")
            //{
            //    try
            //    {
            //        if (txtsflashNo.Text != "")
            //        {
            //            GrdSupplier.Rows.Count = 1;
            //            SqlConnection con;
            //            con = SW.SwotConnection();
            //            DataSet DS = new DataSet();
            //            SqlDataAdapter SDA = new SqlDataAdapter();
            //            SDA = new SqlDataAdapter("Select Distinct FlashNo,InspNo,GRNNo From Tbl_FlashSCRbtHD  Where FlashNo='" + FrmViewNew.listvar + "'", con);
            //            SDA.Fill(DS, "Tbl_FlashSCRbtHD");
            //            int row = DS.Tables[0].Rows.Count;
            //            if (DS.Tables[0].Rows.Count > 0)
            //            {
            //                for (int i = 0; i < row; i++)
            //                {
            //                    GrdSupplier.Rows.Add();
            //                    GrdSupplier[i + 1, 2] = DS.Tables[0].Rows[i].ItemArray[0].ToString();
            //                    GrdSupplier[i + 1, 3] = DS.Tables[0].Rows[i].ItemArray[1].ToString();
            //                    GrdSupplier[i + 1, 4] = DS.Tables[0].Rows[i].ItemArray[2].ToString();
            //                }
            //            }
            //        }
            //        SW.SWRowHeaderNocomp(GrdSupplier);
            //    }
            //    catch (Exception ex)
            //    {
            //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}


        }

        private void txtsflashNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Flash");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                FrmV.Show(this);
                e.Handled = true;
            }


            //if (Cmbxtyp.Text == "Supplier")
            //{
               
            //}
            //else if (Cmbxtyp.Text == "SubContractor")
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("FlashN");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
            //        FrmV.Show(this);
            //        e.Handled = true;
            //    }
            //}

            //else if (Cmbxtyp.Text == "Customer")
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("FlashN");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
            //        FrmV.Show(this);
            //        e.Handled = true;
            //    }
            //}
        }

        private void txtsflashNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Flash");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }


            //if (Cmbxtyp.Text == "Supplier")
            //{
              
            //}
            //else if (Cmbxtyp.Text == "SubContractor")
            //{
            //    try
            //    {

            //        if (BtnSubmit.Text == "&Submit")
            //        {
            //            int keyCode = (int)Keys.F1;
            //            if ((int)e.KeyCode == keyCode)
            //            {
            //                Callsearch("FlashN");
            //                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
            //                FrmV.Show(this);
            //            }
            //            else
            //            {
            //                e.SuppressKeyPress = false;
            //            }
            //        }
            //    }
            //    catch (Exception Ex)
            //    {
            //        MessageBox.Show(Ex.Message.ToString());
            //    }
            //}

            //else if (Cmbxtyp.Text == "Customer")
            //{
            //    try
            //    {

            //        if (BtnSubmit.Text == "&Submit")
            //        {
            //            int keyCode = (int)Keys.F1;
            //            if ((int)e.KeyCode == keyCode)
            //            {
            //                Callsearch("FlashN");
            //                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
            //                FrmV.Show(this);
            //            }
            //            else
            //            {
            //                e.SuppressKeyPress = false;
            //            }
            //        }
            //    }
            //    catch (Exception Ex)
            //    {
            //        MessageBox.Show(Ex.Message.ToString());
            //    }
            //}

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid();
            txtsflashNo.Clear();
        }

        private void Dtpid_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                Txtid.Text = Convert.ToDateTime(Dtpid.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


            //if (cmbtype.Text == "Supplier")
            //{
              
            //}
            //else if (cmbtype.Text == "SubContractor")
            //{
            //    try
            //    {
            //        Txtid.Text = Convert.ToDateTime(Dtpid.Text).ToString("dd/MM/yyyy");
            //    }
            //    catch (Exception ex)
            //    {
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}
            //else if (cmbtype.Text == "Customer")
            //{
            //    try
            //    {
            //        Txtid.Text = Convert.ToDateTime(Dtpid.Text).ToString("dd/MM/yyyy");
            //    }
            //    catch (Exception ex)
            //    {
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}
        }
        
        private void DtpGD_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtGd.Text = Convert.ToDateTime(DtpGD.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


            //if (cmbtype.Text == "Supplier")
            //{
              
            //}
            //else if (cmbtype.Text == "SubContractor")
            //{
            //    try
            //    {
            //        Txtid.Text = Convert.ToDateTime(Dtpid.Text).ToString("dd/MM/yyyy");
            //    }
            //    catch (Exception ex)
            //    {
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}

            //else if (cmbtype.Text == "Customer")
            //{
            //    try
            //    {
            //        Txtid.Text = Convert.ToDateTime(Dtpid.Text).ToString("dd/MM/yyyy");
            //    }
            //    catch (Exception ex)
            //    {
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}

        }

        private void TxtSuppliercode_DoubleClick(object sender, EventArgs e)
        {
            if (cmbtype.Text == "Supplier")
            {
                try
                {
                    Callsearch("SuppCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                    FrmV.Show(this);
                }
                catch (Exception Ex)
                {
                    MessageBox.Show(Ex.Message.ToString());
                }
            }
            else if (cmbtype.Text == "SubContractor")
            {
                try
                {
                    Callsearch("Supconcode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                    FrmV.Show(this);
                }
                catch (Exception Ex)
                {
                    MessageBox.Show(Ex.Message.ToString());
                }
            }

            else if (cmbtype.Text == "Customer")
            {
                try
                {
                    Callsearch("Supconcode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                    FrmV.Show(this);
                }
                catch (Exception Ex)
                {
                    MessageBox.Show(Ex.Message.ToString());
                }
            }
        }

        private void TxtSuppliercode_Enter(object sender, EventArgs e)
        {
            //if (cmbtype.Text == "Supplier")
            //{
            //    label12.Visible = true;
            //}
            //else if (cmbtype.Text == "SubContractor")
            //{
            //    label12.Visible = true;
            //}

            //else if (cmbtype.Text == "Customer")
            //{
            //    label12.Visible = true;
            //}
            label12.Visible = true;
        }

        private void TxtSuppliercode_KeyDown(object sender, KeyEventArgs e)
        {

            if (cmbtype.Text == "Supplier")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SuppCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            else if (cmbtype.Text == "SubContractor")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Supconcode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }


            else if (cmbtype.Text == "Customer")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Supconcode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
        }

        private void TxtSuppliercode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (cmbtype.Text == "Supplier")
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SuppCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }

            else if (cmbtype.Text == "SubContractor")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supconcode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }

            else if (cmbtype.Text == "Customer")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supconcode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FlashSupplier");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
 
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbtype.Text == "Supplier")
            {
                LblSupCon.Visible = false;
                LblSupname.Visible = false;
                lblRewrk.Visible = false;
                TxtRewrk.Visible = false;
                lblParty.Visible = false;
                label17.Visible = false;
                LblSupplierCode.Visible = true;
                lblSuppliername.Visible = true;
                txtinsQty.Visible = true;
                txtAcpQty.Visible = true;
                txtCondQty.Visible = true;
                txtreturn.Visible = true;
                lblins.Visible = true;
                lblacc.Visible = true;
                lblcond.Visible = true;
                lblrtn.Visible = true;
                TxtRewrk.Visible = true;
                lblRewrk.Visible = true;
                txtLcode.Clear();
                txtLocationName.Clear();
                TxtFlashNo.Clear();
                TxtAccyear.Clear();
                TxtSuppliercode.Clear();
                TxtInspection.Clear();
                TxtGrnNo.Clear();
                TxtProduct.Clear();
                txtDC.Clear();
                txtgroup.Clear();
                txtFD.Clear();
                TxtSupplierName.Clear();
                Txtid.Clear();
                TxtGd.Clear();
                Txtproductname.Clear();
                TxtDCdt.Clear();
                TxtSample.Clear();
                txtUom.Clear();
                txtinsQty.Clear();
                txtCondQty.Clear();
                txtAcpQty.Clear();
                txtRejQty.Clear();
                TxtRewrk.Clear();
                txtreturn.Clear();


           //CodeGen();
                FillGrid();

                if (StrAction == "Save")
                {
                    CodeGen();
                }
                txtPrepared.Text = MdlAuto.StrUserName;
            }
            else if (cmbtype.Text == "SubContractor")
            {
                LblSupplierCode.Visible = false;
                lblSuppliername.Visible = false;
                lblParty.Visible = false;
                label17.Visible = false;
                LblSupCon.Visible = true;
                LblSupname.Visible = true;
                lblRewrk.Visible = true;
                TxtRewrk.Visible = true;
                txtinsQty.Visible = true;
                txtAcpQty.Visible = true;
                txtCondQty.Visible = true;
                lblins.Visible = true;
                lblacc.Visible = true;
                lblcond.Visible = true;
                lblrtn.Visible = false;
                txtreturn.Visible = false;
                TxtRewrk.Visible = true;
                lblRewrk.Visible = true;

                txtLcode.Clear();
                txtLocationName.Clear();
                TxtFlashNo.Clear();
                TxtAccyear.Clear();
                TxtSuppliercode.Clear();
                TxtInspection.Clear();
                TxtGrnNo.Clear();
                TxtProduct.Clear();
                txtDC.Clear();
                txtgroup.Clear();
                txtFD.Clear();
                TxtSupplierName.Clear();
                Txtid.Clear();
                TxtGd.Clear();
                Txtproductname.Clear();
                TxtDCdt.Clear();
                TxtSample.Clear();
                txtUom.Clear();
                txtinsQty.Clear();
                txtCondQty.Clear();
                txtAcpQty.Clear();
                txtRejQty.Clear();
                TxtRewrk.Clear();
                txtreturn.Clear();
                //CodeGen();
                if (StrAction == "Save")
                {
                    CodeGen();
                }
                FillGrid();
                txtPrepared.Text = MdlAuto.StrUserName;

            }

            else if (cmbtype.Text == "Customer")
            {
                LblSupplierCode.Visible = false;
                lblSuppliername.Visible = false;
                LblSupCon.Visible = false;
                LblSupname.Visible = false;
                lblParty.Visible = true;
                label17.Visible = true;
                lblRewrk.Visible = true;
                TxtRewrk.Visible = true;
                txtinsQty.Visible = true;
                txtAcpQty.Visible = true;
                txtCondQty.Visible = true;
                txtreturn.Visible = true;
                lblins.Visible = true;
                lblacc.Visible = true;
                lblcond.Visible = true;
                lblrtn.Visible = true;
                TxtRewrk.Visible = true;
                lblRewrk.Visible = true;
                //CodeGen();

                txtLcode.Clear();
                txtLocationName.Clear();
                TxtFlashNo.Clear();
                TxtAccyear.Clear();
                TxtSuppliercode.Clear();
                TxtInspection.Clear();
                TxtGrnNo.Clear();
                TxtProduct.Clear();
                txtDC.Clear();
                txtgroup.Clear();
                txtFD.Clear();
                TxtSupplierName.Clear();
                Txtid.Clear();
                TxtGd.Clear();
                Txtproductname.Clear();
                TxtDCdt.Clear();
                TxtSample.Clear();
                txtUom.Clear();
                txtinsQty.Clear();
                txtCondQty.Clear();
                txtAcpQty.Clear();
                txtRejQty.Clear();
                TxtRewrk.Clear();
                txtreturn.Clear();
                if (StrAction == "Save")
                {
                    CodeGen();
                }
                FillGrid();
                txtPrepared.Text = MdlAuto.StrUserName;

            }
        }

        private void Cmbxtyp_SelectedIndexChanged(object sender, EventArgs e)
        {
            //GrdSupplier.Rows.Count = 1;
            //txtsflashNo.Clear();
            //FillGrid();
          
        }

        private void tbedit_Click(object sender, EventArgs e)
        {

        }

        private void txtLcode_TextChanged(object sender, EventArgs e)
        {
            //if (cmbtype.Text != "")
            //{
            //    MessageBox.Show("Type should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            //    cmbtype.Focus();
            //    return;
            //}
        }

        private void button1_Click(object sender, EventArgs e)
        {
            //txtsflashNo.Clear();


            DataTable dt = new DataTable();
            dt = BL.SelectFlash("Get", "", "", "", "", txtsflashNo.Text, Cmbxtyp.Text, "", "");
            if (dt.Rows.Count > 0)
            {
                GrdSupplier.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdSupplier);
            }
            else
            {
                GrdSupplier.DataSource = dt;
                GrdSupplier.Refresh();
            }


        }

        private void FrmFlashReport_FormClosing(object sender, FormClosingEventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdSupplier.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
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

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {

            if (Convert.ToDouble(GrdSupplier.Rows.Count) > 2)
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

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdSupplier.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid();
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }
            }

        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }

            FillGrid();
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();
        }


        private void CalculateTotalPages(int PageSize)
        {
            DataSet dt = new DataSet();
            dt = BL.selectDespatchPlan("", "FillGrid", MdlAuto.StrAccYear, "", "", "", "", "");
            int rowCount = dt.Tables[0].Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void GrdSupplier_Click_1(object sender, EventArgs e)
        {
            try
            {
                int selectedRow = GrdSupplier.Row;
                if (Convert.ToString(GrdSupplier[selectedRow, 1]) != "")
                {
                    if (GrdSupplier.ColSel == 4)
                    {
                        SW.SetFunctionalrights("Quality", "Flash Report");
                        StrAction = "Update";
                        tbCntrl.SelectedTab = tbAdd;
                        string sp = Convert.ToString(GrdSupplier[selectedRow, 1]);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        //TxtFlashNo.Text = sps[0].Substring(11, 6);
                        //TxtAccyear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdSupplier[selectedRow, 1]));
                        DisplayDtTable(Convert.ToString(GrdSupplier[selectedRow, 1]));
                        SW.SWFormButtonStatus(this, "Update");
                        BtnSubmit.Enabled = true;
                        tbCntrl.Focus();
                        GrdSupplier.Col = 1;
                        LblSupCon.Visible = false;
                        LblSupname.Visible = false;
                        //lblRewrk.Visible = false;
                        //TxtRewrk.Visible = false;
                        LblSupplierCode.Visible = true;
                        lblSuppliername.Visible = true;
                    }


                    else if (GrdSupplier.ColSel == 5)
                    {
                        GrdSupplier.Col = 1;

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectFlash("Delete", GrdSupplier[selectedRow, 1].ToString(), "", "", "", "", "", "", "");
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

                            FillGrid();
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
                            BtnSubmit.Text = "&Submit";
                            StrAction = "Save";
                            //Cmbxtyp.Text = "SubContractor";

                        }
                    }
                }
                SW.SWRowHeaderNocomp(GrdSupplier);
            }


            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtFD_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, txtFD);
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
         
           
    }
}
