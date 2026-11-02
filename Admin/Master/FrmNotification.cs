using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmNotification : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        int Flage = 0;
        String StrAction, ErrorResult, Approveditem, ApproveditemUser;
        private int Approved = 8;
        private int Reject = 9;
        public FrmNotification()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void Fill()
        {
            FlexGridSupSch.DataSource = null;
            FlexGridSupSch.Rows.Count = 1;
            DataSet DS = new DataSet();
            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
            DS = BL.SelectNotific(s, "NotificList",MdlAuto.StrAccYear);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                //for (int i = 0; i < row; i++)
                //{
                //    FlexGridSupSch.Rows.Add();
                //    FlexGridSupSch[i + 1, 1] = DS.Tables[0].Rows[i]["PType"].ToString();
                //    FlexGridSupSch[i + 1, 2] = DS.Tables[0].Rows[i]["cnt"].ToString();
                //   // FlexGridSupSch[i + 1, 3] = DS.Tables[0].Rows[i]["EnquiryDate"].ToString();
                
                //}
                FlexGridSupSch.DataSource = DS.Tables[0];
                FlexGridSupSch.AutoSizeCols();
                SW.SWRowHeaderNocomp(FlexGridSupSch);
            }
            FlexGridSupSch.AllowEditing = false;
        }
        public void ChangeRecord(String StrAction)
        {

            String StrFlagtype = "";
            if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }

        }
        private void FrmDocTypeRpt_Load(object sender, EventArgs e)
        {
            Fill();

            //Column checkboxCol = FlexGridSupSch.Cols[Approved];
            //checkboxCol.DataType = typeof(Boolean);
            //checkboxCol.Width = 75;

            //Column checkboxCol1 = FlexGridSupSch.Cols[Reject];
            //checkboxCol1.DataType = typeof(Boolean);
            //checkboxCol1.Width = 75;
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {

                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Update";


                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);

                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void InsertTable(string FlagType)
        {

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("docType", typeof(String)));
            DtData.Columns.Add(new DataColumn("docNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("docValue", typeof(String)));
            DtData.Columns.Add(new DataColumn("reqDateTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("isApproved", typeof(String)));
            DtData.Columns.Add(new DataColumn("apprDateTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("markAsNextLevelApproval", typeof(String)));
            DtData.Columns.Add(new DataColumn("CC", typeof(String)));
            DtData.Columns.Add(new DataColumn("ID", typeof(int)));
            DtData.Columns.Add(new DataColumn("C011_ID", typeof(String)));

            for (int i = 1; i < FlexGridSupSch.Rows.Count; i++)
            {
                if (Convert.ToBoolean(FlexGridSupSch[i, 8]) == true || Convert.ToBoolean(FlexGridSupSch[i, 9]) == true)
                {
                    String Approved = Convert.ToString(FlexGridSupSch[i, 8]);
                    String ChkApproved;
                    if (Approved == "True")
                    {
                        ChkApproved = "Y";
                    }
                    else
                    {
                        ChkApproved = "N";
                    }
                    String Approved1 = Convert.ToString(FlexGridSupSch[i, 9]);
                    String ChkApproved1;
                    if (Approved1 == "True")
                    {
                        ChkApproved1 = "Y";
                    }
                    else
                    {
                        ChkApproved1 = "N";
                    }

                    DRow = DtData.NewRow();
                    DRow["docType"] = Convert.ToString(FlexGridSupSch[i, 1]);
                    DRow["docNo"] = Convert.ToString(FlexGridSupSch[i, 2]);
                    DRow["docValue"] = Convert.ToString(FlexGridSupSch[i, 3]);
                    DRow["reqDateTime"] = Convert.ToString(FlexGridSupSch[i, 4]);
                    DRow["remarks"] = Convert.ToString(FlexGridSupSch[i, 5]);
                    DRow["isApproved"] = ChkApproved;
                    DRow["markAsNextLevelApproval"] = ChkApproved1;
                    DRow["CC"] = Convert.ToString(FlexGridSupSch[i, 10]);
                    DRow["ID"] = Convert.ToInt32(FlexGridSupSch[i, 11]);
                    DRow["C011_ID"] = Convert.ToString(FlexGridSupSch[i, 12]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;

                }
            }

            DtInsert = BL.DocApproval(DtAllocate, FlagType, MdlAuto.StrLoginEmployeeCode);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                Fill();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FlexGridSupSch_Click(object sender, EventArgs e)
        {
            int selectedRow = FlexGridSupSch.Row;
            string Type = Convert.ToString(FlexGridSupSch[selectedRow, 5]);
            if (FlexGridSupSch.Rows.Count > 0)
            {
                if (FlexGridSupSch.ColSel == 4)
                {
                    
                    if (Type == "Supplier Purchase Order")
                    {

                        String ReportName = Convert.ToString(FlexGridSupSch[selectedRow, 4]);
                        String PoNo = Convert.ToString(FlexGridSupSch[selectedRow, 1]);
                        if (ReportName == "Approved")
                        {
                            if (MessageBox.Show("Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                string TermsId = SW.SWGet_Name("TermsId", "Tbl_POSupplierTerms", "PoNo", Convert.ToString(PoNo));
                                if (TermsId != "" && TermsId != "0")
                                {
                                    FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoTransTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + PoNo + "')", "Bt", "", "", 0, "");
                                    frmrep1.Show();
                                }
                                else
                                {
                                    FrmRptView frmrep = new FrmRptView("Reports//SuppPoTrans.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + PoNo + "')", "Bt", "", "", 0, "");
                                    frmrep.Show();
                                }
                                Flage = 1;
                                SW.SWExecuteQuery("insert into Tbl_nodifiedscreens(Docno,DocType,Flage)values('" + PoNo + "','" + "Supplier Purchase Order" + "','" + Flage + "' )");
                            }
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "SupplierPO", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }
                        }
                        else
                        {
                            //String PoNo = Convert.ToString(FlexGridSupSch[selectedRow, 1]);
                            FrmPOSupplierGST Work1 = new FrmPOSupplierGST(PoNo);
                            Work1.Dock = DockStyle.None;
                            Work1.Location = new Point(1, 0);
                            Work1.StartPosition = FormStartPosition.CenterParent;
                            //Work1.Location = new System.Drawing.Point((CustEnquiry.ActiveForm.Location.X + CustEnquiry.ActiveForm.Width / 2) - (Work1.Width / 2), (CustEnquiry.ActiveForm.Location.Y + CustEnquiry.ActiveForm.Height / 2) - (Work1.Height / 2));
                            Work1.Show(CustEnquiry.ActiveForm);
                            Work1.call();
                            Work1.BringToFront();
                        }

                    }
                    else if (Type == "Supplier Purchase Order Amd")
                    {
                        String ReportName = Convert.ToString(FlexGridSupSch[selectedRow, 4]);
                        String PoNo = Convert.ToString(FlexGridSupSch[selectedRow, 1]);
                        if (ReportName == "Approved")
                        {
                            if (MessageBox.Show("Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                string TermsId = SW.SWGet_Name("TermsId", "Tbl_POSupplierTerms", "PoNo", Convert.ToString(PoNo));
                                //if (TermsId != "" && TermsId != "0")
                                //{
                                //    FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoTransTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + PoNo + "')", "Bt", "", "", 0, "");
                                //    frmrep1.Show();
                                //}
                                //else
                                //{
                                FrmRptView frmrep = new FrmRptView("Reports\\SuppPoAmend.rpt", ("({Tbl_POSupplierAmdHd.PoAmdNo} = '") + PoNo + "')", "Bt", "", "", 0, "");
                                    frmrep.Show();
                                //}
                                    SW.SWExecuteQuery("insert into Tbl_nodifiedscreens(Docno,DocType,Flage)values('" + PoNo + "','" + "Supplier Purchase Order Amd" + "','" + Flage + "' )");
                            }
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "SupplierPOAmd", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }
                        }
                    }
                    else if (Type == "Sub Contractor PO")
                    {
                        String ReportName = Convert.ToString(FlexGridSupSch[selectedRow, 4]);
                        String PoNo = Convert.ToString(FlexGridSupSch[selectedRow, 1]);
                        if (ReportName == "Approved")
                        {
                            if (MessageBox.Show("Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {

                                FrmRptView frmrep = new FrmRptView("Reports\\SubConPo.rpt", ("({Tbl_ScPoHd.PoNo} = '") + PoNo + "')", "Bt", "", "", 0, "");
                                frmrep.Show();
                         

                            }
                            SW.SWExecuteQuery("insert into Tbl_nodifiedscreens(Docno,DocType,Flage)values('" + PoNo + "','" + "Sub Contractor PO" + "','" + Flage + "' )");
                        }
                        FlexGridSupSch.DataSource = null;
                        FlexGridSupSch.Rows.Count = 1;
                        DataSet DS = new DataSet();
                        string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                        DS = BL.SelectNotific(s, "SCPO", MdlAuto.StrAccYear);
                        int row = DS.Tables[0].Rows.Count;
                        if (row > 0)
                        {
                            FlexGridSupSch.DataSource = DS.Tables[0];
                            FlexGridSupSch.AutoSizeCols();
                            SW.SWRowHeaderNocomp(FlexGridSupSch);
                        }
                    }
                    else if (Type == "Sub Contractor PO Amd")
                    {
                        String ReportName = Convert.ToString(FlexGridSupSch[selectedRow, 4]);
                        String PoNo = Convert.ToString(FlexGridSupSch[selectedRow, 1]);
                        if (ReportName == "Approved")
                        {
                            if (MessageBox.Show("Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                FrmRptView frmrep = new FrmRptView("Reports\\SCPoAmend.rpt", ("({Tbl_SubConPoAmdHD.SubConPoAmdNo} = '") + PoNo + "')", "Bt", "", "", 0, "");
                                frmrep.Show();
                                //}

                            }
                            SW.SWExecuteQuery("insert into Tbl_nodifiedscreens(Docno,DocType,Flage)values('" + PoNo + "','" + "Sub Contractor PO Amd" + "','" + Flage + "' )");
                        }
                        FlexGridSupSch.DataSource = null;
                        FlexGridSupSch.Rows.Count = 1;
                        DataSet DS = new DataSet();
                        string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                        DS = BL.SelectNotific(s, "SCPOAmd", MdlAuto.StrAccYear);
                        int row = DS.Tables[0].Rows.Count;
                        if (row > 0)
                        {
                            FlexGridSupSch.DataSource = DS.Tables[0];
                            FlexGridSupSch.AutoSizeCols();
                            SW.SWRowHeaderNocomp(FlexGridSupSch);
                        }
                    }
                  
                }
                //else if (Type == "Receiving Inspection Pending(Supplier)")
                //{
                //    String Itemcode = Convert.ToString(FlexGridSupSch[selectedRow, 4]);
                //    String PoNo = Convert.ToString(FlexGridSupSch[selectedRow, 1]);

                //    FrmRecInsp RecInsp = new FrmRecInsp(PoNo, Itemcode);
                //    RecInsp.Dock = DockStyle.None;
                //    RecInsp.Location = new Point(1, 0);
                //    RecInsp.StartPosition = FormStartPosition.CenterParent;
                //    RecInsp.Show();
                //    RecInsp.BringToFront();
                //}
                //else if (Type == "SC Inspection Pending")
                //{
                //    String Itemcode = Convert.ToString(FlexGridSupSch[selectedRow, 4]);
                //    String PoNo = Convert.ToString(FlexGridSupSch[selectedRow, 1]);

                //    FrmSCInsp RecInsp = new FrmSCInsp(PoNo, Itemcode);
                //    RecInsp.Dock = DockStyle.None;
                //    RecInsp.Location = new Point(1, 0);
                //    RecInsp.StartPosition = FormStartPosition.CenterParent;
                //    RecInsp.Show();
                //    RecInsp.BringToFront();
                //}
                //else if (Type == "Inprocess Inspection Pending")
                //{
                //    String Itemcode = Convert.ToString(FlexGridSupSch[selectedRow, 3]);
                //    String PoNo = Convert.ToString(FlexGridSupSch[selectedRow, 1]);

                //    FrmInpInsp RecInsp = new FrmInpInsp(PoNo, Itemcode);
                //    RecInsp.Dock = DockStyle.None;
                //    RecInsp.Location = new Point(1, 0);
                //    RecInsp.StartPosition = FormStartPosition.CenterParent;
                //    RecInsp.Show();
                //    RecInsp.BringToFront();
                //}
            }    
                
        }

        private void FlexGridSupSch_CellChecked(object sender, RowColEventArgs e)
        {
            //int current = FlexGridSupSch.Row;
            //if (FlexGridSupSch.ColSel == 8)
            //{
            //    if (Convert.ToBoolean(FlexGridSupSch[current, 8]) == true)
            //    {
            //        FlexGridSupSch[current, 9] = false;
            //    }
            //}

            //if (FlexGridSupSch.ColSel == 9)
            //{
            //    if (Convert.ToBoolean(FlexGridSupSch[current, 9]) == true)
            //    {
            //        FlexGridSupSch[current, 8] = false;
            //    }
            //}
        }

        private void FlexGridSupSch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode.Equals(Keys.Enter))
                {
                    if (FlexGridSupSch.RowSel >= 0)
                    {
                        int selectedRow = FlexGridSupSch.Row;
                        string Type = Convert.ToString(FlexGridSupSch[selectedRow, 1]);
                        if (Type == "Customer Employee Assigning")
                        {

                            //String IndentNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);

                            CustomerEnquiryAssigning PurIndent = new CustomerEnquiryAssigning();
                            PurIndent.Dock = DockStyle.None;
                            PurIndent.Location = new Point(1, 0);
                            PurIndent.StartPosition = FormStartPosition.CenterParent;
                            PurIndent.Show();
                            PurIndent.BringToFront();
                            // this.Close();
                        }
                        else if (Type == "Customer Quotation Notification")
                        {
                            CustomerQuotationNotification PurIndent = new CustomerQuotationNotification();
                            PurIndent.Dock = DockStyle.None;
                            PurIndent.Location = new Point(1, 0);
                            PurIndent.StartPosition = FormStartPosition.CenterParent;
                            PurIndent.Show();
                            PurIndent.BringToFront();
                        }
                        else if (Type == "Supplier Purchase Order")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "SupplierPO", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }
                        }
                        else if (Type == "Supplier Purchase Order Amd")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "SupplierPOAmd", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }
                        }
                        else if (Type == "Sub Contractor PO")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "SCPO", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }
                        }
                        else if (Type == "Sub Contractor PO Amd")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "SCPOAmd", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }
                        }
                        else if (Type == "Receiving Inspection Pending(Supplier)")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "SupplierInsp", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }
                        }
                        else if (Type == "SC Inspection Pending")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "SCInsp", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }
                        }
                        else if (Type == "Inprocess Inspection Pending")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "InprocessInsp", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }
                        }
                        else if (Type == "Final Inspection Pending")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "FinalInsp", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }
                        }
                        else if (Type == "BOM Process Pending")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "BOM", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }

                        }
                        else if (Type == "Flow Process Pending")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "Flow", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }

                        }
                        else if (Type == "Pending Drawing Approval")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "Drawing", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }

                        }
                        else if (Type == "Pending QAP Approval")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "QAP", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }

                        }
                        else if (Type == "Material issue Pending")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "MaterialissuePending", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }
                        }
                        else if (Type == "Po Approved")
                        {
                            FlexGridSupSch.DataSource = null;
                            FlexGridSupSch.Rows.Count = 1;
                            DataSet DS = new DataSet();
                            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            DS = BL.SelectNotific(s, "PoApproved", MdlAuto.StrAccYear);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                FlexGridSupSch.DataSource = DS.Tables[0];
                                FlexGridSupSch.AutoSizeCols();
                                SW.SWRowHeaderNocomp(FlexGridSupSch);
                            }
                        }
                   
                        //if (Type == "1116")
                        //{

                        //    String DocNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                        //    this.Close();
                        //    FrmApprovalRequest AppReq = new FrmApprovalRequest(DocNo);
                        //    AppReq.Dock = DockStyle.None;
                        //    AppReq.Location = new Point(1, 0);
                        //    AppReq.StartPosition = FormStartPosition.CenterParent;
                        //    AppReq.Show();
                        //    AppReq.call();
                        //    AppReq.BringToFront();
                        //    //this.Close();

                        //}
                        //else if (Type == "1111")
                        //{

                        //    String EntryNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                        //    this.Close();
                        //    FrmCaliEntry CE = new FrmCaliEntry(EntryNo);
                        //    CE.Dock = DockStyle.None;
                        //    CE.Location = new Point(1, 0);
                        //    CE.StartPosition = FormStartPosition.CenterParent;
                        //    CE.Show();
                        //    CE.call();
                        //    CE.BringToFront();
                        //    //this.Close();

                        //}

                        //  this.Close();
                        //

                    }
                    FlexGridSupSch.AllowEditing = false;
                }

                else if (e.KeyCode == Keys.Back)
                {
                    Fill();
                    FlexGridSupSch.AllowEditing = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGridSupSch_MouseClick(object sender, MouseEventArgs e)
        {
            if (FlexGridSupSch.MouseRow > 0)
            {
                int selectedRow = FlexGridSupSch.Row;
                string Type = Convert.ToString(FlexGridSupSch[selectedRow, 1]);
                if (Type == "Customer Employee Assigning")
                {
                    //String IndentNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    CustomerEnquiryAssigning PurIndent = new CustomerEnquiryAssigning();
                    PurIndent.Dock = DockStyle.None;
                    PurIndent.Location = new Point(1, 0);
                    PurIndent.StartPosition = FormStartPosition.CenterParent;
                    PurIndent.Show();
                    PurIndent.BringToFront();
                }
                else if (Type == "Customer Quotation Notification")
                {
                    CustomerQuotationNotification PurIndent = new CustomerQuotationNotification();
                    PurIndent.Dock = DockStyle.None;
                    PurIndent.Location = new Point(1, 0);
                    PurIndent.StartPosition = FormStartPosition.CenterParent;
                    PurIndent.Show();
                    PurIndent.BringToFront();
                }
                else if (Type == "BOM Process Pending")
                {
                    FlexGridSupSch.DataSource = null;
                    FlexGridSupSch.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectNotific(s, "BOM", MdlAuto.StrAccYear);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FlexGridSupSch.DataSource = DS.Tables[0];
                        FlexGridSupSch.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }

                }
                else if (Type == "Supplier Purchase Order")
                {
                    FlexGridSupSch.DataSource = null;
                    FlexGridSupSch.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectNotific(s, "SupplierPO", MdlAuto.StrAccYear);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FlexGridSupSch.DataSource = DS.Tables[0];
                        FlexGridSupSch.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }
                }
                else if (Type == "Supplier Purchase Order Amd")
                {
                    FlexGridSupSch.DataSource = null;
                    FlexGridSupSch.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectNotific(s, "SupplierPOAmd", MdlAuto.StrAccYear);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FlexGridSupSch.DataSource = DS.Tables[0];
                        FlexGridSupSch.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }
                }
                else if (Type == "Receiving Inspection Pending(Supplier)")
                {
                    FlexGridSupSch.DataSource = null;
                    FlexGridSupSch.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectNotific(s, "SupplierInsp", MdlAuto.StrAccYear);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FlexGridSupSch.DataSource = DS.Tables[0];
                        FlexGridSupSch.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }
                }
                else if (Type == "Sub Contractor PO")
                {
                    FlexGridSupSch.DataSource = null;
                    FlexGridSupSch.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectNotific(s, "SCPO", MdlAuto.StrAccYear);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FlexGridSupSch.DataSource = DS.Tables[0];
                        FlexGridSupSch.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }
                }
                else if (Type == "Vendor Item Mapping")
                {
                    FlexGridSupSch.DataSource = null;
                    FlexGridSupSch.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectNotific(s, "VendorItemMapping", MdlAuto.StrAccYear);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FlexGridSupSch.DataSource = DS.Tables[0];
                        FlexGridSupSch.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }
                }
                else if (Type == "Sub Contractor PO Amd")
                {
                    FlexGridSupSch.DataSource = null;
                    FlexGridSupSch.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectNotific(s, "SCPOAmd", MdlAuto.StrAccYear);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FlexGridSupSch.DataSource = DS.Tables[0];
                        FlexGridSupSch.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }
                }
                else if (Type == "Flow Process Pending")
                {
                    FlexGridSupSch.DataSource = null;
                    FlexGridSupSch.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectNotific(s, "Flow", MdlAuto.StrAccYear);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FlexGridSupSch.DataSource = DS.Tables[0];
                        FlexGridSupSch.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }

                }
                else if (Type == "Pending Drawing Approval")
                {
                    FlexGridSupSch.DataSource = null;
                    FlexGridSupSch.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectNotific(s, "Drawing", MdlAuto.StrAccYear);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FlexGridSupSch.DataSource = DS.Tables[0];
                        FlexGridSupSch.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }

                }
                else if (Type == "Pending QAP Approval")
                {
                    FlexGridSupSch.DataSource = null;
                    FlexGridSupSch.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectNotific(s, "QAP", MdlAuto.StrAccYear);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FlexGridSupSch.DataSource = DS.Tables[0];
                        FlexGridSupSch.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }

                }
                else if (Type == "Material issue Pending")
                {
                    FlexGridSupSch.DataSource = null;
                    FlexGridSupSch.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectNotific(s, "MaterialissuePending", MdlAuto.StrAccYear);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FlexGridSupSch.DataSource = DS.Tables[0];
                        FlexGridSupSch.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }
                }


                else if (Type == "Po Approved")
                {
                    FlexGridSupSch.DataSource = null;
                    FlexGridSupSch.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectNotific(s, "PoApproved", MdlAuto.StrAccYear);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FlexGridSupSch.DataSource = DS.Tables[0];
                        FlexGridSupSch.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlexGridSupSch);
                    }
                }
            }
        }
    }
}
