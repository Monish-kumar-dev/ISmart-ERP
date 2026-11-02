using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmCFT : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataSet dt1 = new DataSet();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        String FilePath = "";


        public FrmCFT()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPrepared.Text = MdlAuto.StrUserName;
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

        protected void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_NPDCFTHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtAEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtAEntryDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_NPDCFTHd where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", con);
                SDA.Fill(DS, "Tbl_NPDCFTHd");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    if (DS.Tables[0].Rows[0]["IncNo"] == DBNull.Value)
                    {
                        IncNo = 1;
                    }
                    else
                    {
                        IncNo = Convert.ToInt32(DS.Tables[0].Rows[0]["IncNo"].ToString()) + 1;
                    }
                }
                TxtAEntryNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
            }
        }

        public void Callsearch(string _strOpt)
        {
           // String StrSql, Where = "Where";
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch(" Select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //SW.SWComSearch("CFT", "CFTLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;

                case "Part":
                    SW.SWComSearch("select distinct a.ItemCode,b.ItemName,a.CustomerCode,c.CustomerName from Tbl_NpdPartMaster a,Tbl_ItemHd b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and a.CustomerCode=c.CustomerCode", "Part", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Customer":
                    SW.SWComSearch("select Distinct CustomerCode,CustomerName  From Tbl_NPDCFTHd", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                //case "Customer1":
                //    SW.SWComSearch("select Distinct CustomerCode,CustomerName  From Tbl_Customer", "Customer1", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
                //////case "Customer1":
                //////    SW.SWComSearch("select Distinct a.CustomerCode,b.CustomerName  From Tbl_NpdPartMaster a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and a.ItemCode='" + TxtAPartNo.Text + "' ", "Customer1", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //////    break;

                case "SLocation":
                    SW.SWComSearch("SELECT DISTINCT A.LocationCode,B.LocationName FROM Tbl_NPDCFTHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Employee":
                    SW.SWComSearch("select distinct a.EmployeeName,b.DepartmentName,c.DesignationName from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c where a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode", "Employee", "a.EmployeeName", "b.DepartmentName", this, "where", "Employee Name", "Department Name", "Asc", "c.DesignationName", "Designation Name", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "EPartNo":

                    string str2 = "Select distinct a.PartNo,a.PartName from [Tbl_NPDCFTHd] A where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";

                    if (TxtELocation.Text != "")
                    {
                        str2 = str2 + " and" + " " + "a.LocationCode=" + "'" + TxtELocation.Text + "'";
                    }
                    if (TxtECustomerCode.Text != "")
                    {
                        str2 = str2 + "and" + " " + "a.CustomerCode=" + "'" + TxtECustomerCode.Text + "'";
                    }
                    if (TxtSEntryNo.Text != "")
                    {
                        str2 = str2 + "and" + " " + "a.CFTNo=" + "'" + TxtSEntryNo.Text + "'";
                    }
                    SW.SWComSearch(str2, "EPartNo", "a.PartNo", "a.PartName", this, "where", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;


                case "ECustomerCode":

                    string str3 = "Select distinct a.CustomerCode,a.CustomerName from [Tbl_NPDCFTHd] A where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";

                    if (TxtELocation.Text != "")
                    {
                        str3 = str3 + " and" + " " + "a.LocationCode=" + "'" + TxtELocation.Text + "'";
                    }
                    if (TxtEPartNo.Text != "")
                    {
                        str3 = str3 + "and" + " " + "a.PartNo=" + "'" + TxtEPartNo.Text + "'";
                    }
                    if (TxtSEntryNo.Text != "")
                    {
                        str3 = str3 + "and" + " " + "a.CFTNo=" + "'" + TxtSEntryNo.Text + "'";
                    }
                    SW.SWComSearch(str3, "ECustomerCode", "a.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "EntryNo":
                    string str4 = " Select distinct CFTNo,CFTDate from Tbl_NPDCFTHd where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ";


                    if (TxtELocation.Text != "")
                    {
                        str4 = str4 + " and" + " " + "LocationCode=" + "'" + TxtELocation.Text + "'";
                    }
                    if (TxtEPartNo.Text != "")
                    {
                        str4 = str4 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                    }
                    if (TxtECustomerCode.Text != "")
                    {
                        str4 = str4 + "and" + " " + "CustomerCode=" + "'" + TxtECustomerCode.Text + "'";
                    }

                    SW.SWComSearch(str4, "EntryNo", "CFTNo", "", this, "where", "CFT No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                    //SW.SWComSearch(" Select distinct APQPNo from  Tbl_NPDAPQPHd ", "APQPNo", "APQPNo", "", this, "", "APQP No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //SW.SWComSearch("APQP", "APQPLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;

                case "ApprovedBy":
                    SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            int selectedRow = FlexGrdACFT.Row;
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtALocationCode.Text = FrmView.listvar;
                    TxtALocationName.Text = FrmView.ListSubVar;
                    break;

             case "Part":
                    TxtAPartNo.Text = FrmView.listvar;
                    TxtAPartName.Text = FrmView.ListSubVar;
                    TxtACustomerCode.Text = FrmView.ListSubVar1;
                    TxtACustomerName.Text = FrmView.ListSubVar2;
                    break;
             case "ECustomerCode":
                    TxtECustomerCode.Text = FrmView.listvar;
                    TxtECustomerName.Text = FrmView.ListSubVar;
                    break;


             case "EPartNo":
                    TxtEPartNo.Text = FrmView.listvar;
                    TxtEPartName.Text = FrmView.ListSubVar;
                    break;
    
                case "Customer":
                    TxtECustomerCode.Text = FrmView.listvar;
                    TxtECustomerName.Text = FrmView.ListSubVar;
                    break;

                //case "Customer1":
                //    TxtACustomerCode.Text = FrmView.listvar;
                //    TxtACustomerName.Text = FrmView.ListSubVar;
                //    break;

                case "SLocation":
                    TxtELocation.Text = FrmView.listvar;
                    TxtELocationName.Text = FrmView.ListSubVar;
                    break;

                case "EntryNo":
                    TxtSEntryNo.Text = FrmView.listvar;
                    break;

                case "Employee":
                    FlexGrdACFT[selectedRow, 1] = FrmView.listvar;
                    FlexGrdACFT[selectedRow, 2] = FrmView.ListSubVar;
                    FlexGrdACFT[selectedRow, 3] = FrmView.ListSubVar1;
                    break;

                case "ApprovedBy":
                    TxtApproved.Text = FrmView.ListSubVar;
                    //TxtCustomerName.Text = FrmView.ListSubVar;
                    break;

            }
        }

        public void ChangeRecord(String StrAction)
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

        private void InsertTable(String FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataRow DRow1 = null;
            string com = TxtALocationCode.Text + TxtAEntryNo.Text + '/' + TxtAAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("DepartmentCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("DesignationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Responsibilities", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FlexGrdACFT.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                //FlexGrdACFT[i + 1, 5] = Convert.ToString(com);
                DRow["EmployeeCode"] = Convert.ToString(FlexGrdACFT[i + 1, 1]);
                DRow["DepartmentCode"] = Convert.ToString(FlexGrdACFT[i + 1, 2]);
                DRow["DesignationCode"] = Convert.ToString(FlexGrdACFT[i + 1, 3]);
                DRow["Responsibilities"] = Convert.ToString(FlexGrdACFT[i + 1, 4]);
                DRow["Remarks"] = Convert.ToString(FlexGrdACFT[i + 1, 5]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ContactPerson", typeof(string)));
            DtData1.Columns.Add(new DataColumn("DepartmentName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Designation", typeof(string)));
            DtData1.Columns.Add(new DataColumn("EmailId", typeof(string)));
            DtData1.Columns.Add(new DataColumn("PhoneNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ExtensionNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("MobileNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("FaxNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdCustCFT.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["EntryNo"] = Convert.ToString(com);
                DRow1["ContactPerson"] = Convert.ToString(GrdCustCFT[i + 1, 1]);
                DRow1["DepartmentName"] = Convert.ToString(GrdCustCFT[i + 1, 2]);
                DRow1["Designation"] = Convert.ToString(GrdCustCFT[i + 1, 3]);
                DRow1["EmailId"] = Convert.ToString(GrdCustCFT[i + 1, 4]);
                DRow1["PhoneNo"] = Convert.ToString(GrdCustCFT[i + 1, 5]);
                DRow1["ExtensionNo"] = Convert.ToString(GrdCustCFT[i + 1, 6]);
                DRow1["MobileNo"] = Convert.ToString(GrdCustCFT[i + 1, 7]);
                DRow1["FaxNo"] = Convert.ToString(GrdCustCFT[i + 1, 8]);
                DRow1["SINo"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

            String IncNo1;

            IncNo1 = TxtAEntryNo.Text.Substring(0, 5);

            DtInsert = BL.InsertNPDCFT(TxtALocationCode.Text + TxtAEntryNo.Text + '/' + TxtAAccYear.Text,TxtAEntryDate.Text, TxtALocationCode.Text, TxtAAccYear.Text, IncNo1, TxtACustomerCode.Text, TxtACustomerName.Text,
            TxtAPartNo.Text, TxtAPartName.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, FlagType, DtAllocate1,TxtPrepared.Text,TxtApproved.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlexGrdACFT.Rows.Count = 1;
                FlexGrdACFT.Rows.Count = 2;
                GrdCustCFT.Rows.Count = 1; 
               GrdCustCFT.Rows.Count = 2;
                //FlexGrdACFT.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("NPD", "CFT");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                sShow();
                FillGrid();
                SW.AccyearValidation(TxtFromDt, TxtToDt, DTPFromDt, DTPToDt);
                TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CodeGen();
                TxtPrepared.Text = MdlAuto.StrUserName;
               // GrdDc.Rows.Count = 2;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }



        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                //TheReader.Close();
                //con.Close();
                //TxtSEmployeeCode.Focus();
            }
        }

        private void FillGridGet()
        {
            DataTable Filldt = new DataTable();
            FlexGrdECFT.Rows.Count = 1;

            sShow();
            Filldt = BL.selectNPDCFT("Get", TxtELocation.Text, TxtSEntryNo.Text, MdlAuto.StrAccYear, TxtEPartNo.Text, TxtECustomerCode.Text, "", "");


            // FlexGrdPurIndNo.Rows.Count = 1;
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexGrdECFT.Rows.Add();
                    //FlexGrdECFT[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                    FlexGrdECFT[i + 1, 1] = Filldt.Rows[i]["LocationCode"].ToString();
                    FlexGrdECFT[i + 1, 2] = Filldt.Rows[i]["CFTNo"].ToString();
                    FlexGrdECFT[i + 1, 3] = Convert.ToDateTime(Filldt.Rows[i]["CFTDate"]).ToString("dd/MM/yyyy");
                    FlexGrdECFT[i + 1, 4] = Filldt.Rows[i]["PartNo"].ToString();
                    FlexGrdECFT[i + 1, 5] = SW.SWGet_Name("PartName", "Tbl_NPDCFTHd", "CFTNo", Filldt.Rows[i]["CFTNo"].ToString());
                    FlexGrdECFT[i + 1, 6] = Filldt.Rows[i]["CustomerCode"].ToString();
                    FlexGrdECFT[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());

                }
                SW.SWRowHeaderNocomp(FlexGrdECFT);
            }
        }


        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            FlexGrdECFT.Rows.Count = 1;

            sShow();
            Filldt = BL.selectNPDCFT("FillGrid", "", "",  MdlAuto.StrAccYear, "", "","","");


            // FlexGrdPurIndNo.Rows.Count = 1;
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexGrdECFT.Rows.Add();
                    FlexGrdECFT[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                    FlexGrdECFT[i + 1, 1] = Filldt.Rows[i]["LocationCode"].ToString();
                    FlexGrdECFT[i + 1, 2] = Filldt.Rows[i]["CFTNo"].ToString();
                    FlexGrdECFT[i + 1, 3] = Convert.ToDateTime(Filldt.Rows[i]["CFTDate"]).ToString("dd/MM/yyyy");
                    FlexGrdECFT[i + 1, 4] = Filldt.Rows[i]["PartNo"].ToString();
                    FlexGrdECFT[i + 1, 5] = SW.SWGet_Name("PartName", "Tbl_NPDCFTHd", "CFTNo", Filldt.Rows[i]["CFTNo"].ToString());
                    FlexGrdECFT[i + 1, 6] = Filldt.Rows[i]["CustomerCode"].ToString();
                    FlexGrdECFT[i + 1, 7] = Filldt.Rows[i]["CustomerName"].ToString();
                        
                
                }
            }
            SW.SWRowHeaderNoComp(FlexGrdECFT);
        }

        private void TxtAAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAEntryDate_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAEntryDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtALocationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtALocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtALocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmCFT");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAEntryDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label41, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAEntryDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtAEntryDate.Text != "")
                {
                    if (TxtAEntryDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtAEntryDate.Text);
                        TxtAEntryDate.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCFT_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtALocationCode.Focus();
                CodeGen();
                SW.SWRowHeaderNocomp(FlexGrdACFT);
                SW.SWRowHeaderNocomp(FlexGrdECFT);

                SW.SetFunctionalrights("NPD", "CFT");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
               // FillGrid();
                TxtALocationCode.Focus();
                SW.SWRowHeaderNocomp(GrdCustCFT);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void GrdType_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FlexGrdECFT.Row;
                if (FlexGrdECFT.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FlexGrdECFT[selectedRow, 1]) != "")
                        {
                            if (FlexGrdECFT.ColSel == 8)
                            {
                                SW.SetFunctionalrights("NPD", "CFT");
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FlexGrdECFT[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtAEntryNo.Text = sps[0];
                                TxtAAccYear.Text = sps[1];
                                DisplayHeaderTable(Convert.ToString(FlexGrdECFT[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(FlexGrdECFT[selectedRow, 1]));
                                TbCtrlAPQP.SelectedTab = Add;
                                TxtAPartNo.Focus();
                                SW.SWFormButtonStatus(this, "Update");
                                TxtPrepared.Text = MdlAuto.StrUserName;
                            }
                            else if (FlexGrdECFT.ColSel == 6)
                            {
                                SW.SetFunctionalrights("NPD", "CFT");
                                StrAction = "Delete";
                                string CFTNo = Convert.ToString(FlexGrdECFT[selectedRow, 1]);
                                string TblCFTNo = SW.SWGet_Name("CFTNo", "Tbl_NPDCFTHd", "CFTNo", CFTNo);
                                if (CFTNo == TblCFTNo)
                                {
                                    //if (SW.ChkReverseData("This DC No", "Tbl_InvoiceDt1", "DCNo", Convert.ToString(FlexGrdECFT[selectedRow, 1]), "", "", "Invoice"))
                                    // {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        DataTable DeleteDtData = new DataTable();
                                        string sp = (Convert.ToString(FlexGrdECFT[selectedRow, 1]));
                                        string[] sps;
                                        sps = sp.Split("/".ToCharArray());
                                        TxtAEntryNo.Text = sps[0];
                                        TxtAAccYear.Text = sps[1];
                                        DisplayHeaderTable(Convert.ToString(FlexGrdECFT[selectedRow, 1]));
                                        DisplayDtTable(Convert.ToString(FlexGrdECFT[selectedRow, 1]));
                                        ChangeRecord(StrAction);
                                        ClearControl();
                                        FillGrid();
                                        SW.SetFunctionalrights("NPD", "CFT");
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPrepared.Text = MdlAuto.StrUserName;
                                    }
                                    //}
                                }
                                else
                                {
                                    MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FillGrid();
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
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

        public void DisplayDtTable(string EntryNo)
        {

            DataTable DT = new DataTable();
            FlexGrdACFT.Rows.Count = 1;
            DT = BL.selectNPDCFT("SelectDt", "",EntryNo, "", "", "", "", "");
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                FlexGrdACFT.Rows.Add();
                FlexGrdACFT[i + 1, 1] = DT.Rows[i]["EmployeeCode"].ToString();
                FlexGrdACFT[i + 1, 2] = DT.Rows[i]["DepartmentCode"].ToString();
                FlexGrdACFT[i + 1, 3] = DT.Rows[i]["DesignationCode"].ToString();
                FlexGrdACFT[i + 1, 4] = DT.Rows[i]["Responsibilities"].ToString();
                //FlexGrdACFT[i + 1, 5] = DT.Rows[i]["Remarks"].ToString();

                SW.SWRowHeaderNocomp(FlexGrdACFT);
            }


        }

        public void DisplayDtTable1(string EntryNo)
        {

            DataTable DT = new DataTable();
            GrdCustCFT.Rows.Count = 1;
            DT = BL.selectNPDCFT("CustCFT", "", EntryNo, "", "", "", "", "");
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                GrdCustCFT.Rows.Add();
                GrdCustCFT[i + 1, 1] = DT.Rows[i]["ContactPerson"].ToString();
                GrdCustCFT[i + 1, 2] = DT.Rows[i]["DepartmentName"].ToString();
                GrdCustCFT[i + 1, 3] = DT.Rows[i]["Designation"].ToString();
                GrdCustCFT[i + 1, 4] = DT.Rows[i]["EmailId"].ToString();
                GrdCustCFT[i + 1, 5] = DT.Rows[i]["PhoneNo"].ToString();
                GrdCustCFT[i + 1, 6] = DT.Rows[i]["ExtensionNo"].ToString();
                GrdCustCFT[i + 1, 7] = DT.Rows[i]["MobileNo"].ToString();
                GrdCustCFT[i + 1, 8] = DT.Rows[i]["FaxNo"].ToString();

                SW.SWRowHeaderNocomp(FlexGrdACFT);
            }


        }

        public void DisplayHeaderTable(String CFTNo)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectNPDCFT("SelectHd", "", CFTNo, "", "", "", "", "");
                if (DS.Rows.Count > 0)
                {

                    TxtELocation.Text = DS.Rows[0]["LocationCode"].ToString();
                    TxtALocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtELocation.Text);
                    TxtAAccYear.Text = DS.Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Rows[0]["CFTDate"]) == "")
                    {
                        TxtAEntryDate.Text = "";
                    }
                    else
                    {
                        TxtAEntryDate.Text = (Convert.ToDateTime(DS.Rows[0]["CFTDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtACustomerCode.Text = DS.Rows[0]["CustomerCode"].ToString();
                    TxtACustomerName.Text = DS.Rows[0]["CustomerName"].ToString();
                    TxtAPartNo.Text = DS.Rows[0]["PartNo"].ToString();
                    TxtAPartName.Text = DS.Rows[0]["PartName"].ToString();
                    TxtALocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                    TxtPrepared.Text = DS.Rows[0]["PreparedBy"].ToString();
                    TxtApproved.Text = DS.Rows[0]["ApprovedBy"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ClearControl()
        {
            TxtALocationCode.Clear();
            TxtALocationName.Clear();
            TxtAEntryNo.Clear();
            TxtAEntryDate.Clear();
            TxtAPartNo.Clear();
            TxtAPartName.Clear();
            TxtACustomerCode.Clear();
            TxtACustomerName.Clear();
            TxtAAccYear.Clear();
            TxtFromDt.Clear();
            TxtToDt.Clear();
        }

        private void sShow()
        {
            //if (TxtELocation.Text == "")
            //{
            //    TxtELocation.ForeColor = Color.Gray;
            //    TxtELocation.Text = "Press F1 For Choose";
            //    this.TxtELocation.Leave += new System.EventHandler(this.TxtELocation_Leave);
            //    this.TxtELocation.Enter += new System.EventHandler(this.TxtELocation_Enter);
            //}
            //if (TxtEPartNo.Text == "")
            //{
            //    TxtEPartNo.ForeColor = Color.Gray;
            //    TxtEPartNo.Text = "Press F1 For Choose";
            //    this.TxtEPartNo.Leave += new System.EventHandler(this.TxtEPartNo_Leave);
            //    this.TxtEPartNo.Enter += new System.EventHandler(this.TxtEPartNo_Enter);
            //}
            //if (TxtECustomerCode.Text == "")
            //{
            //    TxtECustomerCode.ForeColor = Color.Gray;
            //    TxtECustomerCode.Text = "Press F1 For Choose";
            //    this.TxtECustomerCode.Leave += new System.EventHandler(this.TxtECustomerCode_Leave);
            //    this.TxtECustomerCode.Enter += new System.EventHandler(this.TxtECustomerCode_Enter);
            //}
        }

        private void AddShow()
        {
            //if (TxtALocationCode.Text == "")
            //{
            //    TxtALocationCode.ForeColor = Color.Gray;
            //    TxtALocationCode.Text = "Press F1 For Choose";
            //    this.TxtALocationCode.Leave += new System.EventHandler(this.TxtALocationCode_Leave);
            //    this.TxtALocationCode.Enter += new System.EventHandler(this.TxtALocationCode_Enter);
            //}
            //if (TxtEPartNo.Text == "")
            //{
            //    TxtAPartNo.ForeColor = Color.Gray;
            //    TxtAPartNo.Text = "Press F1 For Choose";
            //    this.TxtAPartNo.Leave += new System.EventHandler(this.TxtAPartNo_Leave);
            //    this.TxtAPartNo.Enter += new System.EventHandler(this.TxtAPartNo_Enter);
            //}
            //if (TxtACustomerCode.Text == "")
            //{
            //    TxtACustomerCode.ForeColor = Color.Gray;
            //    TxtACustomerCode.Text = "Press F1 For Choose";
            //    this.TxtACustomerCode.Leave += new System.EventHandler(this.TxtACustomerCode_Leave);
            //    this.TxtACustomerCode.Enter += new System.EventHandler(this.TxtACustomerCode_Enter);
            //}
        }

        private void FrmCFT_Activated(object sender, EventArgs e)
        {

            String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "PurchaseIndent", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "PurchaseIndent", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }

        }

        private void FrmCFT_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("CFT", "CFT");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmCFT_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }


        private void TxtELocation_Leave(object sender, EventArgs e)
        {
            //if (TxtELocation.Text.Length == 0)
            //{
            //    TxtELocation.Text = "Press F1 For Choose";
            //    TxtELocation.ForeColor = Color.Gray;
            //}

        }

        private void TxtELocation_Enter(object sender, EventArgs e)
        {
            //if (TxtELocation.Text.Length == 0)
            //{
            //    TxtELocation.Text = "Press F1 For Choose";
            //    TxtELocation.ForeColor = Color.Gray;
            //}

        }

        private void TxtEPartNo_Leave(object sender, EventArgs e)
        {
            //if (TxtEPartNo.Text.Length == 0)
            //{
            //    TxtEPartNo.Text = "Press F1 For Choose";
            //    TxtEPartNo.ForeColor = Color.Gray;
            //}

        }

        private void TxtEPartNo_Enter(object sender, EventArgs e)
        {
        //    if (TxtEPartNo.Text.Length == 0)
        //    {
        //        TxtEPartNo.Text = "Press F1 For Choose";
        //        TxtEPartNo.ForeColor = Color.Gray;
        //    }

        }

        private void TxtECustomerCode_Enter(object sender, EventArgs e)
        {
            //if (TxtECustomerCode.Text.Length == 0)
            //{
            //    TxtECustomerCode.Text = "Press F1 For Choose";
            //    TxtECustomerCode.ForeColor = Color.Gray;
            //}
        }

        private void TxtECustomerCode_Leave(object sender, EventArgs e)
        {
            //if (TxtECustomerCode.Text.Length == 0)
            //{
            //    TxtECustomerCode.Text = "Press F1 For Choose";
            //    TxtECustomerCode.ForeColor = Color.Gray;
            //}
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            SFill("Process");
            ClearControl();
            sShow();
        }

        private void SFill(String Event)
        {
            DataTable Filldt = new DataTable();
            FlexGrdECFT.Rows.Count = 1;
            if (Event == "Process")
            {
                Filldt = BL.selectNPDCFT("FillGrid",TxtALocationCode.Text, TxtAEntryNo.Text,MdlAuto.StrAccYear, TxtAPartNo.Text,TxtACustomerCode.Text,TxtFromDt.Text, TxtToDt.Text);
            }
            else
            {
                Filldt = BL.selectNPDCFT("FillGrid", "", "", MdlAuto.StrAccYear, "", "", "", "");
            }
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexGrdECFT.Rows.Add();
                    FlexGrdECFT[i + 1, 1] = Filldt.Rows[i]["PurchaseIndentNo"].ToString();
                    FlexGrdECFT[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["PurchaseIndentDate"]).ToString("dd/MM/yyyy");
                    FlexGrdECFT[i + 1, 3] = Filldt.Rows[i]["EmployeeCode"].ToString();
                    FlexGrdECFT[i + 1, 4] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Filldt.Rows[i]["EmployeeCode"].ToString());
                    FlexGrdECFT[i + 1, 5] = Filldt.Rows[i]["DepartmentCode"].ToString();
                    FlexGrdECFT[i + 1, 6] = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", Filldt.Rows[i]["DepartmentCode"].ToString());
                    FlexGrdECFT[i + 1, 7] = Filldt.Rows[i]["LocationCode"].ToString();
                    FlexGrdECFT[i + 1, 8] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Filldt.Rows[i]["LocationCode"].ToString());

                }
                SW.SWRowHeaderNocomp(FlexGrdECFT);

            }
        }

        private void DTPFromDt_ValueChanged(object sender, EventArgs e)
        {
            if (DTPFromDt.Text != "")
            {
                TxtFromDt.Text = Convert.ToDateTime(DTPFromDt.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTPToDt_ValueChanged(object sender, EventArgs e)
        {
            if (DTPToDt.Text != "")
            {
                TxtToDt.Text = Convert.ToDateTime(DTPToDt.Text).ToString("dd/MM/yyyy");
            }
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            sShow();
            SFill("Show");
            SW.AccyearValidation(TxtFromDt, TxtToDt, DTPFromDt, DTPToDt);
            DTPFromDt.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));

        }

        private void button1_Click(object sender, EventArgs e)
        {
            ClearControl();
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
                    //if (SW.ChkReverseData("This DC No", "Tbl_InvoiceDt1", "DCNo", Convert.ToString(TxtLocationCode.Text + TxtDcNo.Text + '/' + TxtAccYear.Text), "", "", "Invoice"))
                    //{
                    //    StrAction = "Update";
                    //}
                    //else
                    //{
                    //    return;
                    //}
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlexGrdACFT))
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("NPD", "CFT");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    FlexGrdACFT.Rows.Count = 1;
                    FlexGrdACFT.Rows.Count = 2;
                    GrdCustCFT.Rows.Count = 1;
                    GrdCustCFT.Rows.Count = 2;
                    CodeGen();
                    SW.SWRowHeaderNocomp(FlexGrdACFT);
                    TxtPrepared.Text = MdlAuto.StrUserName;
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

        private void TxtELocation_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtELocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtEPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EPartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("EPartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtECustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ECustomerCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtECustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
            //    FrmV.ShowDialog(this);
            //    e.Handled = true;
            //}
        }

        private void TbCtrlCFT_Click(object sender, EventArgs e)
        {

        }

        private void TbCtrlCFT_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlAPQP.SelectedTab.Text == "Edit")
            {

                if (Convert.ToDouble(FlexGrdECFT.Rows.Count) > 1)
                {
                    GrdCustCFT.Rows.Count = 1;
                    FlexGrdACFT.Rows.Count = 1;
                    FlexGrdECFT.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                   
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.AccyearValidation(TxtFromDt, TxtToDt, DTPFromDt, DTPToDt);
                    DTPFromDt.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    sShow();
                    FillGrid();
                    CodeGen();
                    TxtPrepared.Text = MdlAuto.StrUserName;
                }

            }
            else
            {

                if (StrAction == "Cancel")
                {
                    int Currentrow = FlexGrdACFT.Row;

                    //StrAction = "Save";
                    // BtnSubmit.Text = "&Submit";

                    // txtPrepare.Text = MdlAuto.StrUserName;

                    if (BtnSubmit.Text == "&Submit")
                    {
                        textreadonly(TxtALocationCode, TxtAPartNo, "add");
                        AddShow();
                    }
                }
            }

        }
        private void textreadonly(TextBox textvalue1, TextBox textvalue2, string auto)
        {
            if (auto == "update")
            {
                if (textvalue1.Text != "" && textvalue2.Text != "")
                {
                    textvalue1.Enabled = false;
                    textvalue1.BackColor = Color.LightGray;
                    textvalue2.Enabled = false;
                    textvalue2.BackColor = Color.LightGray;
                    Font font = new Font("Microsoft Sans Serif", 9.0f, FontStyle.Bold);
                    textvalue1.Font = font;
                    textvalue2.Font = font;
                }
            }
            else
            {
                textvalue1.Enabled = true;
                textvalue1.BackColor = Color.White;
                textvalue2.Enabled = true;
                textvalue2.BackColor = Color.White;
                Font font = new Font("Microsoft Sans Serif", 9.0f);
                textvalue1.Font = font;
                textvalue2.Font = font;

            }

        }

        private void TxtALocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtALocationCode_Enter(object sender, EventArgs e)
        {
            //if (TxtALocationCode.Text.Length == 0)
            //{
            //    TxtALocationCode.Text = "Press F1 For Choose";
            //    TxtALocationCode.ForeColor = Color.Gray;
            //}

        }

        private void TxtALocationCode_Leave(object sender, EventArgs e)
        {
            //if (TxtALocationCode.Text.Length == 0)
            //{
            //    TxtALocationCode.Text = "Press F1 For Choose";
            //    TxtALocationCode.ForeColor = Color.Gray;
            //}

        }

        private void TxtAPartNo_Leave(object sender, EventArgs e)
        {
            //if (TxtAPartNo.Text.Length == 0)
            //{
            //    TxtAPartNo.Text = "Press F1 For Choose";
            //    TxtAPartNo.ForeColor = Color.Gray;
            //}

        }

        private void TxtAPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtAPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
            //    FrmV.ShowDialog(this);
            //    e.Handled = true;
            //}
        }

        private void TxtAPartNo_Enter(object sender, EventArgs e)
        {
            //if (TxtAPartNo.Text.Length == 0)
            //{
            //    TxtAPartNo.Text = "Press F1 For Choose";
            //    TxtAPartNo.ForeColor = Color.Gray;
            //}
        }

        private void TxtACustomerCode_Enter(object sender, EventArgs e)
        {
            //if (TxtACustomerCode.Text.Length == 0)
            //{
            //    TxtACustomerCode.Text = "Press F1 For Choose";
            //    TxtACustomerCode.ForeColor = Color.Gray;
            //}
        }

        private void TxtACustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Customer1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtACustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Customer1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtACustomerCode_Leave(object sender, EventArgs e)
        {
            //if (TxtACustomerCode.Text.Length == 0)
            //{
            //    TxtACustomerCode.Text = "Press F1 For Choose";
            //    TxtACustomerCode.ForeColor = Color.Gray;
            //}
        }

        private void TxtALocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void groupBox2_Enter(object sender, EventArgs e)
        {

        }

        private void FlexGrdECFT_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexGrdECFT.MouseRow > 0)
                {
                    int CurrentRow = FlexGrdECFT.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(FlexGrdECFT[CurrentRow, 1]) != "" || Convert.ToString(FlexGrdECFT[CurrentRow, 1]) != null)
                        {
                            if (FlexGrdECFT.ColSel == 8)
                            {
                                SW.SetFunctionalrights("NPD", "CFT");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                //string sp = Convert.ToString(FlexGrdECFT[CurrentRow, 2]);
                                //string[] sps;
                                //sps = sp.Split("/".ToCharArray());
                                //TxtAEntryNo.Text = Convert.ToString(FlexGrdECFT[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                string sp = Convert.ToString(FlexGrdECFT[CurrentRow, 2]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtAEntryNo.Text = Convert.ToString(FlexGrdECFT[CurrentRow, 2]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);
                                DisplayDtTable1(sp);
                                TbCtrlAPQP.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                FlexGrdECFT.Col = 1;
                            }
                            else if (FlexGrdECFT.ColSel == 9)
                            {

                                StrAction = "Delete";
                                FlexGrdECFT.Col = 1;
                                string SchNo = Convert.ToString(FlexGrdECFT[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(FlexGrdECFT[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteNPDCFT( "Delete","",Convert.ToString(FlexGrdECFT[CurrentRow, 2]), "", "", "","","");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);


                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        FlexGrdECFT.Rows.Count = 1;
                                        FlexGrdECFT.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


                                        
                                    }

                                    //}
                                //}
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

        private void TxtALocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtACustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlAPQP_Selecting(object sender, TabControlCancelEventArgs e)
        {

        }

        private void TxtELocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EPartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ECustomerCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShow_Click_1(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void BtnGet_Click_1(object sender, EventArgs e)
        {
            FillGridGet();
        }

        private void Edit_Click(object sender, EventArgs e)
        {

            FillGrid();
        }

        private void button1_Click_1(object sender, EventArgs e)
        {
            TxtELocation.Clear();
            TxtELocationName.Clear();
            TxtECustomerCode.Clear();
            TxtECustomerName.Clear();
            TxtEPartNo.Clear();
            TxtEPartName.Clear();
            TxtSEntryNo.Clear();
        }

        private void FlexGrdACFT_KeyDown(object sender, KeyEventArgs e)
        {

         
                        if (e.KeyCode == Keys.Enter)
                        {
                            e.SuppressKeyPress = true;
                        }
                        if (e.KeyCode == Keys.F1)
                        {
                            if (FlexGrdACFT.ColSel == 1)
                            {
                                Callsearch("Employee");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                                FrmV.Show(this);
                            }
                        }
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdACFT.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdACFT);
                    SW.SWRowHeaderNocomp(FlexGrdACFT);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlexGrdACFT);
                SW.SWRowHeaderNocomp(FlexGrdACFT);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdACFT, FlexGrdACFT.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlexGrdACFT);
            }
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void FlexGrdACFT_DoubleClick(object sender, EventArgs e)
        {
            int selectedRow = FlexGrdACFT.Row;
            if (FlexGrdACFT.ColSel == 1)
            {
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                    FrmV.ShowDialog(this);
                }
            }
            
            //else
            //{
            //    MessageBox.Show("Please Select Name of the Member");
            //}
        }

        private void FlexGrdACFT_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (FlexGrdACFT.ColSel == 1)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustCFT_Enter(object sender, EventArgs e)
        {
            int Currow = GrdCustCFT.RowSel;

            if (StrAction == "Save" || StrAction == "Update")
            {
                GrdValidated();

            }

        }

        private void GrdValidated()
        {
            int Currow = GrdCustCFT.RowSel;
            for (int i = 0; i < GrdCustCFT.Rows.Count - 1; i++)
            {
                System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" + @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" + @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                if (Convert.ToString(GrdCustCFT[i + 1, 4]) != "")
                {
                    if (!_EMail.IsMatch(Convert.ToString(GrdCustCFT[i + 1, 4])))
                    {
                        MessageBox.Show("Enter Valid E-mail ID", SW.strCompanyName);
                        GrdCustCFT[i + 1, 4] = "";
                        return;
                    }
                }
                System.Text.RegularExpressions.Regex PhoneNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                if (Convert.ToString(GrdCustCFT[i + 1, 5]) != "")
                {

                    if (!PhoneNo.IsMatch(Convert.ToString(GrdCustCFT[i + 1, 5])))
                    {
                        MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                        GrdCustCFT[i + 1, 5] = "";
                        return;
                    }


                }
                System.Text.RegularExpressions.Regex ExtentionNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                if (Convert.ToString(GrdCustCFT[i + 1, 6]) != "")
                {
                    if (!ExtentionNo.IsMatch(Convert.ToString(GrdCustCFT[i + 1, 6])))
                    {
                        MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                        GrdCustCFT[i + 1, 6] = "";
                        return;
                    }
                }
                System.Text.RegularExpressions.Regex MobileNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                if (Convert.ToString(GrdCustCFT[i + 1, 7]) != "")
                {
                    if (!MobileNo.IsMatch(Convert.ToString(GrdCustCFT[i + 1, 7])))
                    {
                        MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                        GrdCustCFT[i + 1, 7] = "";
                        return;
                    }
                }


                System.Text.RegularExpressions.Regex FaxNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                if (Convert.ToString(GrdCustCFT[i + 1, 8]) != "")
                {
                    if (!FaxNo.IsMatch(Convert.ToString(GrdCustCFT[i + 1, 8])))
                    {
                        MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                        GrdCustCFT[i + 1, 8] = "";
                        return;
                    }
                }
            }
        }

        private void GrdCustCFT_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdCustCFT.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdCustCFT);
                    SW.SWRowHeaderNocomp(GrdCustCFT);
                }
            }
            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdCustCFT);
                SW.SWRowHeaderNocomp(GrdCustCFT);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdCustCFT, GrdCustCFT.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdCustCFT);
            }
        }

        private void GrdCustCFT_LeaveCell(object sender, EventArgs e)
        {
            GrdValidated();
        }

        private void TxtApproved_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApproved_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CFT");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtApproved_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ApprovedBy");
                    FrmView fv = new FrmView(this, "CFT");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

    }

}

