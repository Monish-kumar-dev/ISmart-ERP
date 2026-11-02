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
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmIndustrial : Form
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


        public FrmIndustrial()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtTestedBy.Text = MdlAuto.StrUserName;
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
                _intIncNo = SW.SWGetMaxCode("Tbl_IndustrialHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtAEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtAEntryDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_IndustrialHd where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", con);
                SDA.Fill(DS, "Tbl_IndustrialHd");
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
            
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch(" Select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Location1":
                    string str4 = " Select distinct b.LocationCode,a.LocationName from Tbl_Location a,Tbl_IndustrialHd b where a.LocationCode=b.LocationCode ";


                    if (TxtECustomerCode.Text != "")
                    {
                        str4 = str4 + "and" + " " + "CustomerCode=" + "'" + TxtECustomerCode.Text + "'";
                    }
                    if (TxtEPartNo.Text != "")
                    {
                        str4 = str4 + "and" + " " + "PartCode=" + "'" + TxtEPartNo.Text + "'";
                    }
                    if (TxtEEntryNo.Text != "")
                    {
                        str4 = str4 + "and" + " " + "EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                    }
                    if (TxtEInvoiceNo.Text != "")
                    {
                        str4 = str4 + "and" + " " + "InvoiceNo=" + "'" + TxtEInvoiceNo.Text + "'";
                    }

                    SW.SWComSearch(str4, "Location1", "b.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;

                case "EntryNo":
                    string str1 = " Select distinct EntryNo,EntryDate from  Tbl_IndustrialHd where  1=1 ";


                    if (TxtECustomerCode.Text != "")
                    {
                        str1 = str1 + "and" + " " + "CustomerCode=" + "'" + TxtECustomerCode.Text + "'";
                    }
                    if (TxtEPartNo.Text != "")
                    {
                        str1 = str1 + "and" + " " + "PartCode=" + "'" + TxtEPartNo.Text + "'";
                    }
                    if (TxtELocation.Text != "")
                    {
                        str1 = str1 + "and" + " " + "LocationCode=" + "'" + TxtELocation.Text + "'";
                    }
                    if (TxtEInvoiceNo.Text != "")
                    {
                        str1 = str1 + "and" + " " + "InvoiceNo=" + "'" + TxtEInvoiceNo.Text + "'";
                    }

                    SW.SWComSearch(str1, "EntryNo", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;

                case "Part":
                    string str2 = " select Distinct a.PartCode,b.ItemName as PartName  From Tbl_IndustrialHd a, Tbl_ItemHd b where a.PartCode=b.ItemCode ";


                    if (TxtECustomerCode.Text != "")
                    {
                        str2 = str2 + "and" + " " + "a.CustomerCode=" + "'" + TxtECustomerCode.Text + "'";
                    }
                    if (TxtEEntryNo.Text != "")
                    {
                        str2 = str2 + "and" + " " + "a.EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                    }
                    if (TxtELocation.Text != "")
                    {
                        str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtELocation.Text + "'";
                    }
                    if (TxtEInvoiceNo.Text != "")
                    {
                        str2 = str2 + "and" + " " + "a.InvoiceNo=" + "'" + TxtEInvoiceNo.Text + "'";
                    }

                    SW.SWComSearch(str2, "Part", "a.PartCode", "b.ItemName", this, "where", "Part Code", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;

                case "Invoice":
                    string str5 = " select Distinct InvoiceNo  From Tbl_IndustrialHd where  1=1 ";


                    if (TxtECustomerCode.Text != "")
                    {
                        str5 = str5 + "and" + " " + "CustomerCode=" + "'" + TxtECustomerCode.Text + "'";
                    }
                    if (TxtEEntryNo.Text != "")
                    {
                        str5 = str5 + "and" + " " + "EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                    }
                    if (TxtELocation.Text != "")
                    {
                        str5 = str5 + "and" + " " + "LocationCode=" + "'" + TxtELocation.Text + "'";
                    }
                    if (TxtEPartNo.Text != "")
                    {
                        str5 = str5 + "and" + " " + "PartCode=" + "'" + TxtEPartNo.Text + "'";
                    }

                    SW.SWComSearch(str5, "Invoice", "InvoiceNo", "", this, "where", "Invoice No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;


                case "Part1":
                    SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (Select distinct d.PartCode from  Tbl_IndustrialHd d where b.ItemCode=d.PartCode)", "Part1", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Customer":
                    string str3 = " select Distinct a.CustomerCode,b.CustomerName  From Tbl_IndustrialHd a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode ";


                    if (TxtEPartNo.Text != "")
                    {
                        str3 = str3 + "and" + " " + "a.PartCode=" + "'" + TxtEPartNo.Text + "'";
                    }
                    if (TxtEEntryNo.Text != "")
                    {
                        str3 = str3 + "and" + " " + "a.EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                    }
                    if (TxtELocation.Text != "")
                    {
                        str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + TxtELocation.Text + "'";
                    }
                    if (TxtEInvoiceNo.Text != "")
                    {
                        str3 = str3 + "and" + " " + "a.InvoiceNo=" + "'" + TxtEInvoiceNo.Text + "'";
                    }
                    SW.SWComSearch(str3, "Customer", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;

                case "ApprovedBy":
                    SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                //case "Customer1":
                //    SW.SWComSearch("select Distinct CustomerCode,CustomerName  From Tbl_Customer", "Customer1", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtALocationCode.Text = FrmView.listvar;
                    TxtALocationName.Text = FrmView.ListSubVar;

                    break;

                case "EntryNo":
                    TxtEEntryNo.Text = FrmView.listvar;
                    TxtAccyr.Text = FrmView.ListSubVar;

                    break;
                case "Part":
                    TxtEPartNo.Text = FrmView.listvar;
                    TxtEPartName.Text = FrmView.ListSubVar;
                    break;
                case "Part1":
                    TxtAPartNo.Text = FrmView.listvar;
                    TxtAPartName.Text = FrmView.ListSubVar;
                    TxtACustomerCode.Text = FrmView.ListSubVar1;
                    TxtACustomerName.Text = FrmView.ListSubVar2;
                    break;

                case "Customer":
                    TxtECustomerCode.Text = FrmView.listvar;
                    TxtECustomerName.Text = FrmView.ListSubVar;
                    break;
                //case "Customer1":
                //    TxtACustomerCode.Text = FrmView.listvar;
                //    TxtACustomerName.Text = FrmView.ListSubVar;
                //    break;
                case "Location1":
                    TxtELocation.Text = FrmView.listvar;
                    TxtELocationName.Text = FrmView.ListSubVar;
                    break;
                case "Invoice":
                    TxtEInvoiceNo.Text = FrmView.listvar;
                    break;
                case "ApprovedBy":
                    TxtApprovedBy.Text = FrmView.ListSubVar;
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

            string com = TxtAEntryNo.Text + "/" + TxtAAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Properties", typeof(string)));
            DtData.Columns.Add(new DataColumn("Unit", typeof(string)));
            DtData.Columns.Add(new DataColumn("Specified", typeof(string)));
            DtData.Columns.Add(new DataColumn("Observed", typeof(string)));
            DtData.Columns.Add(new DataColumn("Judgt", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FlexGrdIndustrial.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Properties"] = Convert.ToString(FlexGrdIndustrial[i + 1, 1]);
                DRow["Unit"] = Convert.ToString(FlexGrdIndustrial[i + 1, 2]);
                DRow["Specified"] = Convert.ToString(FlexGrdIndustrial[i + 1, 3]);
                DRow["Observed"] = Convert.ToString(FlexGrdIndustrial[i + 1, 4]);
                if (Convert.ToBoolean(FlexGrdIndustrial[i + 1, 5]) == true)
                {
                    DRow["Judgt"] = 1;
                }
                else
                {
                    DRow["Judgt"] = 0;
                }
                //DRow["Judgt"] = Convert.ToString(FlexGrdIndustrial[i + 1, 5]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String IncNo1;

            IncNo1 = TxtAEntryNo.Text.Substring(0, 5);

            DtInsert = BL.InsertIndustrial(com.ToString(), (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), IncNo1, TxtACustomerCode.Text, TxtALocationCode.Text,
                TxtAAccYear.Text, TxtAPartNo.Text, TxtQuantity.Text,TxtDrawingLevel.Text,TxtMaterial.Text,TxtInvoiceNo.Text,TxtInvDt.Text,TxtMatSpec.Text, 
           SWOT_MFG.MdlAuto.StrUserName,TxtBatch.Text,TxtRemarks.Text,TxtTestedBy.Text,TxtApprovedBy.Text, FlagType, DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlexGrdIndustrial.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
                TxtTestedBy.Text = MdlAuto.StrUserName;
             
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnShow_Click(object sender, EventArgs e)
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
        }

        private void FillGrid()
        {
            DataSet Filldt = new DataSet();
            FGrdEIndustrial.Rows.Count = 1;


            Filldt = BL.SelectIndustrial(TxtEEntryNo.Text, "EditFill","","","","",MdlAuto.StrAccYear);


            // FlexGrdPurIndNo.Rows.Count = 1;
            if (Filldt.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Tables[0].Rows.Count; i++)
                {
                    FGrdEIndustrial.Rows.Add();

                    FGrdEIndustrial[i + 1, 1] = Filldt.Tables[0].Rows[i]["LocationCode"].ToString();
                    FGrdEIndustrial[i + 1, 2] = Filldt.Tables[0].Rows[i]["EntryNo"].ToString();
                    FGrdEIndustrial[i + 1, 3] = Convert.ToDateTime(Filldt.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FGrdEIndustrial[i + 1, 4] = Filldt.Tables[0].Rows[i]["PartCode"].ToString();
                    FGrdEIndustrial[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Filldt.Tables[0].Rows[i]["PartCode"].ToString());
                    FGrdEIndustrial[i + 1, 6] = Filldt.Tables[0].Rows[i]["CustomerCode"].ToString();
                    FGrdEIndustrial[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Tables[0].Rows[i]["CustomerCode"].ToString());
                   

                }
                SW.SWRowHeaderNoComp(FGrdEIndustrial);
            }
        }

        private void FrmIndustrial_Activated(object sender, EventArgs e)
        {
            String Temp = "";
           
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
         
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }

        }

        private void FrmIndustrial_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            SFill();
            
        }

        private void SFill()
        {
            DataSet Filldt = new DataSet();
            FGrdEIndustrial.Rows.Count = 1;

            Filldt = BL.SelectIndustrial(TxtEEntryNo.Text, "Get", TxtELocation.Text, TxtECustomerCode.Text, TxtEPartNo.Text, TxtEInvoiceNo.Text, MdlAuto.StrAccYear);
            if (Filldt.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Tables[0].Rows.Count; i++)
                {
                    FGrdEIndustrial.Rows.Add();
                    FGrdEIndustrial[i + 1, 1] = Filldt.Tables[0].Rows[i]["LocationCode"].ToString();
                    FGrdEIndustrial[i + 1, 2] = Filldt.Tables[0].Rows[i]["EntryNo"].ToString();
                    FGrdEIndustrial[i + 1, 3] = Convert.ToDateTime(Filldt.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FGrdEIndustrial[i + 1, 4] = Filldt.Tables[0].Rows[i]["PartCode"].ToString();
                    FGrdEIndustrial[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Filldt.Tables[0].Rows[i]["PartCode"].ToString());
                    FGrdEIndustrial[i + 1, 6] = Filldt.Tables[0].Rows[i]["CustomerCode"].ToString();
                    FGrdEIndustrial[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Tables[0].Rows[i]["CustomerCode"].ToString());


                }
                SW.SWRowHeaderNocomp(FGrdEIndustrial);

            }
        }

        private void FrmIndustrial_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtALocationCode.Focus();
                CodeGen();
                SW.SWRowHeaderNocomp(FGrdEIndustrial);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtALocationCode.Focus();
                GrdFill();
                GrdDetails();
                FlexGrdIndustrial.Rows.Count = 10;
                TxtTestedBy.Text = MdlAuto.StrUserName;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtALocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtALocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtAPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Part1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Part1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtACustomerCode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("Customer1");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
            //    FrmV.ShowDialog(this);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtACustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        Callsearch("Customer1");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtACustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            //int keyCode = (int)Keys.F1;
            //if ((int)e.KeyCode == keyCode)
            //{
            //    Callsearch("Customer1");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
            //    FrmV.ShowDialog(this);
            //}
            //else
            //{
            //    e.SuppressKeyPress = false;
            //}
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtELocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtELocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Location1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtELocation_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtECustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEInvoiceNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Invoice");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEInvoiceNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Invoice");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEInvoiceNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Invoice");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtELocation.Clear();
            TxtELocationName.Clear();
            TxtEPartNo.Clear();
            TxtEPartName.Clear();
            TxtECustomerCode.Clear();
            TxtECustomerName.Clear();
            TxtEEntryNo.Clear();
            TxtAccyr.Clear();
            TxtEInvoiceNo.Clear();
        }
        public void DisplayHeaderTable(String EntryNo)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectIndustrial(EntryNo, "SelectHd", "", "", "", "", "");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    //TxtAEntryNo.Text = DS.Tables[0].Rows[0]["EntryNo"].ToString();
                    TxtAAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["EntryDate"]) == "")
                    {
                        TxtAEntryDate.Text = "";
                    }
                    else
                    {
                        TxtAEntryDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtACustomerCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                    TxtACustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[0]["CustomerCode"].ToString());
                    TxtAPartNo.Text = DS.Tables[0].Rows[0]["PartCode"].ToString();
                    TxtAPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[0]["PartCode"].ToString());
                    TxtALocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtALocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Tables[0].Rows[0]["LocationCode"].ToString());
                    TxtQuantity.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtInvoiceNo.Text = DS.Tables[0].Rows[0]["InvoiceNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["InvoiceDt"]) == "")
                    {
                        TxtInvDt.Text = "";
                    }
                    else
                    {
                        TxtInvDt.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["InvoiceDt"]).ToString("dd/MM/yyyy"));
                    }
                    TxtDrawingLevel.Text = DS.Tables[0].Rows[0]["DarwingLevel"].ToString();
                    TxtMaterial.Text = DS.Tables[0].Rows[0]["Material"].ToString();
                    TxtMatSpec.Text = DS.Tables[0].Rows[0]["MaterialSpec"].ToString();
                    TxtBatch.Text = DS.Tables[0].Rows[0]["BatchNo"].ToString();
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                    TxtTestedBy.Text = DS.Tables[0].Rows[0]["TestedBy"].ToString();
                    TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string EntryNo)
        {
            FlexGrdIndustrial.Rows.Count = 1;
           
            DataSet DT = new DataSet();
            DT = BL.SelectIndustrial(EntryNo,"SelectDt", "", "", "", "", "" );
            for (int i = 0; i < DT.Tables[0].Rows.Count; i++)
            {
                FlexGrdIndustrial.Rows.Add();
                FlexGrdIndustrial[i + 1, 1] = DT.Tables[0].Rows[i]["Properties"].ToString();
                FlexGrdIndustrial[i + 1, 2] = DT.Tables[0].Rows[i]["Unit"].ToString();
                FlexGrdIndustrial[i + 1, 3] = DT.Tables[0].Rows[i]["Specified"].ToString();
                FlexGrdIndustrial[i + 1, 4] = DT.Tables[0].Rows[i]["Observed"].ToString();
                FlexGrdIndustrial[i + 1, 5] = DT.Tables[0].Rows[i]["Judgt"].ToString();
                //SW.SWRowHeaderNocomp(FlexGrdIndustrial);
            }


        }
        private void FGrdEIndustrial_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FGrdEIndustrial.MouseRow > 0)
                {
                    int CurrentRow = FGrdEIndustrial.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(FGrdEIndustrial[CurrentRow, 1]) != "" || Convert.ToString(FGrdEIndustrial[CurrentRow, 1]) != null)
                        {
                            if (FGrdEIndustrial.ColSel == 8)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                               
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(FGrdEIndustrial[CurrentRow, 2]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtAEntryNo.Text = Convert.ToString(FGrdEIndustrial[CurrentRow, 2]).Substring(sps[0].Length - 5, 5);
                                
                                DisplayHeaderTable(sp);
                                //GrdFill();
                                DisplayDtTable(sp);
                                
                                
                                TbCtrlAPQP.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                FGrdEIndustrial.Col = 1;
                                TxtTestedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (FGrdEIndustrial.ColSel == 9)
                            {

                                StrAction = "Delete";
                                FGrdEIndustrial.Col = 1;
                                string SchNo = Convert.ToString(FGrdEIndustrial[CurrentRow, 2]);
                               
                                if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(FGrdEIndustrial[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        //DeleteDtData = BL.DeleteIndustrial(Convert.ToString(FGrdEIndustrial[CurrentRow, 2]),"Delete", "", "", "", "", "" );
                                        DeleteDtData = BL.DeleteIndustrial(Convert.ToString(FGrdEIndustrial[CurrentRow, 2]), "Delete", TxtELocation.Text, TxtECustomerCode.Text, TxtEPartNo.Text, TxtEInvoiceNo.Text, MdlAuto.StrAccYear);
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        FGrdEIndustrial.Rows.Count = 1;
                                        FGrdEIndustrial.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtTestedBy.Text = MdlAuto.StrUserName;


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

        private void TbCtrlAPQP_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlAPQP.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    //FlxGrdMeasureSysAnalysis.Rows.Count = 1;

                    CodeGen();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtTestedBy.Text = MdlAuto.StrUserName;
                    //GrdDetails();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        //  FlxGrdMeasureSysAnalysis.Rows.Count = 1;
                        CodeGen();
                        ///AutoGen();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtTestedBy.Text = MdlAuto.StrUserName;
                        //GrdDetails();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FlexGrdIndustrial);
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
                if (TxtALocationCode.Text == "")
                {
                    MessageBox.Show("Location Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtALocationCode.Focus();
                    return;
                }
                if (TxtAPartNo.Text == "")
                {
                    MessageBox.Show("PartNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtAPartNo.Focus();
                    return;
                }

                if (TxtACustomerCode.Text == "")
                {
                    MessageBox.Show("PartNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtACustomerCode.Focus();
                    return;
                }
                //if (SW.ValidateForm(this))
                //{
                    if (SW.SWFlxGridValidate(FlexGrdIndustrial))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            //}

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
                   
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexGrdIndustrial.Rows.Count = 1;
                    GrdDetails();
                    //FlexGrdIndustrial.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtALocationCode, TxtALocationName);
                    CodeGen();
                    TxtTestedBy.Text = MdlAuto.StrUserName;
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

        private void FlexGrdIndustrial_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlexGrdIndustrial.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdIndustrial, FlexGrdIndustrial.Cols.Count, 13);
            }

            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    SW.C1RowDelete(FlexGrdIndustrial);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexGrdIndustrial);

            }
            SW.SWRowHeaderNocomp(FlexGrdIndustrial);
        }

        private void GrdDetails()
        {
            //FlexGrdIndustrial.Rows.Count = 1;
            //for (int i = 0; i < FlexGrdIndustrial.Rows.Count - 1 ; i++)
            //{

            FlexGrdIndustrial.Rows.Add(9);

            FlexGrdIndustrial[1, 0] = "1";
            FlexGrdIndustrial[2, 0] = "1";
            FlexGrdIndustrial[3, 0] = "1";
            FlexGrdIndustrial[4, 0] = "2";
            FlexGrdIndustrial[5, 0] = "3";
            FlexGrdIndustrial[6, 0] = "3";
            FlexGrdIndustrial[7, 0] = "3";
            FlexGrdIndustrial[8, 0] = "3";
            FlexGrdIndustrial[9, 0] = "4";

            (FlexGrdIndustrial[1, 1]) = "Hardness";
            (FlexGrdIndustrial[2, 1]) = "Tensile Strength";
            (FlexGrdIndustrial[3, 1]) = "Elongation at Break";
            (FlexGrdIndustrial[4, 1]) = "Compression Set @ 150 C/22 Hrs";
            (FlexGrdIndustrial[5, 1]) = "Hot Air Ageing Test 150 C / 70 Hrs";
            (FlexGrdIndustrial[6, 1]) = "Change in Hardness";
            (FlexGrdIndustrial[7, 1]) = "Change in Tensile Strength";
            (FlexGrdIndustrial[8, 1]) = "Change in Elongation at Break";
            (FlexGrdIndustrial[9, 1]) = "Polymer";


            (FlexGrdIndustrial[1, 2]) = "A";
            (FlexGrdIndustrial[2, 2]) = "MPA";
            (FlexGrdIndustrial[3, 2]) = "%";
            (FlexGrdIndustrial[4, 2]) = "%";
            (FlexGrdIndustrial[5, 2]) = "";
            (FlexGrdIndustrial[6, 2]) = "A";
            (FlexGrdIndustrial[7, 2]) = "%";
            (FlexGrdIndustrial[8, 2]) = "%";
            (FlexGrdIndustrial[9, 2]) = "";

            (FlexGrdIndustrial[1, 3]) = "85 - 91";
            (FlexGrdIndustrial[2, 3]) = "10 Min";
            (FlexGrdIndustrial[3, 3]) = "100";
            (FlexGrdIndustrial[4, 3]) = "60 Max";
            (FlexGrdIndustrial[5, 3]) = "";
            (FlexGrdIndustrial[6, 3]) = "+ 10 Max";
            (FlexGrdIndustrial[7, 3]) = "- 15 Max";
            (FlexGrdIndustrial[8, 3]) = "-25 Max";
            (FlexGrdIndustrial[9, 3]) = "ACM";

            (FlexGrdIndustrial[1, 4]) = "85";
            (FlexGrdIndustrial[2, 4]) = "10.4";
            (FlexGrdIndustrial[3, 4]) = "105";
            (FlexGrdIndustrial[4, 4]) = "23.8";
            (FlexGrdIndustrial[5, 4]) = "";
            (FlexGrdIndustrial[6, 4]) = "+ 6";
            (FlexGrdIndustrial[7, 4]) = "8.91";
            (FlexGrdIndustrial[8, 4]) = "-7.62";
            (FlexGrdIndustrial[9, 4]) = "ACM";
           
          
            //SW.SWRowHeaderNoComp(FlexGrdIndustrial);

        }
        private void GrdFill()
        {

            FlexGrdIndustrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            FlexGrdIndustrial.Rows[1].AllowMerging = true;
            FlexGrdIndustrial.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdIndustrial.Rows[2].AllowMerging = true;
            FlexGrdIndustrial.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdIndustrial.Rows[3].AllowMerging = true;
            FlexGrdIndustrial.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdIndustrial.Rows[5].AllowMerging = true;
            FlexGrdIndustrial.Rows[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdIndustrial.Rows[6].AllowMerging = true;
            FlexGrdIndustrial.Rows[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdIndustrial.Rows[7].AllowMerging = true;
            FlexGrdIndustrial.Rows[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdIndustrial.Rows[8].AllowMerging = true;
            FlexGrdIndustrial.Rows[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdIndustrial.Cols[0].AllowMerging = true;
            FlexGrdIndustrial.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            FlexGrdIndustrial[1, 0] = "1";
            FlexGrdIndustrial[2, 0] = "1";
            FlexGrdIndustrial[3, 0] = "1";
            FlexGrdIndustrial[4, 0] = "2";
            FlexGrdIndustrial[5, 0] = "3";
            FlexGrdIndustrial[6, 0] = "3";
            FlexGrdIndustrial[7, 0] = "3";
            FlexGrdIndustrial[8, 0] = "3";
            FlexGrdIndustrial[9, 0] = "4";
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtApprovedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Industrial");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }

}

