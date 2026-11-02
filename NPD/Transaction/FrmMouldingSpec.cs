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
    public partial class FrmMouldingSpecification : Form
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


        public FrmMouldingSpecification()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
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
                _intIncNo = SW.SWGetMaxCode("Tbl_MouldingHostHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtEntryDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_MouldingHostHd where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", con);
                SDA.Fill(DS, "Tbl_MouldingHostHd");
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
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
            }
        }

        public void Callsearch(string _strOpt)
        {
          
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch(" Select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

               

                case "Part":
                    SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (Select distinct d.PartNo from  Tbl_MouldingHostHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                case "SLocation":
                    SW.SWComSearch(" Select distinct LocationCode,LocationName from Tbl_Location", "SLocation", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "SEntryNo":
                    SW.SWComSearch("select Distinct a.EntryNo,a.EntryDate From Tbl_MouldingHostHd A,Tbl_MouldingHostDt B Where a.EntryNo=b.EntryNo", "SEntryNo", "a.EntryNo", "a.EntryDate", this, "Where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ApprovedBy":
                    SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
               
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            int selectedRow = FlexGrdRiskana.Row;
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;
                case "Part":
                    TxtPartNo.Text = FrmView.listvar;
                    TxtPartName.Text = FrmView.ListSubVar;
                    TxtCustCode.Text = FrmView.ListSubVar1;
                    TxtCustName.Text = FrmView.ListSubVar2;
                    break;
               

                case "SLocation":
                    TxtELocation.Text = FrmView.listvar;
                    TxtELocationName.Text = FrmView.ListSubVar;
                    break;


                case "SEntryNo":
                    TxtEEntryNo.Text = FrmView.listvar;
                    TxtEAccYr.Text = FrmView.ListSubVar;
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
            DataTable DtAllocate1 = new DataTable();
            DataTable DtData1 = new DataTable();
            DataRow DRow1 = null;

            string com = TxtEntryNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Hose", typeof(string)));
            DtData.Columns.Add(new DataColumn("DOC", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
  
           

            for (int i = 0; i < FlexGrdRiskana.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Hose"] = Convert.ToString(FlexGrdRiskana[i + 1, 1]);
                DRow["DOC"] = Convert.ToString(FlexGrdRiskana[i + 1, 2]);
                DRow["Remarks"] = Convert.ToString(FlexGrdRiskana[i + 1, 3]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Dept", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Name", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Sign", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Dept1", typeof(string)));
            DtData1.Columns.Add(new DataColumn("name1", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Sign1", typeof(string)));
            
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdSignOff.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["EntryNo"] = Convert.ToString(com);
                DRow1["Dept"] = Convert.ToString(GrdSignOff[i + 1, 1]);
                DRow1["Name"] = Convert.ToString(GrdSignOff[i + 1, 3]);
                DRow1["Sign"] = Convert.ToString(GrdSignOff[i + 1, 4]);
                DRow1["Dept1"] = Convert.ToString(GrdSignOff[i + 1, 5]);
                DRow1["name1"] = Convert.ToString(GrdSignOff[i + 1, 6]);
                DRow1["Sign1"] = Convert.ToString(GrdSignOff[i + 1, 7]);
                DRow1["SINo"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }


            String IncNo1;

            IncNo1 = TxtEntryNo.Text.Substring(0, 5);

            DtInsert = BL.InsertMouldSpecification(TxtLocationCode.Text, TxtLocationName.Text, com.ToString(), TxtAccYear.Text, IncNo1,
                SWOT_MFG.MdlAuto.StrUserName,(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                FlagType, DtAllocate, DtAllocate1,TxtPreparedBy.Text,TxtApprovedBy.Text,TxtPartNo.Text,TxtCustCode.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                FlexGrdRiskana.Rows.Count = 1;
                GrdSignOff.Rows.Count = 1;
                GrdSignOff.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                //SW.SetFunctionalrights("Marketing", "Delivery Challan");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                //SW.AccyearValidation(TxtFromDt, TxtToDt, TxtFromDt, DTPToDt);
                TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CodeGen();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                FlexGrdRiskana.Rows.Add(9);
                (FlexGrdRiskana[1, 1]) = "SOP for Cold Feed /Hot Feed extrusion(Inner & Outer)";
                (FlexGrdRiskana[2, 1]) = "SOP for Knitting / Braiding(Vertical or Horizontal)";
                (FlexGrdRiskana[3, 1]) = "SOP Sheet Out Process for Silicon Hoses";
                (FlexGrdRiskana[4, 1]) = "SOP for Pre Cutting";
                (FlexGrdRiskana[5, 1]) = "SOP for Hose Building";
                (FlexGrdRiskana[6, 1]) = "SOP for Vulcanizing";
                (FlexGrdRiskana[7, 1]) = "SOP for Final Cutting";
                (FlexGrdRiskana[8, 1]) = "SOP for Post process if any";
                (FlexGrdRiskana[9, 1]) = "Packaging guidelines";
                SW.SWRowHeaderNocomp(FlexGrdRiskana);
                SW.SWRowHeaderNocomp(GrdSignOff);
                //GrdDetails();
               // GrdDc.Rows.Count = 2;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void DisplayDtTable2(String EntryNo)
        {
     
            DataTable DT = new DataTable();
            GrdSignOff.Rows.Count = 1;
            DT = BL.selectMouldSpecification("", EntryNo, "", "SelectDt1", "", "");
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                GrdSignOff.Rows.Add();
                GrdSignOff[i + 1, 1] = DT.Rows[i]["Dept"].ToString();
                GrdSignOff[i + 1, 3] = DT.Rows[i]["Name"].ToString();
                GrdSignOff[i + 1, 4] = DT.Rows[i]["Sign"].ToString();
                GrdSignOff[i + 1, 5] = DT.Rows[i]["Dept1"].ToString();
                GrdSignOff[i + 1, 6] = DT.Rows[i]["name1"].ToString();
                GrdSignOff[i + 1, 7] = DT.Rows[i]["Sign1"].ToString();

                SW.SWRowHeaderNocomp(GrdSignOff);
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


        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            FGrdAnalysis.Rows.Count = 1;

            //sShow();
            Filldt = BL.selectMouldSpecification("", "", MdlAuto.StrAccYear, "Fill", "","");


            // FlexGrdPurIndNo.Rows.Count = 1;
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdAnalysis.Rows.Add();
                  
                    FGrdAnalysis[i + 1, 1] = Filldt.Rows[i]["LocationCode"].ToString();
                    FGrdAnalysis[i + 1, 2] = Filldt.Rows[i]["EntryNo"].ToString();
                    FGrdAnalysis[i + 1, 3] = Convert.ToDateTime(Filldt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FGrdAnalysis[i + 1, 4] = Filldt.Rows[i]["PartNo"].ToString();
                    FGrdAnalysis[i + 1, 5] = SW.SWGet_Name("ItemName","Tbl_ItemHd","ItemCode",Filldt.Rows[i]["PartNo"].ToString());
                    FGrdAnalysis[i + 1, 6] = Filldt.Rows[i]["CustCode"].ToString();
                    FGrdAnalysis[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Rows[i]["CustCode"].ToString());
                   
                }
            }
            SW.SWRowHeaderNoComp(FGrdAnalysis);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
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
                if (TxtEntryDate.Text != "")
                {
                    if (TxtEntryDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtEntryDate.Text);
                        TxtEntryDate.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void GrdType_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FGrdAnalysis.Row;
                if (FGrdAnalysis.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FGrdAnalysis[selectedRow, 1]) != "")
                        {
                            if (FGrdAnalysis.ColSel == 4)
                            {
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FGrdAnalysis[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = sps[0];
                                TxtAccYear.Text = sps[1];
                                DisplayHeaderTable("SelectHd", Convert.ToString(FGrdAnalysis[selectedRow, 2]));
                                DisplayDtTable("SelectDt", Convert.ToString(FGrdAnalysis[selectedRow, 2]));
                                DisplayDtTable2(sp);
                                TbCtrlAPQP.SelectedTab = Add;
                                //TxtPartNo.Focus();
                                SW.SWFormButtonStatus(this, "Update");
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (FGrdAnalysis.ColSel == 5)
                            {
                                StrAction = "Delete";
                                string EntryNo = Convert.ToString(FGrdAnalysis[selectedRow, 1]);
                                string TblEntryNo = SW.SWGet_Name("EntryNo", "Tbl_MouldingHostHd", "EntryNo", EntryNo);
                                if (EntryNo == TblEntryNo)
                                {
                                    //if (SW.ChkReverseData("This DC No", "Tbl_InvoiceDt1", "DCNo", Convert.ToString(FlexGrdEAPQP[selectedRow, 1]), "", "", "Invoice"))
                                    // {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        DataTable DeleteDtData = new DataTable();
                                        string sp = (Convert.ToString(FGrdAnalysis[selectedRow, 1]));
                                        string[] sps;
                                        sps = sp.Split("/".ToCharArray());
                                        TxtEntryNo.Text = sps[0];
                                        TxtAccYear.Text = sps[1];
                                        DisplayHeaderTable("SelectHd", Convert.ToString(FGrdAnalysis[selectedRow, 2]));
                                        DisplayDtTable("SelectDt", Convert.ToString(FGrdAnalysis[selectedRow, 2]));
                                        DisplayDtTable2(sp);
                                        ChangeRecord(StrAction);
                                        ClearControl();
                                        FillGrid();
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPreparedBy.Text = MdlAuto.StrUserName;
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

        public void DisplayDtTable(String FlagType, string EntryNo)
        {

            DataTable DT = new DataTable();
            FlexGrdRiskana.Rows.Count = 1;
            DT = BL.selectMouldSpecification("", EntryNo, "", "SelectDt", "", "");
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                FlexGrdRiskana.Rows.Add();
                FlexGrdRiskana[i + 1, 1] = DT.Rows[i]["Hose"].ToString();
                FlexGrdRiskana[i + 1, 2] = DT.Rows[i]["DOC"].ToString();
                FlexGrdRiskana[i + 1, 3] = DT.Rows[i]["Remarks"].ToString();
                

                SW.SWRowHeaderNocomp(FlexGrdRiskana);
            }


        }

        public void DisplayHeaderTable(String FlagType, String EntryNo)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectMouldSpecification("", EntryNo, "", "SelectHd", "", "");
                if (DS.Rows.Count > 0)
                {
                    //TxtEntryNo.Text = DS.Rows[0]["EntryNo"].ToString();
                    TxtAccYear.Text = DS.Rows[0]["Accyear"].ToString();
                    if (Convert.ToString(DS.Rows[0]["EntryDate"]) == "")
                    {
                        TxtEntryDate.Text = "";
                    }
                    else
                    {
                        TxtEntryDate.Text = (Convert.ToDateTime(DS.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy"));
                    }
                    
                    TxtLocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Rows[0]["LocationCode"].ToString());
                    TxtPreparedBy.Text = DS.Rows[0]["PreparedBy"].ToString();
                    TxtApprovedBy.Text = DS.Rows[0]["ApprovedBy"].ToString();
                    TxtPartNo.Text = DS.Rows[0]["PartNo"].ToString();
                    TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Rows[0]["PartNo"].ToString());
                    TxtCustCode.Text = DS.Rows[0]["CustCode"].ToString();
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[0]["CustCode"].ToString());

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ClearControl()
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtEntryNo.Clear();
            TxtEntryDate.Clear();
            TxtAccYear.Clear();
            TxtFromDt.Clear();
            TxtToDt.Clear();
        }

      

        private void FrmAPQP_Activated(object sender, EventArgs e)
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

        private void FrmAPQP_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("APQP", "APQP");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmAPQP_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }



        private void TxtELocation_Enter(object sender, EventArgs e)
        {
            if (TxtELocation.Text.Length == 0)
            {
                TxtELocation.Text = "Press F1 For Choose";
                TxtELocation.ForeColor = Color.Gray;
            }

        }


        private void BtnGet_Click(object sender, EventArgs e)
        {
            //SFill("Process");
            ClearControl();
            //sShow();
        }

       

        private void DTPFromDt_ValueChanged(object sender, EventArgs e)
        {
            if (TxtFromDt.Text != "")
            {
                TxtFromDt.Text = Convert.ToDateTime(TxtFromDt.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTPToDt_ValueChanged(object sender, EventArgs e)
        {
            if (DTPToDt.Text != "")
            {
                TxtToDt.Text = Convert.ToDateTime(DTPToDt.Text).ToString("dd/MM/yyyy");
            }
        }


        private void button1_Click(object sender, EventArgs e)
        {
            ClearControl();
        }
        

        private void TxtELocation_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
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
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtEPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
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
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtECustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }


        private void TxtAPartNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtAPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

      
        private void TxtACustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtACustomerCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtALocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void FrmAPQP_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtLocationCode.Focus();
                CodeGen();
               
                //SW.SetFunctionalrights("NPD", "APQP");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                TxtLocationCode.Focus();
                GrdDetails();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                SW.SWRowHeaderNocomp(GrdSignOff);
                SW.SWRowHeaderNocomp(FlexGrdRiskana);
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDetails()
        {
           
                FlexGrdRiskana.Rows.Add(8);
                (FlexGrdRiskana[1, 1]) = "SOP for Cold Feed /Hot Feed extrusion(Inner & Outer)";
                (FlexGrdRiskana[2, 1]) = "SOP for Knitting / Braiding(Vertical or Horizontal)";
                (FlexGrdRiskana[3, 1]) = "SOP Sheet Out Process for Silicon Hoses";
                (FlexGrdRiskana[4, 1]) = "SOP for Pre Cutting";
                (FlexGrdRiskana[5, 1]) = "SOP for Hose Building";
                (FlexGrdRiskana[6, 1]) = "SOP for Vulcanizing";
                (FlexGrdRiskana[7, 1]) = "SOP for Final Cutting";
                (FlexGrdRiskana[8, 1]) = "SOP for Post process if any";
                (FlexGrdRiskana[9, 1]) = "Packaging guidelines";
                SW.SWRowHeaderNocomp(FlexGrdRiskana);
                
               

            }

        private void TxtAPartNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtALocationCode_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
            FrmV.ShowDialog(this);
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    //SW.SetFunctionalrights("NPD", "APQP");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexGrdRiskana.Rows.Count = 1;
                    GrdSignOff.Rows.Count = 1;
                    GrdSignOff.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                 
                    //GrdDetails();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    FlexGrdRiskana.Rows.Add(9);
                    (FlexGrdRiskana[1, 1]) = "SOP for Cold Feed /Hot Feed extrusion(Inner & Outer)";
                    (FlexGrdRiskana[2, 1]) = "SOP for Knitting / Braiding(Vertical or Horizontal)";
                    (FlexGrdRiskana[3, 1]) = "SOP Sheet Out Process for Silicon Hoses";
                    (FlexGrdRiskana[4, 1]) = "SOP for Pre Cutting";
                    (FlexGrdRiskana[5, 1]) = "SOP for Hose Building";
                    (FlexGrdRiskana[6, 1]) = "SOP for Vulcanizing";
                    (FlexGrdRiskana[7, 1]) = "SOP for Final Cutting";
                    (FlexGrdRiskana[8, 1]) = "SOP for Post process if any";
                    (FlexGrdRiskana[9, 1]) = "Packaging guidelines";
                    SW.SWRowHeaderNocomp(FlexGrdRiskana);
                    SW.SWRowHeaderNocomp(GrdSignOff);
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

        private void FlexGrdRiskana_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdRiskana.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdRiskana);
                    SW.SWRowHeaderNocomp(FlexGrdRiskana);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlexGrdRiskana);
                SW.SWRowHeaderNocomp(FlexGrdRiskana);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdRiskana, FlexGrdRiskana.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlexGrdRiskana);
            }
        }

        private void FlexGrdRiskana_DoubleClick(object sender, EventArgs e)
        {
            //int selectedRow = FlexGrdRiskana.Row;
            //    if (FlexGrdRiskana.ColSel == 2)
            //    {
            //        {
            //            Callsearch("Activity");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
            //            FrmV.ShowDialog(this);
            //        }
            //    }
            //    else if (FlexGrdRiskana.ColSel == 9)
            //    {
            //        {
            //            Callsearch("Responsibility");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
            //            FrmV.ShowDialog(this);
            //        }
            //    }
            //    else
            //    {
            //        MessageBox.Show("Please Select Activity and Responsibility");
            //    }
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
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlexGrdRiskana))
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

        private void TbCtrlAPQP_SelectedIndexChanged_1(object sender, EventArgs e)
        {

            try
            {
                if (TbCtrlAPQP.SelectedTab.Text == "Edit")
                {
                    FlexGrdRiskana.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    //GrdDetails();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    SW.SWRowHeaderNocomp(FlexGrdRiskana);
                    SW.SWRowHeaderNocomp(GrdSignOff);
                    FlexGrdRiskana.Rows.Add(9);
                    (FlexGrdRiskana[1, 1]) = "SOP for Cold Feed /Hot Feed extrusion(Inner & Outer)";
                    (FlexGrdRiskana[2, 1]) = "SOP for Knitting / Braiding(Vertical or Horizontal)";
                    (FlexGrdRiskana[3, 1]) = "SOP Sheet Out Process for Silicon Hoses";
                    (FlexGrdRiskana[4, 1]) = "SOP for Pre Cutting";
                    (FlexGrdRiskana[5, 1]) = "SOP for Hose Building";
                    (FlexGrdRiskana[6, 1]) = "SOP for Vulcanizing";
                    (FlexGrdRiskana[7, 1]) = "SOP for Final Cutting";
                    (FlexGrdRiskana[8, 1]) = "SOP for Post process if any";
                    (FlexGrdRiskana[9, 1]) = "Packaging guidelines";
                    SW.SWRowHeaderNocomp(FlexGrdRiskana);
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        FlexGrdRiskana.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                        SW.SWRowHeaderNocomp(FlexGrdRiskana);
                        SW.SWRowHeaderNocomp(GrdSignOff);
                        FlexGrdRiskana.Rows.Add(9);
                        (FlexGrdRiskana[1, 1]) = "SOP for Cold Feed /Hot Feed extrusion(Inner & Outer)";
                        (FlexGrdRiskana[2, 1]) = "SOP for Knitting / Braiding(Vertical or Horizontal)";
                        (FlexGrdRiskana[3, 1]) = "SOP Sheet Out Process for Silicon Hoses";
                        (FlexGrdRiskana[4, 1]) = "SOP for Pre Cutting";
                        (FlexGrdRiskana[5, 1]) = "SOP for Hose Building";
                        (FlexGrdRiskana[6, 1]) = "SOP for Vulcanizing";
                        (FlexGrdRiskana[7, 1]) = "SOP for Final Cutting";
                        (FlexGrdRiskana[8, 1]) = "SOP for Post process if any";
                        (FlexGrdRiskana[9, 1]) = "Packaging guidelines";
                        SW.SWRowHeaderNocomp(FlexGrdRiskana);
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

            SW.SWRowHeaderNoComp(FGrdAnalysis);

        }

        private void TxtALocationName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FGrdAnalysis_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FGrdAnalysis.Row;
                if (FGrdAnalysis.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FGrdAnalysis[selectedRow, 1]) != "")
                        {
                            if (FGrdAnalysis.ColSel == 8)
                            {
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FGrdAnalysis[selectedRow, 2]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = sps[0];
                                DisplayHeaderTable("SelectHd", Convert.ToString(FGrdAnalysis[selectedRow, 2]));
                                DisplayDtTable("SelectDt", Convert.ToString(FGrdAnalysis[selectedRow, 2]));
                                DisplayDtTable2(sp);
                                TbCtrlAPQP.SelectedTab = Add;
                                TxtELocation.Focus();
                                SW.SWFormButtonStatus(this, "Update");
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (FGrdAnalysis.ColSel == 9)
                            {
                               
                                
                                string Entry = Convert.ToString(FGrdAnalysis[selectedRow, 1]);
                                string TblPlanNo = SW.SWGet_Name("EntryNo", "Tbl_MouldingHostHd", "EntryNo", Entry);
                                //if (Entry == TblPlanNo)
                                //{

                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteMouldSpecification("", Convert.ToString(FGrdAnalysis[selectedRow, 2]), "", "Delete", "", "");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        //DtData.Rows.Clear();
                                        FGrdAnalysis.Rows.Count = 1;
                                        FGrdAnalysis.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                                    }
                                }

                            }
                        }
                    }
                }
            //}
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShow_Click_1(object sender, EventArgs e)
        {
            try
            {
                FillGrid();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void BtnGet_Click_1(object sender, EventArgs e)
        {
            FGrdAnalysis.Rows.Count = 1;

            DataTable DS = new DataTable();
            DS = BL.selectMouldSpecification("", TxtEEntryNo.Text,"","Get","","");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdAnalysis.Rows.Add();
                    // FlexAppotEdit[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();
                    FGrdAnalysis[i + 1, 1] = DS.Rows[i]["LocationCode"].ToString();
                    FGrdAnalysis[i + 1, 2] = DS.Rows[i]["EntryNo"].ToString();
                    FGrdAnalysis[i + 1, 3] = Convert.ToDateTime(DS.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FGrdAnalysis[i + 1, 4] = DS.Rows[i]["PartNo"].ToString();
                    FGrdAnalysis[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Rows[i]["PartNo"].ToString());
                    FGrdAnalysis[i + 1, 6] = DS.Rows[i]["CustCode"].ToString();
                    FGrdAnalysis[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[i]["CustCode"].ToString());
                    
                }
            }
            SW.SWRowHeaderNocomp(FGrdAnalysis);
        }

        private void TxtELocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                FrmView fv = new FrmView(this, "MouldSpecification");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SPart");
                FrmView fv = new FrmView(this, "MouldSpecification");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SCustomer");
                FrmView fv = new FrmView(this, "MouldSpecification");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click_1(object sender, EventArgs e)
        {
            TxtELocation.Clear();
            TxtELocationName.Clear();
         
            TxtFromDt.Clear();
            TxtToDt.Clear();
            TxtEEntryNo.Clear();
            TxtEAccYr.Clear();
        }

        private void TxtEEntryNo_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                Callsearch("SEntryNo");
                FrmView fv = new FrmView(this, "MouldSpecification");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part");
                FrmView fv = new FrmView(this, "MouldSpecification");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSignOff_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.F2)
            {
                if (GrdSignOff.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdSignOff);
                    SW.SWRowHeaderNocomp(GrdSignOff);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdSignOff);
                SW.SWRowHeaderNocomp(GrdSignOff);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdSignOff, GrdSignOff.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdSignOff);
            }
        }

        private void TxtEEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SEntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SEntryNo");
                        FrmView fv = new FrmView(this, "MouldSpecification");
                        fv.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEEntryNo_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtEEntryNo.Text != "")
            //    {
            //        FGrdAnalysis.Rows.Count = 1;
            //        DataTable DS = new DataTable();
                   
            //        DS = BL.selectMouldSpecification("",TxtEEntryNo.Text,TxtEAccYr.Text, "SelectHd","","");
            //        int row = DS.Rows.Count;
            //        if (row > 0)
            //        {
            //            for (int i = 0; i < row; i++)
            //            {
            //                FGrdAnalysis.Rows.Add();
            //                FGrdAnalysis[i + 1, 1] = DS.Rows[i]["LocationCode"].ToString();
            //                FGrdAnalysis[i + 1, 2] = DS.Rows[i]["EntryNo"].ToString();
            //                FGrdAnalysis[i + 1, 3] = Convert.ToDateTime(DS.Rows[i]["EntryDt"]).ToString("dd/MM/yyyy");

            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
                FrmV.Show(this);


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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtPartNo_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part");
                FrmView fv = new FrmView(this, "MouldSpecification");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MouldSpecification");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }


    }

}

