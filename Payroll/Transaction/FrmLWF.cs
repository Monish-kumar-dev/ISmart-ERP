using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class FrmLWF : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;

        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
    
         DataTable dt = new DataTable();

         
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

        public FrmLWF()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobCard_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);

                DtData.Columns.Add(new DataColumn("LocationCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("LWFNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("IncNo", typeof(int)));
                DtData.Columns.Add(new DataColumn("AccYear", typeof(String)));
                DtData.Columns.Add(new DataColumn("LWFDate", typeof(String)));
                DtData.Columns.Add(new DataColumn("EmppCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("EmppName", typeof(String)));
                DtData.Columns.Add(new DataColumn("EmppContri", typeof(String)));
                DtData.Columns.Add(new DataColumn("EmployerContri", typeof(String)));
                DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
                DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));

                SW.SetFunctionalrights("HR", "LWF");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                TxtLwfDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                FillGrid();
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        protected void CodeGen()
        {
            //_intIncNo = SW.SWGetMaxCode("Tbl_SubConPoSchHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
            _intIncNo = SW.SWGetMaxCode("Tbl_LWF", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
            TxtLwf.Text = "LWF"+ Convert.ToString(string.Format("{0:D3}", _intIncNo));
            TxtLwfDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            TxtAccyear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

        private void DeleteTable(String Type)
        {
            try
            {
                DataTable DtDelete = new DataTable();
                DtDelete = BL.JobCardSelect(Type, TxtLocationCode.Text + TxtLwf.Text + "/" + TxtAccyear.Text,"","","","");
                ErrorResult = BL.checkErrorinDatatable(DtDelete);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtDelete.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);                                  
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGen();
                }
                DataTable DtInsert = new DataTable();
                string com = TxtLocationCode.Text + TxtLwf.Text + '/' + TxtAccyear.Text;
                DtData.Rows.Clear();
                DtAllocate.Rows.Clear();
                DataRow DRow = null;

                for (int i = 2; i < GrdLwf.Rows.Count-2; i++)
                {
                    
                        DRow = DtData.NewRow();
                        DRow["LWFNo"] = Convert.ToString(com);
                        DRow["LWFDate"] = TxtLwfDate.Text;

                        if (StrAction == "Update")
                        {
                            DRow["IncNo"] = TxtLwf.Text;
                        }
                        else
                        {
                            DRow["IncNo"] = _intIncNo;
                        }
                        DRow["AccYear"] = TxtAccyear.Text;
                        DRow["EmppCode"] = Convert.ToString(GrdLwf[i, 1]);
                        DRow["EmppName"] = Convert.ToString(GrdLwf[i, 2]);
                        DRow["EmppContri"] = Convert.ToString(GrdLwf[i, 3]);
                        DRow["EmployerContri"] = Convert.ToString(GrdLwf[i, 4]);
                        DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                        DRow["EntryDate"] = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        DRow["LocationCode"] = TxtLocationCode.Text;
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                   
                }
                DtInsert = BL.LWF(TxtLocationCode.Text,TxtLocationCode.Text + TxtLwf.Text + '/' + TxtAccyear.Text,TxtLwfDate.Text,TxtAccyear.Text, FlagType, DtAllocate);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SetFunctionalrights("HR", "LWF");
                    SW.SWFormButtonStatus(this, StrAction);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtLwf.ReadOnly = true;
                    GrdLwf.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    Dtp1.Value = DateTime.Now;
                    TxtLocationCode.Focus();
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                         
                    case "Location":
                        SW.SWComSearch("Select Distinct a.LocationCode,b.LocationName from Tbl_EmployeeMaster a,Tbl_Location b where a.LocationCode=b.LocationCode", "Location", "a.LocationCode", "b.LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "LWf":
                        SW.SWComSearch("select LocationCode,LWFNo,LWFDate,AccYear from Tbl_LWF", "Location", "LocationCode", "LWFNo", this, "", "Location Code", "LWF No", "Asc", "LWFDate", "LWF Date", "AccYear", "Account Year", "", "", "", "", "", "", "", 0, "");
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                   

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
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

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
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

        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("JobWo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobCard");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

        public void DisplayDtTable(string LwfNo)
        {
            try
            {
                


                DataTable dt = BL.SelectLwf("Select", LwfNo);
                //if (dt.Rows.Count > 0)
                //{

                for (int i = 0; i < GrdLwf.Cols.Count; i++)
                    GrdLwf[0, i] = "LWF " + SW.AccountYear().ToString();
               
                GridHeading();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        //GrdSubAssemply.Rows.Add();
                        //GrdSubAssemply.Rows[i].Cells[0].Value = dt.Rows[i]["SubAssJobCardNo"].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        //GrdSubAssemply.Rows[i].Cells[1].Value = dt.Rows[i]["ItemCode"].ToString();
                        //GrdSubAssemply.Rows[i].Cells[2].Value = dt.Rows[i]["ItemName"].ToString();
                        //GrdSubAssemply.Rows[i].Cells[4].Value = dt.Rows[i]["BOMQty"].ToString();
                        //GrdSubAssemply.Rows[i].Cells[3].Value = dt.Rows[i]["UOM"].ToString();
                        //GrdSubAssemply.Rows[i].Cells[5].Value = dt.Rows[i]["StockQty"].ToString();
                        //GrdSubAssemply.Rows[i].Cells[6].Value = dt.Rows[i]["SAQty"].ToString();
                        //GrdSubAssemply.Rows[i].Cells[7].Value = dt.Rows[i]["JobCardQty"].ToString();
                        //GrdSubAssemply.Rows[i].Cells[8].Value = dt.Rows[i]["EqualItemCode"].ToString();
                        //GrdSubAssemply.Rows[i].Cells[9].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["EqualItemCode"].ToString());
                        //GrdSubAssemply.Rows[i].Cells[10].Value = dt.Rows[i]["EqualStkQty"].ToString();
                        //GrdSubAssemply.Rows[i].Cells[11].Value = dt.Rows[i]["EqualIssQty"].ToString();




                        int Row1 = GrdLwf.Rows.Count;
                        GrdLwf.Rows.Add();
                      


                        GrdLwf[i + 2, 1] = dt.Rows[i]["EmppCode"].ToString();
                        GrdLwf[i + 2, 2] = dt.Rows[i]["EmppName"].ToString();
                        GrdLwf[i + 2, 3] = dt.Rows[i]["EmppContri"].ToString();
                        GrdLwf[i + 2, 4] = dt.Rows[i]["EmployerContri"].ToString();

                        GrdLwf.Cols[0].Width = 50;
                        GrdLwf.Cols[1].Width = 100;
                        GrdLwf.Cols[2].Width = 200;
                        GrdLwf.Cols[3].Width = 150;
                        GrdLwf.Cols[4].Width = 150;

                        GrdLwf.Rows[0].AllowMerging = true;
                        GrdLwf.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                       
                        TxtLocationCode.Text = dt.Rows[i]["LocationCode"].ToString();
                        TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString(), "", "", "", "");
                        TxtLwfDate.Text = dt.Rows[i]["LWFDate"].ToString();
                        TxtAccyear.Text = dt.Rows[i]["AccYear"].ToString();

                        

                        

                       

                    }
                    RowHeaderNoComp(GrdLwf);
                    
                //}



                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

       


        private void TxtJobdate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtLwfDate);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

     

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtLwfDate.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                //TxtSchdate.Text = Convert.ToDateTime(Dtp2.Text).ToString("dd/MM/yyyy");
                //if (TxtSchdate.Text != "")
                //{
                //    if (SW.EntryDtChkGrt("Schedule Date", Convert.ToDateTime(TxtJobdate.Text), Convert.ToDateTime(TxtSchdate.Text), "JobCard Date") == false)
                //    {
                //        TxtSchdate.Clear();
                //    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        








        private void TxtAccyear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccyear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmJobCard_FormClosing(object sender, FormClosingEventArgs e)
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
                    cmd.Dispose();
                    con.Close();
                    Environment.Exit(0);
                }
                SW.SetFunctionalrights("HR", "LWF");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

    
      

        private void TxtSJobcard_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.SelectLwf("Select", TxtSLWF.Text);
                //for (int i = 0; i < DT.Rows.Count; i++)
                //{
                //    GrdType.Rows.Add();
                //    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["LocationCode"].ToString();
                //    GrdType.Rows[i].Cells[1].Value = DT.Rows[i]["LWFNo"].ToString();
                //    GrdType.Rows[i].Cells[2].Value = Convert.ToDateTime(DT.Rows[i]["LWFDate"]).ToString("dd/MM/yyyy");
                //    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["AccYear"].ToString();
                   
                //}
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = DT;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }         
        }

        private void FillGrid()
        {
            try
            {
                //GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.SelectLwf("Fill", "");
                //for (int i = 0; i < DT.Rows.Count; i++)
                //{
                //    GrdType.Rows.Add();
                //    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["LocationCode"].ToString();
                //    GrdType.Rows[i].Cells[1].Value = DT.Rows[i]["LWFNo"].ToString();
                //    GrdType.Rows[i].Cells[2].Value = Convert.ToDateTime(DT.Rows[i]["LWFDate"]).ToString("dd/MM/yyyy");
                //    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["AccYear"].ToString();
                //}
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = DT;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }         
        }
        private void FillGrid1()
        {
            try
            {
                
                DataTable DT = new DataTable();
                DT = BL.SelectLwf("Fill1", "");
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = DT;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FrmJobCard_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "JobCard", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "JobCard", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                BtnSubmit.Enabled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 4)
                    {
                        FrmJobCard_Activated("", e);
                        SW.SetFunctionalrights("HR", "LWF");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        BtnSubmit.Enabled = true;
                        TxtLocationCode.Text = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                        
                        string spJobOrdNo = Convert.ToString(GrdType.CurrentRow.Cells[1].Value);
                        string[] spsjobord;
                        spsjobord = spJobOrdNo.Split("/".ToCharArray());
                        string SplitJobOrdNo = spsjobord[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));

                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells[1].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtLwf.Text = SplitJobOrdNo + "/" + sps[1].ToString();
                        //TxtAccyear.Text = sps[2];
                        GrdLwf.Rows[0].AllowMerging = true;
                        GrdLwf.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[1].Value));
                        TbJobCard.SelectedTab = Add;

                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 5)
                    {
                        FrmJobCard_Activated("", e);
                        SW.SetFunctionalrights("HR", "LWF");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                      
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectLwf("Delete", Convert.ToString(GrdType.CurrentRow.Cells[1].Value));
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSLWF.Clear();
                                    FillGrid();
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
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

        private void TxtSJobcard_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LWf");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Laber");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSJobcard_Enter(object sender, EventArgs e)
        {
            try
            {
                label25.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSJobcard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("LWf");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Laber");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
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

        private void TxtSJobcard_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("LWf");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Laber");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void TxtSJobcard_Leave(object sender, EventArgs e)
        {
            try
            {
                label25.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSLWF.Clear();
                DataTable DT = new DataTable();
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = DT;
                FillGrid1();
              
                TxtSLWF.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
                    
                    if (MdlAuto.StrUpate == "0")
                    {
                        MessageBox.Show("Update Allowed", SW.strCompanyName);
                        return;
                    }
                    
                   
                }
                if (TxtLwf.Text == "")
                {
                    MessageBox.Show("LWF No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLwf.Focus();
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
                    SW.SetFunctionalrights("HR", "LWF");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdLwf.Rows.Count = 2;
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    //GridHeading();
                    TxtLwfDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                     
                   // FillGrid();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TbJobCard_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbJobCard.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    GrdLwf.Rows.Count=2;
                    GridHeading();
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    FillGrid();
                    TxtLwfDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                   
                }
                if (StrAction == "Cancel")
                {
                    SW.SWCntrlsClear(this);
                    //GrdSubAssemply.Rows.Clear();
                    GridHeading();
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtLocationCode.Focus();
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
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Laber");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(LblLoc, LblHlp, 0);
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Laber");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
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
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Laber");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHlp.Visible = false;
            }
        }

       


    

        private void TxtJobOrderNo_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                CodeGen();
            }
           
        }


        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                CodeGen();
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_LWF", "AccYear", TxtAccyear.Text) == false)
                    {
                        TxtLocationCode.Clear();
                        TxtLocationName.Clear();
                        TxtLocationCode.Focus();

                    }
                }
            }
           
        }

  

        private void GridHeading()
        {


            GrdLwf.Rows.Count = 2;
            GrdLwf.Cols.Count = 5;
            GrdLwf.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 1, GrdLwf.Rows.Count, GrdLwf.Cols.Count);
            GrdLwf.Rows.Count = 2;

            GrdLwf.Rows[0].AllowMerging = true;
            GrdLwf.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;


            GrdLwf[1, 0] = "SL No";
            GrdLwf[1, 1] = "Employee Code";
            GrdLwf[1, 2] = "Employee Name";
            GrdLwf[1, 3] = "Employee Contribution";
            GrdLwf[1, 4] = "Employer Contribution";


            for (int i = 0; i < GrdLwf.Cols.Count; i++)
                GrdLwf[0, i] = "LWF " + SW.AccountYear().ToString();


            //Column numericCol = GridJobCardSA.Cols[8];
            //numericCol.Caption = "Numeric";
            //numericCol.DataType = typeof(double);
            //numericCol.Format = "N2";






            //CellStyle NewStyle = GrdLwf.Styles.Add("NewStyle");
            //for (int i = 1; i < 6; i++)
            //{
            //    NewStyle.BackColor = System.Drawing.Color.LightBlue;
            //    GrdLwf.SetCellStyle(0, i, NewStyle);
            //}

            //CellStyle NewStyle2 = GrdLwf.Styles.Add("NewStyle2");
   
            //for (int i = 9; i < 14; i++)
            //{
            //    NewStyle2.BackColor = System.Drawing.Color.DeepSkyBlue;
            //    GrdLwf.SetCellStyle(0, i, NewStyle2);
            //}
            

        }

        public void RowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 2; y++)
                {
                    GV[y + 2, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
           
                dt = BL.SelectLwf("Employee",TxtLwf.Text);
                if (dt.Rows.Count > 0)
                {
                    //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                    GrdLwf.Rows.Count = 2;
                    GrdLwf.Rows.Fixed = 2;
                    GrdLwf.Cols.Count = 5;
                    // allow merging (that's the whole point)

                    //set merging, dragging and freezing permissions
                    GrdLwf.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdLwf.AllowDragging = AllowDraggingEnum.Both;
                    GrdLwf.AllowFreezing = AllowFreezingEnum.Both;


                   
                    for (int i = 0; i < GrdLwf.Cols.Count; i++)
                        GrdLwf[0, i] = "LWF " + SW.AccountYear().ToString();

                    GrdLwf[1, 0] = "SI NO";
                    GrdLwf[1, 1] = "Employee Code";
                    GrdLwf[1, 2] = "Employee Name";
                    GrdLwf[1, 3] = "Employee Contribution";
                    GrdLwf[1, 4] = "Employer Contribution";

                    GrdLwf.Cols[0].Width = 50;
                    GrdLwf.Cols[1].Width = 100;
                    GrdLwf.Cols[2].Width = 200;
                    GrdLwf.Cols[3].Width = 150;
                    GrdLwf.Cols[4].Width = 150;
                    



                    GrdLwf.Rows[0].AllowMerging = true;
                    GrdLwf.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                   


                }
                for (int i = 0; i <= dt.Rows.Count-1; i++)
                {
                    GrdLwf.Rows.Add();
                    GrdLwf[GrdLwf.Rows.Count - 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                    GrdLwf[GrdLwf.Rows.Count - 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                    GrdLwf[GrdLwf.Rows.Count - 1, 3] = 10;
                    GrdLwf[GrdLwf.Rows.Count - 1, 4] = 20;
                   

                }
                RowHeaderNoComp(GrdLwf);
                GrdLwf.SubtotalPosition = SubtotalPositionEnum.BelowData;
                //for (int c = 3; c < GrdLwf.Cols.Count; c++)
                //{
                GrdLwf.Subtotal(AggregateEnum.Sum, 1, -1, 3);
                GrdLwf.Subtotal(AggregateEnum.Sum, 1, -1, 4);
                   
                //}
                
                GrdLwf.Rows.Add();
            }

        private void TxtLocationCode_Validated(object sender, EventArgs e)
        {
          
        }
        }

     
    }

            
      