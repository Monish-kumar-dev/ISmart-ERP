using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using C1.Win.C1FlexGrid;
using System.Windows.Forms;
using System.Data.SqlClient;



namespace SWOT_MFG
{
    public partial class FrmChainStore : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc;
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        int _intIncNo;
        private int Select = 5;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        public FrmChainStore()
        {
            InitializeComponent();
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

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {

                TxtChainDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtChainDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtChainDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    _intIncNo = SW.SWGetMaxCode("ChainStoreHd", "IncNo", "", "", "", "");
                    TxtIncno.Text = Convert.ToString(_intIncNo);
                    TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    TxtChainStoreNo.Text = "CH" + TmpInc;
                    TxtIncno.Text = TmpInc;
                   
                }
            
        }

       
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
              
                case "ChainNo":
                    SW.SWComSearch("ServiceCallsearch3", "EDITCHAIN", "ChainNo", "", "", "", "", "", "", "", "", "");
                    break;
                case "HeadOffice":
                    SW.SWComSearch("ServiceCallsearch3", "HEADOFFICE", "HeadOffice", "", "", "", "", "", "", "", "", "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
               
                  
                case "ChainNo":
                    TxtSserviceCenterCode.Text = FrmViewNew.listvar;
                   
                    break;
                case "HeadOffice":
                    txtHead.Text = FrmViewNew.listvar;
                    txtHeadOffice.Text = FrmViewNew.ListSubVar;
                     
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



        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                if (!SW.ServiceChkRepeatData("ChainStoreHd", "ChainStoreName", TxtStoreName.Text, "This Chain Store Name:" + " " + TxtStoreName.Text) == true)
                {
                    return;
                }
                //CodeGen();
            }
            if (StrAction == "Save")
            {
                if (TxtStoreName.Text != "")
                {

                    if (ChkInnerQtyLinqStock() == false)
                    {
                        return;
                    }
                }
            }

            label2.Visible = true;
            progressBar1.Visible = true;
            progressBar1.Minimum = 1;
            // Set Maximum to the total number of Users created.
            //GrdChainStore.Visible = false;
            // Set the initial value of the ProgressBar.
            progressBar1.Value = 1;
            // Set the Step property to a value of 1 to represent each user is being created.
            progressBar1.Step = 1;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
           
            DtData.Columns.Add(new DataColumn("CustomerCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ChkApproved", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(String)));
            progressBar1.Maximum = GrdChainStore.Rows.Count;
            for (int i = 1; i < GrdChainStore.Rows.Count; i++)
            {
               
                int Approved = Convert.ToInt16(GrdChainStore[i, 5]);
                DRow = DtData.NewRow();
              //  DRow["ServiceCenderSlno"] = Convert.ToString(TmpInc);
                DRow["CustomerCode"] = Convert.ToString(GrdChainStore[i, 1]);
                DRow["ChkApproved"] = Approved;
                DRow["SlNo"] = Convert.ToInt32(i);
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDatetime"] = SW.SWDateNow().ToString();                
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
                progressBar1.PerformStep();
                Num();
            }
            label2.Visible = false;
            progressBar1.Visible = false;
            if (StrAction == "Save")
            {
                if (!SW.ServiceChkRepeatData("ChainStoreHd", "ChainStoreName", TxtStoreName.Text, "This Chain Store Name:" + " " + TxtStoreName.Text) == true)
                {
                    return;
                }
                CodeGen();
            }
            if (StrAction == "Save")
            {
                if (TxtStoreName.Text != "")
                {

                    if (ChkInnerQtyLinqStock() == false)
                    {
                        return;
                    }
                }
            }
            dt.Rows.Clear();
            
            dt = BL.ChainStore(Convert.ToInt32(TmpInc).ToString(), TxtChainStoreNo.Text, TxtStoreName.Text, TxtChainDate.Text, MdlAuto.StrUserName, SW.SWDateNow(), TxtNoofstore.Text, Type, txtHead.Text, DtAllocate);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show(" Chain Code " + TxtChainStoreNo.Text + "" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                cmbPageSize.Text = Convert.ToString("10");
                this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                lblPageDesc.Visible = false;
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPageNo.Text = "1";
                FillGrid1();
                TxtChainStoreNo.Focus();
                //GrdChainStore.Rows.Count = 1;
                //GrdChainStore.Rows.Count = 2;
               // TxtChainStoreNo.Enabled = true;
                CustFill();
                TxtStoreName.Enabled = true;
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
              
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
      
        private void Num()
        {
            int percent = (int)(((double)progressBar1.Value / (double)progressBar1.Maximum) * 100);
            //progressBar1.Refresh();
            progressBar1.CreateGraphics().DrawString(percent.ToString() + "%",
                                                     new Font("Bodoni MT", (float)10, FontStyle.Regular),
                                                     Brushes.Black,
                                                     new PointF(progressBar1.Width / 2 - 10, progressBar1.Height / 2 - 7));
        }

        private void CustFill()
        {
            label2.Visible = true;
            progressBar1.Visible = true;
            progressBar1.Minimum = 1;
            // Set Maximum to the total number of Users created.
        //   GrdChainStore.Visible = false;
            // Set the initial value of the ProgressBar.
            progressBar1.Value = 1;
            // Set the Step property to a value of 1 to represent each user is being created.
            progressBar1.Step = 1;

            DataTable dt = new DataTable();
            dt = BL.SelectChainStore("", "", "FillCust", "", "","", "", "");
            //GrdChainStore.DataSource = dt;
            progressBar1.Maximum = dt.Rows.Count;
          
            if (dt.Rows.Count > 0)
            {
                GrdChainStore.SetDataBinding(dt, "", true);
                GrdChainStore.Cols[1].Name = "CustomerCode";
                GrdChainStore.Cols[2].Name = "CustomerName";
                GrdChainStore.Cols[3].Name = "state";
                GrdChainStore.Cols[4].Name = "City";
                GrdChainStore.Cols[5].Name = "Sel";
                GrdChainStore.Cols[5].AllowEditing = true;
                SW.SWRowHeaderNocomp(GrdChainStore);
            
                label2.Visible = false;
                progressBar1.Visible = false;

            }
          
        }
        private void CustFill1()
        {
            label2.Visible = true;
            progressBar1.Visible = true;
            progressBar1.Minimum = 1;
            // Set Maximum to the total number of Users created.
            //   GrdChainStore.Visible = false;
            // Set the initial value of the ProgressBar.
            progressBar1.Value = 1;
            // Set the Step property to a value of 1 to represent each user is being created.
            progressBar1.Step = 1;
            GrdChainStore.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectChainStore("", "", "FillCust", "", "", "", "", "");
            progressBar1.Maximum = dt.Rows.Count;

            if (dt.Rows.Count > 0)
            {
                GrdChainStore.SetDataBinding(dt, "", true);
                GrdChainStore.Cols[1].Name = "CustomerCode";
                GrdChainStore.Cols[2].Name = "CustomerName";
                GrdChainStore.Cols[3].Name = "state";
                GrdChainStore.Cols[4].Name = "City";
                GrdChainStore.Cols[5].Name = "Sel";
                this.GrdChainStore.Cols[5].AllowEditing = true;
                SW.SWRowHeaderNocomp(GrdChainStore);

                label2.Visible = false;
                progressBar1.Visible = false;

            }

        }

        private void FillGrid1()
        {
            flxGrdServicesDealer.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectChainStore("", "", "FillGrid1", "", "", "", CurrentPageIndex.ToString(), cmbPageSize.Text);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    flxGrdServicesDealer.Rows.Add();
                    flxGrdServicesDealer[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    flxGrdServicesDealer[i + 1, 1] = dt.Rows[i]["ChainStoreNo"].ToString();
                    flxGrdServicesDealer[i + 1, 2] = dt.Rows[i]["ChainStoreName"].ToString();
                    flxGrdServicesDealer[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["ChainStoreDate"].ToString()).ToString("dd/MM/yyyy");
                    flxGrdServicesDealer[i + 1, 4] = dt.Rows[i]["Total"].ToString();
                }
            }
         }

        private void FillGrid()
        {
            flxGrdServicesDealer.Rows.Count = 1;
            DataTable dt = new DataTable();             
                dt = BL.SelectChainStore("", "", "FillGrid", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        flxGrdServicesDealer.Rows.Add();
                        //   flxGrdServicesDealer[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                        flxGrdServicesDealer[i + 1, 1] = dt.Rows[i]["ChainStoreNo"].ToString();
                        flxGrdServicesDealer[i + 1, 2] = dt.Rows[i]["ChainStoreName"].ToString();
                        flxGrdServicesDealer[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["ChainStoreDate"].ToString()).ToString("dd/MM/yyyy");
                        flxGrdServicesDealer[i + 1, 4] = dt.Rows[i]["Total"].ToString();
                    }
                    SW.SWRowHeaderNocomp(flxGrdServicesDealer);
                }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                label2.Visible = true;
                progressBar1.Visible = true;
                progressBar1.Minimum = 1;
                // Set Maximum to the total number of Users created.
              //  GrdChainStore.Visible = false;
                // Set the initial value of the ProgressBar.
                progressBar1.Value = 1;
                // Set the Step property to a value of 1 to represent each user is being created.
                progressBar1.Step = 1;
                DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
           
            DtData.Columns.Add(new DataColumn("CustomerCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ChkApproved", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(String)));
            progressBar1.Maximum = GrdChainStore.Rows.Count;
            for (int i = 1; i < GrdChainStore.Rows.Count; i++)
            {
               
                int Approved = Convert.ToInt16(GrdChainStore[i, 5]);
                DRow = DtData.NewRow();
              //  DRow["ServiceCenderSlno"] = Convert.ToString(TmpInc);
                DRow["CustomerCode"] = Convert.ToString(GrdChainStore[i, 1]);
                DRow["ChkApproved"] = Approved;
                DRow["SlNo"] = Convert.ToInt32(i);
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDatetime"] = SW.SWDateNow().ToString();                
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
                progressBar1.PerformStep();
                Num();
            }
            label2.Visible = false;
            progressBar1.Visible = false;
            dt.Rows.Clear();
            dt = BL.ChainStore("", "", "", "", MdlAuto.StrUserName, SW.SWDateNow(), "", "Check", "",DtAllocate);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            string s = ( dt.Rows[0]["Column1"]).ToString();
            TxtNoofstore.Text = s;
            if (Convert.ToInt64(dt.Rows[0]["Column1"]) > 0)
            {
                if (BtnSubmit.Text == "&Submit")                
                
                {
                    StrAction = "Save";
                    Save();
                }
                else
                {

                    StrAction = "Update";
                    Save();
                }
            }
            else
            {
                MessageBox.Show("Select One Approval");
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
        public void Save()
        {
            if (SW.ValidateForm(this))
            {
                if (StrAction == "Update")
                {
                    if (ChkLinqUpdate() == false)
                    {
                        return;
                    }
                }
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                
            }
        }


        private void FrmServicesVsDealer_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void FrmServicesVsDealer_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmServicesVsDealer_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            new FormBorderizer(this.Controls);
            SW.SWRowHeaderNocomp(GrdChainStore);
            SW.SWRowHeaderNocomp(flxGrdServicesDealer);
            GrdChainStore.Rows.Count = 2;

           // TxtChainStoreNo.Focus();
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");           
            TxtChainStoreNo.Text = "";
            //GrdChainStore.set_ColWidth(1, 225);
            //GrdChainStore.set_ColWidth(2, 150);
            //GrdChainStore.set_ColWidth(3, 150);
            //GrdChainStore.set_ColWidth(4, 150);
         
            Column checkboxCol = GrdChainStore.Cols[Select];
            checkboxCol.DataType = typeof(Boolean);
            checkboxCol.Width = 75;
            label2.Visible = false;
            progressBar1.Visible = false;
            GrdChainStore.Cols[5].AllowEditing = true;
           // FillGrid("Fill");
            cmbPageSize.Text = Convert.ToString("10");
            this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
            lblPageDesc.Visible = false;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");    
        }
        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectChainStore("", "", "FillGrid", "", "", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0)
            {
                this.TotalPage += 1;
            }
        }
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                ////flxGrdServicesDealer.Rows.Count = 1;
                CustFill();
                TxtChainStoreNo.BackColor = Color.LightGray;
                TxtChainStoreNo.Enabled = false;

                TxtStoreName.Focus();
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
            }    
        }

        private void TxtSserviceCenterCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ChainNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ChainStore");
            FrmV.ShowDialog(this);
        }

        private void TxtSserviceCenterCode_Enter(object sender, EventArgs e)
        {
            LBLHELP.Visible = true;
        }

        private void TxtSserviceCenterCode_Leave(object sender, EventArgs e)
        {
            LBLHELP.Visible = true;
        }

        private void TxtSserviceCenterCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ChainNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ChainStore");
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

        private void TxtSserviceCenterCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ChainNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ChainStore");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        public void DisplayDtTable(String ServiceCenterCode, String Type)
        {
            DataTable DS = new DataTable();
            DS = BL.SelectChainStore(ServiceCenterCode, "", "SelectDt", "", "", "", "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {

                GrdChainStore.SetDataBinding(DS, "", true);
                GrdChainStore.Cols[1].Name = "CustomerCode";
                GrdChainStore.Cols[2].Name = "CustomerName";
                GrdChainStore.Cols[3].Name = "state";
                GrdChainStore.Cols[4].Name = "City";
                GrdChainStore.Cols[5].Name = "Flag";
                this.GrdChainStore.Cols[5].AllowEditing = true;
                SW.SWRowHeaderNocomp(GrdChainStore);
            
            }
        }

        private void flxGrdServicesDealer_Click(object sender, EventArgs e)
        {
           
        }

        private void TbCtrl_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrl.SelectedTab.Text == "Edit")
            {
                FillGrid();
                
                    if (BtnSubmit.Text == "&Submit")
                    {
                        TxtChainStoreNo.Clear();
                       
                    }
                  
                    FillGrid1();
                    if (Convert.ToDouble(flxGrdServicesDealer.Rows.Count) > 1)
                    {
                        cmbPageSize.Text = "10";
                        this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    }
               
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    
                }
                ////flxGrdServicesCenter.Rows.Count = 2;
                TxtSserviceCenterCode.Clear();
                
            }
        }

        private void FrmServicesVsDealer_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            else if (e.KeyChar == 39)
            {
                e.Handled = true;
            }
            SW.EscapeEvent(this, e);
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            groupBox3.Visible = false;
            TxtSserviceCenterCode.Clear();
            FillGrid();
            TxtSserviceCenterCode.Focus();
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid1();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text= CurrentPageIndex.ToString();
                FillGrid1();
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid1();
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid1();
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                if (Convert.ToInt32(TxtPageNo.Text) > TotalPage && TotalPage > 0)
                {
                    MessageBox.Show(" Maximum pages are " + TotalPage + "");
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                }
            }
            else
            {
                TxtPageNo.Clear();
                TxtPageNo.Focus();
            }     
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillGrid1();
                }
                else
                {
                    MessageBox.Show(" Maximum pages are " + this.TotalPage + "");
                }
            }
            else
            {
                MessageBox.Show("Page Number Should Not be Empty");
            }
        }

        private void cmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            groupBox3.Visible = true;
            CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            TxtPageNo.Text = "1";
            FillGrid1();
            TxtPageNo_Validated("", e);
        }

        private void TxtSserviceCenterCode_TextChanged(object sender, EventArgs e)
        {
            
            if (TxtSserviceCenterCode.Text != "")
            {
                flxGrdServicesDealer.Rows.Count = 1;
                DataTable dt = new DataTable();
              
                dt = BL.SelectChainStore(TxtSserviceCenterCode.Text, "", "TextChanged", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        flxGrdServicesDealer.Rows.Add();
                        //   flxGrdServicesDealer[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                        flxGrdServicesDealer[i + 1, 1] = dt.Rows[i]["ChainStoreNo"].ToString();
                        flxGrdServicesDealer[i + 1, 2] = dt.Rows[i]["ChainStoreName"].ToString();
                        flxGrdServicesDealer[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["ChainStoreDate"].ToString()).ToString("dd/MM/yyyy");
                        flxGrdServicesDealer[i + 1, 4] = dt.Rows[i]["Total"].ToString();
                    }
                }

                SW.SWRowHeaderNocomp(flxGrdServicesDealer);

            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtServiceCenterName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void flxGrdServicesDealer_MouseClick(object sender, MouseEventArgs e)
        {
            if (flxGrdServicesDealer.MouseRow > 0)
            {
            int selectedRow = flxGrdServicesDealer.Row;

            if (Convert.ToString(flxGrdServicesDealer[selectedRow, 1]) != "")
            {
                FrmServicesVsDealer_Activated("", e);
                if (flxGrdServicesDealer.ColSel == 6)
                {
                    StrAction = "Update";
                    TxtChainStoreNo.Text = Convert.ToString(flxGrdServicesDealer[selectedRow, 1]);
                    TxtStoreName.Text = Convert.ToString(flxGrdServicesDealer[selectedRow, 2]);
                    TxtChainDate.Text = Convert.ToDateTime(SW.SWGet_Name("ChainStoreDate", "ChainStoreHd", "ChainStoreNo", Convert.ToString(flxGrdServicesDealer[selectedRow, 1]))).ToString("dd/MM/yyyy");
                    TxtIncno.Text = SW.SWGet_Name("IncNo", "ChainStoreHd", "ChainStoreNo", Convert.ToString(flxGrdServicesDealer[selectedRow, 1]));
                    TxtNoofstore.Text = SW.SWGet_Name("Total", "ChainStoreHd", "ChainStoreNo", Convert.ToString(flxGrdServicesDealer[selectedRow, 1]));
                    txtHead.Text = SW.SWGet_Name("HeadOffice", "ChainStoreHd", "ChainStoreNo", Convert.ToString(flxGrdServicesDealer[selectedRow, 1]));
                    txtHeadOffice.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", txtHead.Text);
                    DisplayDtTable(Convert.ToString(flxGrdServicesDealer[selectedRow, 1]), "SelectDt");
                    flxGrdServicesDealer.Col = 1;
                    SW.SWFormButtonStatus(this, "Update");
                    TbCtrl.SelectedTab = Add;
                    TxtChainStoreNo.Enabled = false;
                    TxtStoreName.Enabled = false;
                }
                else if (flxGrdServicesDealer.ColSel == 7)
                {

                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        flxGrdServicesDealer.Col = 1;
                        String StrDeleteErrorResult;
                        DataTable DeleteDtData = new DataTable();
                        DeleteDtData = BL.SelectChainStore(Convert.ToString(flxGrdServicesDealer[selectedRow, 1]), "", "Delete", "", "", "", "", "");
                           
                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                        if (StrDeleteErrorResult == "547")
                        {
                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                        }
                        else if (StrDeleteErrorResult == "No Error")
                        {
                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            TxtSserviceCenterCode.Clear();
                            FillGrid();
                            cmbPageSize.Text = Convert.ToString("10");
                            this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                            lblPageDesc.Visible = false;
                            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                            TxtPageNo.Text = "1";
                            FillGrid1();
                            CustFill1();
                        }
                        else
                        {
                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                        }
                    }
                    flxGrdServicesDealer.Col = 1;
                }
            }
            }
        }

        private void cmbPageSize_Enter(object sender, EventArgs e)
        {
            groupBox3.Visible = true;
        }

        private void LblMand_Click(object sender, EventArgs e)
        {

        }

        private void GrdChainStore_Click(object sender, EventArgs e)
        {

        }

        private void TxtStoreName_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtStoreName, 3, 75, "Chain Store Name");

            if (!SW.ChkRepeatData("ChainStoreHd", "ChainStoreName", TxtStoreName.Text) == true)
            {
                TxtStoreName.Clear();
                TxtStoreName.Focus();

            }
        }

        private void TxtStoreName_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtStoreName, e);
        }

        private bool ChkInnerQtyLinqStock()
        {
            bool ChkQty = true;
            DataTable DTMain = new DataTable();

            try
            {

                DTMain = BL.SelectChainStore("", "", "CheckData", "", "", "", "", "");

                if (DTMain.Rows.Count > 0)
                {
                    for (int i = 1; i < GrdChainStore.Rows.Count; i++)
                    {
                        if (DTMain.Rows[i - 1]["CustomerCode"].ToString() != "")
                        {
                            var Results = from row in DTMain.AsEnumerable()
                                          where ((row.Field<string>("CustomerCode") == Convert.ToString(GrdChainStore[i, 1])))
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }

                            if (Found.Rows.Count > 0)
                            {
                                int k = i;
                                MessageBox.Show("This Dealer Code " + Convert.ToString(GrdChainStore[i, 1]) + " is already exists ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                ChkQty = false;
                                return false;
                            }
                            else
                            {
                                ChkQty = true;
                                return true;
                            }



                        }
                    }
                }

                DTMain.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Please Contact Administrator!!!");
                return false;
            }
            return ChkQty;
        }

        private bool ChkLinqUpdate()
        {


            bool ChkQty = true;
            DataTable DTMain = new DataTable();
            DataTable DBData = new DataTable();
            DataTable DBData1 = new DataTable();
            DataRow DRow1;
            DataRow DRow;
            DBData1.Columns.Add(new DataColumn("StructureNo", typeof(string)));
           
            DRow = DBData1.NewRow();
            DRow["StructureNo"] = TxtChainStoreNo.Text;
          
            DBData1.Rows.Add(DRow);
            DTMain.Columns.Add(new DataColumn("ChainStoreNo", typeof(string)));

            DBData = BL.SelectChainStore(TxtChainStoreNo.Text, "", "CheckChainNo","","","","","");
            if (DBData.Rows.Count > 0)
            {
                DRow1 = DTMain.NewRow();
                DRow1["ChainStoreNo"] = DBData.Rows[0]["ChainStoreNo"].ToString();
               
                DTMain.Rows.Add(DRow1);
                DBData.Rows.Clear();
            }
            if (DTMain.Rows.Count > 0)
            {
                ChkQty = true;
                return true;
            }
        
            else
            {
                MessageBox.Show("This Chain Store no is Mismatched  " + ",Please Refresh The Process", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                cancel();
                ChkQty = false;
                return false;
            }

        }


        private void cancel()
        {            
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                GrdChainStore.Rows.Count = 1;
                GrdChainStore.Rows.Count = 2;
                ////flxGrdServicesDealer.Rows.Count = 1;
                CustFill();
                TxtChainStoreNo.BackColor = Color.LightGray;
                TxtChainStoreNo.Enabled = false;
                TxtStoreName.Focus();        

        }

        private void txtHeadOffice_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("HeadOffice");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ChainStore");
            FrmV.ShowDialog(this);
        }

        private void txtHeadOffice_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("HeadOffice");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ChainStore");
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

        private void txtHeadOffice_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("HeadOffice");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ChainStore");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtHeadOffice_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void txtHeadOffice_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            CustFill();
        }










    }
}
