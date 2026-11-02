using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;

namespace SWOT_MFG
{
    public partial class FrmDashBoard : Form
    {

        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        DataTable Dt = new DataTable();

        int TimeSheetApprovalCount = 0, 
            StatusCount = 0, SalaryProcessApprovalCount = 0,
            PurchaseOrderApprvalCount = 0, ProjectIntiApprvalCount = 0;

        DataTable dtField = new DataTable();
        DataTable dtBDayList = new DataTable();
        int i = 0;


        public FrmDashBoard()
        {
            InitializeComponent();
        }

        string optionsDirection = "down";
        string toastDirection = "down";
        string rightDirection = "right";

        //For animated panels timeout
        int optionsTimeOut = 0;
        int toastTimeOut = 0;
        int RightTimeOut = 0;

        //For animated panels position
        int optionsX;
        int optionsY;
        int rightX;
        int rightY;

        //method to set fullscreen
        private void setFullScreen()
        {
            int x = Screen.PrimaryScreen.Bounds.Width;
            int y = Screen.PrimaryScreen.Bounds.Height;
            Location = new Point(0, 0);
            Size = new Size(x, y);
        }

        
        private void setMainPanelPosition()
        {
            int mX = (Width - pnlMain.Width) / 2;
            int mY = (Height - pnlMain.Height) / 2;
            pnlMain.Location = new Point(mX, mY);
        }

        
        private void setOptionsPanelPosition()
        {
            int x = Width;
            optionsX = 0;
            optionsY = Height + pnlOptions.Height;
            pnlOptions.Size = new Size(x, pnlOptions.Height);
            pnlOptions.Location = new Point(optionsX, optionsY);
            pbHide.Location = new Point(Width - 41, pbHide.Location.Y);
            int mX = (pnlOptions.Width - pnlOptionsMain.Width) / 2;
            int mY = pnlOptionsMain.Location.Y;
            pnlOptionsMain.Location = new Point(mX, mY);

        }

        private void setRightOptionsPanelPosition()
        {
            int y = Height;
            rightY = 0;
            rightX = Width + pnlRightOptions.Width;
            pnlRightOptions.Size = new Size(pnlRightOptions.Width, y);
            pnlRightOptions.Location = new Point(rightX, rightY);
            int rX = pnlRightMain.Location.X;
            int rY = (pnlRightOptions.Height - pnlRightMain.Height) / 2;
            pnlRightMain.Location = new Point(rX, rY);
        }

        

        private void frmMain_Load(object sender, EventArgs e)
        {            
            
            setFullScreen();
            setOptionsPanelPosition();
            setRightOptionsPanelPosition();              
            setMainPanelPosition();

            //*** Birthday List

       //     dtBDayList = BL.SelectBirthDayList("BW");


            //pbBirthDayWish.Visible = false;
            //lblBDayName.Visible = false;
            //lblBDayDept.Visible = false;

            if (dtBDayList.Rows.Count > 0)
            {
                pnlLogo.BackColor = Color.White;
                pbAnnounce.Visible = false;
                lblAnnounce.Visible = false;
                lblBDayName.ForeColor = Color.Red; 
                lblBDayName.Text = dtBDayList.Rows[0]["EmployeeName"].ToString();
                lblBDayDept.Text = dtBDayList.Rows[0]["DepartmentName"].ToString();

                if (dtBDayList.Rows.Count > 0)
                {
                    tmrBdayWish.Enabled = true;
                    tmrChangeTxtColor.Enabled = true; 
                }
                else
                {

                    tmrBdayWish.Enabled = false;
                    tmrChangeTxtColor.Enabled = false; 

                }

                if (dtBDayList.Rows.Count > 1)
                {
                    i = 1;
                }

            }
            else
            {
                pnlLogo.BackColor = Color.Red;
                pbBirthDayWish.Visible = false;
                lblBDayName.Visible = false;
                lblBDayDept.Visible = false;
            }
            

            //*** End Birthday List


            //*** Option Panels Hided to be used in future
            pnlOptions.Visible = false;
            pnlOptionsMain.Visible = false;
            pnlRightOptions.Visible = false;
            pnlRightMain.Visible = false;
            //*** End


            
            Options.Start();
            RightOptions.Start();
            FirstColumn.Start();
            LblUser.Text = (MdlAuto.StrLoginEmployeeName + " - " + MdlAuto.StrLoginEmployeeCode);
           // lblMainTitle.Text = "ISMART : " + MdlAuto.StrAccYear;
            string aPath = null;
            string aName = null;

            aName = System.Reflection.Assembly.GetExecutingAssembly().GetModules()[0].FullyQualifiedName;

            aPath = System.IO.Path.GetDirectoryName(aName);
            aName = aPath.Replace("\\bin\\Debug", "\\Resources\\");
            Cursor = Cursors.No;
            aPath = aName;
            if (MdlAuto.StrUserName.ToUpper() != "SWOT")
            {
                VisibleTrue();
            }
            else
            {
                LblUserRights.Visible = false;
            }

            //string Status = SW.SWGet_NameTwo("Status", "Tbl_MisUserDetails", "ModuleName", "Sales", "Username", MdlAuto.StrUserName);
            //if (Status == "YES")
            //{

            //    pnlStores.Visible = true;
            //    pnlPurchase.Visible = true;
            //    pnlService.Visible = true;
            //    pnlStores.Enabled = true;
            //    pnlPurchase.Enabled = true;
            //    pnlService.Enabled = true;
            //    pnlQuality.Enabled = true;
            //    pnlQuality.Visible = true;
            //    pnlSales.Enabled = true;
            //    pnlSales.Visible = true;

           /* pnlStoresNew.Visible = true;
            pnlPurchaseNew.Visible = true;
            pnlServiceNew.Visible = true;
            pnlSalesNew.Visible = true;
            pnlQualityNew.Visible = true;
            panel2.Visible = true;*/
            //}
        }

        private void VisibleTrue()
        {
            pnlPurchaseNew.Enabled = false;
            pnlStoresNew.Enabled = false;
            pnlAccounts.Enabled = false;
            pnlExcise.Enabled = false;
            pnlRandD.Enabled = false;
            pnlSalesNew.Enabled = false;
            pnlQualityNew.Enabled = false;
            pnlServiceNew.Enabled = false;
            pnlProduction.Enabled = false;
            pnlAdmin.Enabled = false;
            pnlHR.Enabled = false;
            pnlBudget.Enabled = false;
            pnlUserProfile.Enabled = false;
            PnlCosting.Enabled = false;
            LblUserRights.Visible = false;

            pnlPurchaseNew.Visible = false;
            pnlStoresNew.Visible = false;
            pnlAccounts.Visible = false;
            pnlExcise.Visible = false;
            pnlRandD.Visible = false;
            pnlSalesNew.Visible = false;
            pnlQualityNew.Visible = false;
            pnlServiceNew.Visible = false;
            pnlProduction.Visible = false;
            pnlAdmin.Visible = false;
            pnlHR.Visible = false;
            pnlBudget.Visible = false;
            pnlUserProfile.Visible = false;
            PnlCosting.Visible = false;
            LblUserRights.Visible = false;
            PanelQuality.Visible = false;
            panel2.Visible = false;

            pnlStoresNew.Enabled = true;
            pnlPurchaseNew.Enabled = true;
            pnlServiceNew.Enabled = true;
            pnlSalesNew.Enabled = true;
            pnlQualityNew.Enabled = true;
            panel2.Enabled = true;

            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "DashBoard", "");
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    switch (Dt.Rows[i]["ScreenName"].ToString())
                    {
                        case "Enquiry Dashboard":
                            pnlStoresNew.Visible = true;
                            pnlStoresNew.Enabled = true;
                            break;
                        case "Sales Dashboard New":
                            pnlPurchaseNew.Visible = true;
                            pnlPurchaseNew.Enabled = true;
                            break;
                        case "Purchase Pending Dashboard":
                            pnlServiceNew.Visible = true;
                            pnlServiceNew.Enabled = true;
                            break;
                        case "Stores Pending Dashboard":
                            pnlSalesNew.Visible = true;
                            pnlSalesNew.Enabled = true;
                            break;
                        case "Production Dashboard New":
                            pnlQualityNew.Visible = true;
                            pnlQualityNew.Enabled = true;
                            break;
                        case "Job Priority Dashboard":
                            panel2.Visible = true;
                            panel2.Enabled = true;
                            break;
                        case "Quality Dashboard":
                            PanelQuality.Visible = true;
                            PanelQuality.Enabled = true;
                            break;
                        //case "Marketing":
                        //    pnlSales.Visible = true;
                        //    pnlSales.Enabled = true;
                        //    break;
                        //case "Maintenance":
                        //    pnlService.Visible = true;
                        //    pnlService.Enabled = true;
                        //    break;
                        //case "Production":
                        //    pnlProduction.Visible = true;
                        //    pnlProduction.Enabled = true;
                        //    break;
                        //case "HR":
                        //    pnlHR.Visible = true;
                        //    pnlHR.Enabled = true;
                        //    break;
                        //case "Admin":
                        //    pnlAdmin.Visible = true;
                        //    pnlAdmin.Enabled = true;
                        //    break;
                        //case "Budget":
                        //    pnlBudget.Visible = true;
                        //    pnlBudget.Enabled = true;
                        //    break;
                        //case "User Profile":
                        //    pnlUserProfile.Visible = true;
                        //    pnlUserProfile.Enabled = true;
                        //    break;

                        //case "Costing":
                        //    PnlCosting.Visible = true;
                        //    PnlCosting.Enabled = true;
                        //    break;
                    }
                }
            }
            else
            {
                LblUserRights.Visible = true;
            }
            //Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenRights", "", "", "MIS Sales", "");
            //if (Dt.Rows.Count > 0)
            //{
            //    for (int i = 0; i < Dt.Rows.Count; i++)
            //    {
            //        switch (Dt.Rows[i]["ScreenName"].ToString())
            //        {
            //            //case "PPM Upload":
            //            //    pnlSales.Visible = true;
            //            //    pnlSales.Enabled = true;
            //            //    break;
            //            //case "PPM Chart":
            //            //    pnlPurchase.Visible = true;
            //            //    pnlPurchase.Enabled = true;
            //            //    break;
            //            case "Sales Details":
            //                pnlStores.Visible = true;
            //                pnlStores.Enabled = true;
            //                break;
            //            case "Work Order Details":
            //                pnlPurchase.Visible = true;
            //                pnlPurchase.Enabled = true;
            //                break;                  
            //            case "Plan Vs Invoice":
            //                pnlService.Visible = true;
            //                pnlService.Enabled = true;
            //                break;
            //            case "Moth Wise Sales":
            //                pnlSales.Visible = true;
            //                pnlSales.Enabled = true;
            //                break;
            //            case "Model Wise Plan Vs Actual":
            //                pnlQuality.Visible = true;
            //                pnlQuality.Enabled = true;
            //                break;
            //        }
            //    }
            //}
            //else
            //{
            //    LblUserRights.Visible = true;
            //}

        }

        private void frmMain_MouseMove(object sender, MouseEventArgs e)
        {
            if (e.Y >= Height - 15 && e.X < (Width - pnlRightOptions.Width))
            {
                optionsDirection = "up";
                rightDirection = "right";
                optionsTimeOut = 0;
            }
            if (e.X >= Width - 15)
            {
                rightDirection = "left";
                RightTimeOut = 0;
                optionsDirection = "down";
            }
            if (e.X < (Width - pnlRightOptions.Width))
            {
                rightDirection = "Left";
            }
        }

        private void Options_Tick(object sender, EventArgs e)
        {
            if (optionsTimeOut < 1000)
            {
                optionsTimeOut++;
            }
            if (optionsTimeOut == 1000)
            {
                if (optionsDirection == "up")
                {
                    optionsDirection = "down";
                }
            }
            if (optionsDirection == "up")
            {
                if (optionsY > Height - pnlOptions.Height + 3)
                {
                    optionsY -= 3;
                    pnlOptions.Location = new Point(optionsX, optionsY);
                }
            }
            else
            {
                if (optionsY < Height)
                {
                    optionsY += 3;
                }
                pnlOptions.Location = new Point(optionsX, optionsY);
            }
        }

        private void RightOptions_Tick(object sender, EventArgs e)
        {
            if (RightTimeOut < 1000)
            {
                RightTimeOut++;
            }
            if (RightTimeOut == 1000)
            {
                if (rightDirection == "left")
                {
                    rightDirection = "right";
                }
            }
            if (rightDirection == "left")
            {
                if (rightX > Width - pnlRightOptions.Width)
                {
                    rightX -= 2;
                    pnlRightOptions.Location = new Point(rightX, rightY);
                }
            }
            else
            {
                if (rightX < Width)
                {
                    rightX += 2;
                }
                pnlRightOptions.Location = new Point(rightX, rightY);
            }
        }

        private void pbHide_Click(object sender, EventArgs e)
        {
            optionsDirection = "down";
        }

        private void pbExit_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }

        private void pbHome_Click(object sender, EventArgs e)
        {
            rightDirection = "right";
        }

        private void FirstColumn_Tick(object sender, EventArgs e)
        {
            if (pnlPurchaseNew.BackColor == Color.Crimson)
            {
                pnlPurchaseNew.BackColor = Color.Blue;
                pnlStoresNew.BackColor = Color.Crimson;
                pnlProduction.BackColor = Color.Red;
                pnlRandD.BackColor = Color.DarkOrange;
                pnlQualityNew.BackColor = Color.Indigo;
                PnlCosting.BackColor = Color.ForestGreen;
            }
            else if (pnlPurchaseNew.BackColor == Color.Red)
            {
                pnlPurchaseNew.BackColor = Color.Indigo;
                pnlStoresNew.BackColor = Color.Blue;
                pnlProduction.BackColor = Color.ForestGreen;
                pnlRandD.BackColor = Color.Red;
                pnlQualityNew.BackColor = Color.DarkOrange;
                PnlCosting.BackColor = Color.Crimson;
            }
            else if (pnlPurchaseNew.BackColor == Color.Blue)
            {
                pnlPurchaseNew.BackColor = Color.DarkOrange;
                pnlStoresNew.BackColor = Color.Indigo;
                pnlProduction.BackColor = Color.Blue;
                pnlRandD.BackColor = Color.Crimson;
                pnlQualityNew.BackColor = Color.ForestGreen;
                PnlCosting.BackColor = Color.Red;
            }
            else if (pnlPurchaseNew.BackColor == Color.DarkOrange)
            {
                pnlPurchaseNew.BackColor = Color.Red;
                pnlStoresNew.BackColor = Color.DarkOrange;
                pnlProduction.BackColor = Color.Indigo;
                pnlRandD.BackColor = Color.ForestGreen;
                pnlQualityNew.BackColor = Color.Crimson;
                PnlCosting.BackColor = Color.Blue;
            }
            else
            {
                pnlPurchaseNew.BackColor = Color.Crimson;
                pnlStoresNew.BackColor = Color.Red;
                pnlProduction.BackColor = Color.DarkOrange;
                pnlRandD.BackColor = Color.ForestGreen;
                pnlQualityNew.BackColor = Color.Blue;
                PnlCosting.BackColor = Color.Indigo;
            }



            if (pnlAccounts.BackColor == Color.DarkMagenta)
            {
                pnlAccounts.BackColor = Color.Crimson;
                pnlSalesNew.BackColor = Color.DeepPink;
                pnlServiceNew.BackColor = Color.RoyalBlue;
                pnlHR.BackColor = Color.SteelBlue;
                pnlExcise.BackColor = Color.DeepPink;
                pnlUserProfile.BackColor = Color.OrangeRed;
                pnlBudget.BackColor = Color.Green;
                pnlAdmin.BackColor = Color.DarkMagenta;
            }
            else if (pnlAccounts.BackColor == Color.Crimson)
            {
                pnlAccounts.BackColor = Color.RoyalBlue;
                pnlSalesNew.BackColor = Color.Crimson;
                pnlServiceNew.BackColor = Color.DeepPink;
                pnlHR.BackColor = Color.RoyalBlue;
                pnlExcise.BackColor = Color.SteelBlue;
                pnlUserProfile.BackColor = Color.DeepPink;
                pnlBudget.BackColor = Color.OrangeRed;
                pnlAdmin.BackColor = Color.Green;
            }
            else if (pnlAccounts.BackColor == Color.RoyalBlue)
            {
                pnlAccounts.BackColor = Color.Green;
                pnlSalesNew.BackColor = Color.RoyalBlue;
                pnlServiceNew.BackColor = Color.Crimson;
                pnlHR.BackColor = Color.DeepPink;
                pnlExcise.BackColor = Color.RoyalBlue;
                pnlUserProfile.BackColor = Color.SteelBlue;
                pnlBudget.BackColor = Color.DeepPink;
                pnlAdmin.BackColor = Color.OrangeRed;
            }
            else if (pnlAccounts.BackColor == Color.Green)
            {
                pnlAccounts.BackColor = Color.OrangeRed;
                pnlSalesNew.BackColor = Color.Green;
                pnlServiceNew.BackColor = Color.RoyalBlue;
                pnlHR.BackColor = Color.Crimson;
                pnlExcise.BackColor = Color.DeepPink;
                pnlUserProfile.BackColor = Color.RoyalBlue;
                pnlBudget.BackColor = Color.SteelBlue;
                pnlAdmin.BackColor = Color.DeepPink;
            }
            else if (pnlAccounts.BackColor == Color.OrangeRed)
            {
                pnlAccounts.BackColor = Color.DeepPink;
                pnlSalesNew.BackColor = Color.OrangeRed;
                pnlServiceNew.BackColor = Color.Green;
                pnlHR.BackColor = Color.RoyalBlue;
                pnlExcise.BackColor = Color.Crimson;
                pnlUserProfile.BackColor = Color.DeepPink;
                pnlBudget.BackColor = Color.RoyalBlue;
                pnlAdmin.BackColor = Color.SteelBlue;
            }
            else if (pnlAccounts.BackColor == Color.DeepPink)
            {
                pnlAccounts.BackColor = Color.SteelBlue;
                pnlSalesNew.BackColor = Color.DeepPink;
                pnlServiceNew.BackColor = Color.OrangeRed;
                pnlHR.BackColor = Color.Green;
                pnlExcise.BackColor = Color.RoyalBlue;
                pnlUserProfile.BackColor = Color.Crimson;
                pnlBudget.BackColor = Color.DeepPink;
                pnlAdmin.BackColor = Color.RoyalBlue;
            }
            else
            {
                pnlAccounts.BackColor = Color.DarkMagenta;
                pnlSalesNew.BackColor = Color.SteelBlue;
                pnlServiceNew.BackColor = Color.DeepPink;
                pnlHR.BackColor = Color.OrangeRed;
                pnlExcise.BackColor = Color.Green;
                pnlUserProfile.BackColor = Color.RoyalBlue;
                pnlBudget.BackColor = Color.Crimson;
                pnlAdmin.BackColor = Color.DeepPink;
            }

        }

        private void pbLogout_Click(object sender, EventArgs e)
        {
            //if (MessageBox.Show("Would you like to Exit?", "", MessageBoxButtons.YesNo  , MessageBoxIcon.Question) == System.Windows.Forms.DialogResult.Yes)
            //{
                this.Close(); 
            //}
        }

        private void pbMinimise_Click(object sender, EventArgs e)
        {
            setFullScreen();
            setOptionsPanelPosition();
            setRightOptionsPanelPosition();
            setMainPanelPosition();
            this.WindowState = FormWindowState.Minimized;  
        }

        private bool _altF4Pressed = false;

        private void frmMain_KeyDown(object sender, KeyEventArgs e)
        {
            _altF4Pressed = false;
            if (e.Alt && e.KeyCode == Keys.F4)
                _altF4Pressed = true;
        }

        private void frmMain_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (_altF4Pressed)
                {
                    if (e.CloseReason == CloseReason.UserClosing)
                        e.Cancel = true;
                    _altF4Pressed = false;
                }
                else
                {
                    ////con = SW.SwotConnection();
                    ////con.Open();
                    ////cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    ////TheReader = cmd.ExecuteReader();
                    ////TheReader.Close();
                    ////con.Close();
                    //// timer1.Stop();
                    //Environment.Exit(0);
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

        private void ShowPurchase()
        {
            try
            {
                FrmStorageLocationRpt InvoiceItemGraph = new FrmStorageLocationRpt();
                InvoiceItemGraph.WindowState = FormWindowState.Maximized;
                InvoiceItemGraph.Show();
                InvoiceItemGraph.BringToFront();
                
              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void pnlPurchase_Click(object sender, EventArgs e)
        {
            ShowPurchase();
        }

        private void pbPurchase_Click(object sender, EventArgs e)
        {
            ShowPurchase();
        }

        private void ShowStores()
        {
            try
            {
                FrmEnquiryDashboard InvoiceItemGraph = new FrmEnquiryDashboard();
                InvoiceItemGraph.WindowState = FormWindowState.Maximized;
                InvoiceItemGraph.Show();
                InvoiceItemGraph.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void ShowEnquiry()
        {
            try
            {
                FrmEnquiryDashboard InvoiceItemGraph = new FrmEnquiryDashboard();
                InvoiceItemGraph.WindowState = FormWindowState.Maximized;
                InvoiceItemGraph.Show();
                InvoiceItemGraph.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void pnlStores_Click(object sender, EventArgs e)
        {
            ShowStores();
        }


        private void pbStores_Click(object sender, EventArgs e)
        {
            ShowStores();
        }

        private void ShowProduction()
        {
            try
            {

                FrmProdSummaryItemWise ProductionItem = new FrmProdSummaryItemWise();
                ProductionItem.WindowState = FormWindowState.Maximized;
                ProductionItem.Show();
                ProductionItem.BringToFront();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void pnlProduction_Click(object sender, EventArgs e)
        {
            ShowProduction();
        }

        private void pbProduction_Click(object sender, EventArgs e)
        {
            ShowProduction();
        }

        private void ShowRandD()
        {
            try
            {
               // FrmRandMDInew RandD = new FrmRandMDInew();
                //RandD.WindowState = FormWindowState.Maximized;
                //RandD.Show();
                //RandD.BringToFront();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            //MessageBox.Show("Currently not available", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);       
        }

        private void pnlRandD_Click(object sender, EventArgs e)
        {
            ShowRandD();
        }

        private void pbRandD_Click(object sender, EventArgs e)
        {
            ShowRandD();
        }

        private void ShowQuality()
        {
            try
            {
                FrmProductionDashboard DailywiseRejection = new FrmProductionDashboard();
                DailywiseRejection.WindowState = FormWindowState.Maximized;
                DailywiseRejection.Show();
                DailywiseRejection.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void pnlQuality_Click(object sender, EventArgs e)
        {
            //ShowQuality();
        }

        private void pbQuality_Click(object sender, EventArgs e)
        {
            ShowQuality();
          
        
           
        }

        private void ShowSales()
        {
            try
            {
                FrmStorePending MonSales = new FrmStorePending();
                MonSales.WindowState = FormWindowState.Maximized;
                MonSales.Show();
                MonSales.BringToFront();
             
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void pnlSales_Click(object sender, EventArgs e)
        {
            ShowSales();
        }

        private void pbSales_Click(object sender, EventArgs e)
        {
            ShowSales();
        }

        private void ShowService()
        {
             
            try
            {

                FrmPurchasePending PlanVsInvoice = new FrmPurchasePending();
                PlanVsInvoice.WindowState = FormWindowState.Maximized;
                PlanVsInvoice.Show();
                PlanVsInvoice.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void pnlService_Click(object sender, EventArgs e)
        {
            ShowService();
        }

        private void pbService_Click(object sender, EventArgs e)
        {
            ShowService();
        }

        private void ShowAccounts()
        {
            try
            {
                //FrmAccountsMDInew Accounts = new FrmAccountsMDInew();
                //Accounts.WindowState = FormWindowState.Maximized;
                //Accounts.Show();
                //Accounts.BringToFront();
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void pnlAccounts_Click(object sender, EventArgs e)
        {
            ShowAccounts();
        }

        private void pbAccounts_Click(object sender, EventArgs e)
        {
            ShowAccounts();
        }

        private void ShowHR()
        {
            try
            {

                

                FrmQualityDashboard Accounts = new FrmQualityDashboard();
                Accounts.WindowState = FormWindowState.Maximized;
                Accounts.Show();
                Accounts.BringToFront();
                //FrmMachineWiseProductionEnt Shift = new FrmMachineWiseProductionEnt();
                ////splitContainer1.Panel2.Controls.Clear();
                //Shift.TopLevel = false;
                ////Shift.Parent = this.splitContainer1.Panel2;
                //Shift.Dock = DockStyle.None;
                ////splitContainer1.Panel2.Controls.Add(Shift);
                ////Shift.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Shift.Width)) / 2), 0);
                //Shift.WindowState = FormWindowState.Normal;
                //Shift.StartPosition = FormStartPosition.CenterParent;
                //Shift.Show();
                //Shift.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void ShowJobPriorty()
        {
            try
            {
                FrmJobPrioritySetting Accounts = new FrmJobPrioritySetting();
                Accounts.WindowState = FormWindowState.Maximized;
                Accounts.Show();
                Accounts.BringToFront();
               // FrmJobPrioritySetting Shift = new FrmJobPrioritySetting();
               // //splitContainer1.Panel2.Controls.Clear();
               // Shift.TopLevel = false;
               //// Shift.Parent = this.splitContainer1.Panel2;
               // Shift.Dock = DockStyle.None;
               //// splitContainer1.Panel2.Controls.Add(Shift);
               //// Shift.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Shift.Width)) / 2), 0);
               // Shift.WindowState = FormWindowState.Normal;
               // Shift.StartPosition = FormStartPosition.CenterParent;
               // Shift.Show();
               // Shift.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void pnlHR_Click(object sender, EventArgs e)
        {
          

            ShowHR();
        }

        private void pbHR_Click(object sender, EventArgs e)
        {

            //String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "PayRoll", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            //if (Temp == "")
            //{
            //    MdlAuto.StrUpate = "0";
            //}
            //else
            //{
            //    MdlAuto.StrUpate = "1";
            //}
            //if (MdlAuto.StrUpate == "0")
            //{

            //    MessageBox.Show("User Rights Not Allowed", SW.strCompanyName);
            //    return;
            //}
                    
            
            ShowHR();
        }

        private void ShowUser()
        {
            try
            {

                //FrmPersonalMDIParent Personal = new FrmPersonalMDIParent();
                //Personal.WindowState = FormWindowState.Maximized;
                //Personal.Show();
                //Personal.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void ShowExcise()
        {
            try
            {
                FrmCreditNote Excise = new FrmCreditNote();
                Excise.WindowState = FormWindowState.Maximized;
                Excise.Show();
                Excise.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void ShowBudget()
        {
            try
            {
              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void ShowAdmin()
        {
            try
            {
                //FrmAdminMDInew Admin = new FrmAdminMDInew();
                //Admin.WindowState = FormWindowState.Maximized;
                //Admin.Show();
                //Admin.BringToFront();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ShowCosting()
        {
            try
            {
                //FrmCostingMDInew Admin = new FrmCostingMDInew();
                //Admin.WindowState = FormWindowState.Maximized;
                //Admin.Show();
                //Admin.BringToFront();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void pnlUserProfile_Click(object sender, EventArgs e)
        {
            ShowUser();
        }

        private void pbUserProfile_Click(object sender, EventArgs e)
        {
            ShowUser();
        }

        private void frmMain_FormClosed(object sender, FormClosedEventArgs e)
        {
            try
            {
                //con = SW.SwotConnection();
                //con.Open();
                //cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                //TheReader = cmd.ExecuteReader();
                //TheReader.Close();
                //con.Close();
                //Environment.Exit(0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void pnlPurchase_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pnlPurchase_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No; 
        }

        private void pbPurchase_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pbPurchase_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pnlStores_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pnlStores_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No; 
        }

        private void pbStores_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pbStores_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pnlProduction_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }
        private void pnlProduction_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No; 
        }

        private void pbProduction_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbProduction_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pnlRandD_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pnlRandD_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No; 
        }

        private void pbRandD_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbRandD_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pnlQuality_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pnlQuality_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No; 
        }

        private void pbQuality_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbQuality_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pnlSales_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pnlSales_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No; 
        }

        private void pbSales_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbSales_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pnlService_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pnlService_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No; 
        }

        private void pbService_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbService_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pnlAccounts_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pnlAccounts_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No; 
        }

        private void pbAccounts_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbAccounts_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pnlHR_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pnlHR_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No; 
        }

        private void pbHR_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbHR_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pnlUserProfile_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pnlUserProfile_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No; 
        }

        private void pbUserProfile_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbUserProfile_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pnlExcise_Click(object sender, EventArgs e)
        {
            ShowExcise();
        }

        private void pbExcise_Click(object sender, EventArgs e)
        {
            ShowExcise();
        }

        private void pnlExcise_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;  
        }

        private void pnlExcise_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No; 
        }

        private void pbExcise_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pbExcise_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbBudget_Click(object sender, EventArgs e)
        {
            ShowBudget();
        }

        private void pnlBudget_Click(object sender, EventArgs e)
        {
            ShowBudget();
        }

        private void pbBudget_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbBudget_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void tmrChangeTxtColor_Tick(object sender, EventArgs e)
        {
            //Random rnd = new Random();
      //      lblBDayName.ForeColor = Color.FromArgb((rnd.Next(0, 255)), (rnd.Next(0, 255)),
      //(rnd.Next(0, 255)));

            if (lblBDayName.ForeColor == Color.Red)
            {
                lblBDayName.ForeColor = Color.DarkBlue;
            }
            else if (lblBDayName.ForeColor == Color.DarkBlue)
            {
                lblBDayName.ForeColor = Color.DarkGreen;
            }
            else if (lblBDayName.ForeColor == Color.DarkGreen)
            {
                lblBDayName.ForeColor = Color.DarkMagenta;
            }
            else if (lblBDayName.ForeColor == Color.DarkMagenta)
            {
                lblBDayName.ForeColor = Color.Black;
            }
            else if (lblBDayName.ForeColor == Color.Black)
            {
                lblBDayName.ForeColor = Color.Red;
            }

        }

        private void tmrBdayWish_Tick(object sender, EventArgs e)
        {
           
            if (i == dtBDayList.Rows.Count)
            {
                i = 0;
            }

            lblBDayName.Text = dtBDayList.Rows[i]["EmployeeName"].ToString();
            lblBDayDept.Text = dtBDayList.Rows[i]["DepartmentName"].ToString();

            i = i + 1;

            //if (i == dtBDayList.Rows.Count - 1)
            //{
            //    i = 0;
            //}            
           
        }

        private void pbAdmin_Click(object sender, EventArgs e)
        {
            ShowAdmin();
        }

        private void pnlAdmin_Click(object sender, EventArgs e)
        {
            ShowAdmin();
        }

        private void label1_Click(object sender, EventArgs e)
        {
            ShowAdmin();
        }

        private void pbPurchase_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbStores_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbAccounts_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbExcise_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbRandD_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbQuality_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbBudget_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbSales_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbService_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbProduction_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbHR_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbUserProfile_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pnlAdmin_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pnlAdmin_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No;
        }

        private void pbAdmin_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbAdmin_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbAdmin_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbMinimise_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbLogout_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pbMinimise_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No;
        }

        private void pbLogout_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No;
        }

        private void lblPurchase_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void lblStores_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void lblAccounts_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void lblExcise_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void lblRandD_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void lblQuality_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void lblBudget_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void lblSales_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void lblService_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void lblProduction_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void lblHR_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void lblUserProfile_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void label1_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void pnlMain_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlQuality_Paint(object sender, PaintEventArgs e)
        {

        }

        private void PnlCosting_Click(object sender, EventArgs e)
        {
            ShowCosting();
        }

        private void PnlCosting_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void PnlCosting_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No;
        }

        private void PbCosting_Click(object sender, EventArgs e)
        {
            ShowCosting();
        }

        private void PbCosting_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void PbCosting_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void PbCosting_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No;
        }

        private void label2_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand; 
        }

        private void label2_Click(object sender, EventArgs e)
        {
            ShowCosting();
        }

        private void lblAccounts_Click(object sender, EventArgs e)
        {

        }

        private void lblStores_Click(object sender, EventArgs e)
        {

        }

        private void pnlPurchase_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlStores_Paint(object sender, PaintEventArgs e)
        {

        }

        private void lblStores_Click_1(object sender, EventArgs e)
        {
            ShowStores();
        }

        private void lblPurchase_Click(object sender, EventArgs e)
        {
            ShowPurchase();
        }

        private void lblService_Click(object sender, EventArgs e)
        {
            ShowService();
        }

        private void lblQuality_Click(object sender, EventArgs e)
        {
           ShowQuality();
        }

        private void lblQuality_Click_1(object sender, EventArgs e)
        {
           ShowQuality();
        }

        private void lblQuality_MouseEnter_1(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void lblQuality_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No;
        }

        private void lblSales_Click(object sender, EventArgs e)
        {
            ShowSales();
        }

        private void lblSales_Enter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void lblSales_Leave(object sender, EventArgs e)
        {
            Cursor = Cursors.No;
        }

        private void PnlEnquiry_Click(object sender, EventArgs e)
        {
            ShowEnquiry();
        
        }

        private void PCbMachine_Click(object sender, EventArgs e)
        {
            ShowHR();



        }

        private void label5_Click(object sender, EventArgs e)
        {
            ShowJobPriorty();
        }

        private void pictureBox2_Click(object sender, EventArgs e)
        {
            ShowJobPriorty();
        }

        private void panel2_Click(object sender, EventArgs e)
        {
            ShowJobPriorty();
        }

        private void label4_Click(object sender, EventArgs e)
        {
            ShowHR();
        }

        private void panel1_Click(object sender, EventArgs e)
        {
            ShowHR();
        }

        private void pnlService_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlPurchaseNew_Click(object sender, EventArgs e)
        {
            ShowPurchase();
        }

        private void pnlServiceNew_Click(object sender, EventArgs e)
        {
            ShowService();
        }

        private void pnlSalesNew_Click(object sender, EventArgs e)
        {
            ShowSales();
        }

        private void pnlQualityNew_Click(object sender, EventArgs e)
        {
            ShowQuality();
        }

        private void pnlStoresNew_Click(object sender, EventArgs e)
        {
            ShowStores();
        }

        private void pnlSalesNew_Paint(object sender, PaintEventArgs e)
        {

        }
    }
}
