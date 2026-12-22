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
    public partial class frmMain : Form
    {

        Blayer BL = new Blayer();
        SWOTCommon SW = new SWOTCommon();
        BusinessRule BR = new BusinessRule();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        DataTable Dt = new DataTable();
        DataSet DSPending = new DataSet();
        int TimeSheetApprovalCount = 0, 
            StatusCount = 0, SalaryProcessApprovalCount = 0,
            PurchaseOrderApprvalCount = 0, ProjectIntiApprvalCount = 0;
        string EmployeeCode = "";
        DataTable dtField = new DataTable();
        DataTable dtBDayList = new DataTable();
        int i = 0;
        private int xpos = 0, ypos=0;

        //FrmPayrollMDInew Payroll = new FrmPayrollMDInew();
        //FrmPurchaseMDInew Purchase = new FrmPurchaseMDInew();
        //FrmOrderProcessMDInew Sales = new FrmOrderProcessMDInew();
        //FrmExcise Excise = new FrmExcise();
        //FrmAccountsMDInew Accounts = new FrmAccountsMDInew();
        // FrmStoresMDInew Stores = new FrmStoresMDInew();
        // frmProductionMDInew Production = new frmProductionMDInew();
        //FrmQualityMDInew Quality = new FrmQualityMDInew();
        //FrmRandMDInew RandD = new FrmRandMDInew();
        //FrmPersonalMDIParent Personal = new FrmPersonalMDIParent();
        //FrmBudget Budget = new FrmBudget();
        //FrmAdminMDInew Admin = new FrmAdminMDInew();

        public frmMain()
        {
            InitializeComponent();
            // Build after Load has applied the existing module permissions.
            Shown += delegate
            {
                var workspace = new ModuleWorkspace(this, LblUser.Text,
                    delegate { pbLogout_Click(pbLogout, EventArgs.Empty); });
                workspace.Add(pnlPurchase, "Purchase", "Supply chain", pnlPurchase_Click);
                workspace.Add(pnlStores, "Stores", "Supply chain", pnlStores_Click);
                workspace.Add(pnlProduction, "Production", "Operations", pnlProduction_Click);
                workspace.Add(pnlQuality, "Quality", "Operations", pnlQuality_Click);
                workspace.Add(pnlService, "Maintenance", "Operations", pnlService_Click);
                workspace.Add(pnlSales, "Marketing", "Sales", pnlSales_Click);
                workspace.Add(pnlAccounts, "Accounts", "Finance", pnlAccounts_Click);
                workspace.Add(pnlExcise, "GST taxation", "Finance", pnlExcise_Click);
                workspace.Add(PnlCosting, "Costing", "Finance", PnlCosting_Click);
                workspace.Add(pnlBudget, "Budget", "Finance", pnlBudget_Click);
                workspace.Add(pnlHR, "Payroll", "People", pnlHR_Click);
                workspace.Add(pnlUserProfile, "User profile", "People", pnlUserProfile_Click);
                workspace.Add(pnlRandD, "R&D", "Engineering", pnlRandD_Click);
                workspace.Add(PanelNPD, "NPD", "Engineering", PanelNPD_Click);
                workspace.Add(pbTool, "Project", "Engineering", pbTool_Click);
                workspace.Add(panel1, "Task", "Planning", panel1_Click);
                workspace.Add(PanDash, "Dashboard", "Insights", PanDash_Click);
                workspace.Add(MISPanel, "MIS", "Insights", MISPanel_Click);
                workspace.Add(pnlAdmin, "Admin", "System", pnlAdmin_Click);
                workspace.AttachInbox(EmployeeCode, LinkWorkOrder, LinkNotification,
                    delegate { LinkWorkOrder_LinkClicked(LinkWorkOrder, new LinkLabelLinkClickedEventArgs(null)); },
                    delegate { LinkNotification_LinkClicked(LinkNotification, new LinkLabelLinkClickedEventArgs(null)); });
                workspace.ShowWorkspace();
            };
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

            con = SW.SwotConnection1();

            lblServerName2.Text = SW.ini_SERVERNAME + "  " + SW.ini_DATABASENAME;



            dtBDayList = BL.SelectBirthDayList("BW");
            if (MdlAuto.CompanyName == "Umaa Engineers" || MdlAuto.CompanyName == "SRI  ESWARI AUTO COMPONENTS (P) LTD")
            {
                String Username = MdlAuto.StrUserName;
                String Role = SW.SWGet_Name("Role", "tbl_logindetails", "UserName", MdlAuto.StrUserName);
                String Rights = SW.SWGet_Name("count", "viwrolemaster", "RoleCode", Role);

                if (Rights == "1")
                {
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectDOC(s);
                    int apprPendingCount = DS.Tables[0].Rows.Count;
                    LinkWorkOrder.Text = "Pending for Approval (" + apprPendingCount + ")";
                    EmployeeCode = s.ToString();

                    DataSet DS2 = new DataSet();
                    DS2 = BL.SelectNotific(EmployeeCode, "NotificCount", MdlAuto.StrAccYear);
                    int apprPendingCount1 = DS2.Tables[0].Rows.Count;
                    LinkNotification.Text = "Notification (" + apprPendingCount1 + ")";
                    //pbBirthDayWish.Visible = false;
                    //lblBDayName.Visible = false;
                    //lblBDayDept.Visible = false;
                    //string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                }
                else
                {
                    LinkNotification.Visible = false;
                    LinkWorkOrder.Visible = false;
                    pictureBox4.Visible = false;
                    PicRefresh.Visible = false;
                }
            }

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
            lblMainTitle.Text = "ISMART : " + MdlAuto.StrAccYear;
            string aPath = null;
            string aName = null;

            aName = System.Reflection.Assembly.GetExecutingAssembly().GetModules()[0].FullyQualifiedName;

            aPath = System.IO.Path.GetDirectoryName(aName);
            aName = aPath.Replace("\\bin\\Debug", "\\Resources\\");
            Cursor = Cursors.No;
            aPath = aName;
         if (MdlAuto.StrUserName == "SWOT")
            {
                LblUserRights.Visible = false;
                
            }
            else if (MdlAuto.StrUserName == "SUPPORT")
            {
                pnlPurchase.Enabled = false;
                pnlStores.Enabled = false;
                pnlAccounts.Enabled = false;
                pnlExcise.Enabled = false;
                pnlRandD.Enabled = false;
                pnlSales.Enabled = false;
                pnlQuality.Enabled = false;
                pnlService.Enabled = false;
                pnlProduction.Enabled = false;
                pnlAdmin.Enabled = false;
                pnlHR.Enabled = false;
                pnlBudget.Enabled = false;
                pnlUserProfile.Enabled = false;
                PnlCosting.Enabled = false;
                LblUserRights.Visible = false;
                pnlTool.Enabled = false;
                PanelNPD.Enabled = false;
                MISPanel.Enabled = false;


                MISPanel.Visible = false;
                pnlPurchase.Visible = false;
                pnlStores.Visible = false;
                pnlAccounts.Visible = false;
                pnlExcise.Visible = false;
                pnlRandD.Visible = false;
                pnlSales.Visible = false;
                pnlQuality.Visible = false;
                pnlService.Visible = false;
                pnlProduction.Visible = false;
                pnlAdmin.Visible = false;
                pnlHR.Visible = false;
                pnlBudget.Visible = false;
                pnlUserProfile.Visible = false;
                PnlCosting.Visible = false;
                LblUserRights.Visible = false;
                pnlTool.Visible = false;
                PanelNPD.Visible = false;
                PanDash.Visible = false;
                panel1.Visible = false;

                pnlAdmin.Visible = true;
                pnlAdmin.Enabled = true;
            }
            else
            {
                VisibleTrue();
            }
            //xpos = LblCompanyName.Location.X;
            //ypos = LblCompanyName.Location.Y;
            //ypos = 544;
            LblCompanyName.Text = MdlAuto.CompanyName;

           // LblRemainding.Text = "This Application will Expire on March 31 of " + MdlAuto.StrAccYear.Substring(5, 4);
            //if (MdlAuto.CompanyName == "Fabrimech engineers Pvt Ltd")
            //{
            //    PicFab.Visible = true;
            //}
            //else
            //{
            //    PicFab.Visible = false;
            //}
        }

        private void VisibleTrue()
        {
            pnlPurchase.Enabled = false;
            pnlStores.Enabled = false;
            pnlAccounts.Enabled = false;
            pnlExcise.Enabled = false;
            pnlRandD.Enabled = false;
            pnlSales.Enabled = false;
            pnlQuality.Enabled = false;
            pnlService.Enabled = false;
            pnlProduction.Enabled = false;
            pnlAdmin.Enabled = false;
            pnlHR.Enabled = false;
            pnlBudget.Enabled = false;
            pnlUserProfile.Enabled = false;
            PnlCosting.Enabled = false;
            LblUserRights.Visible = false;
            pnlTool.Enabled = false;
            PanelNPD.Enabled = false;
            MISPanel.Enabled = false;


            MISPanel.Visible = false;
            pnlPurchase.Visible = false;
            pnlStores.Visible = false;
            pnlAccounts.Visible = false;
            pnlExcise.Visible = false;
            pnlRandD.Visible = false;
            pnlSales.Visible = false;
            pnlQuality.Visible = false;
            pnlService.Visible = false;
            pnlProduction.Visible = false;
            pnlAdmin.Visible = false;
            pnlHR.Visible = false;
            pnlBudget.Visible = false;
            pnlUserProfile.Visible = false;
            PnlCosting.Visible = false;
            LblUserRights.Visible = false;
            pnlTool.Visible = false;
            PanelNPD.Visible = false;
            PanDash.Visible = false;
            panel1.Visible = false;
           // LinkNotification.Visible = false;

            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ModuleRights", "", "", "", DateTime.Now.ToString("dd/MM/yyyy"));
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    switch (Dt.Rows[i]["ModuleDescription"].ToString())
                    {
                        case "Purchase":
                            pnlPurchase.Visible = true;
                            break;
                        case "Stores":
                            pnlStores.Visible = true;
                            break;
                        case "Accounts":
                            pnlAccounts.Visible = true;
                            break;
                        case "Excise":
                            pnlExcise.Visible = true;
                            break;
                        case "R & D":
                            pnlRandD.Visible = true;
                            break;
                        case "Quality":
                            pnlQuality.Visible = true;
                            break;
                        case "Marketing":
                            pnlSales.Visible = true;
                            break;
                        case "Maintenance":
                            pnlService.Visible = true;
                            break;
                        case "Production":
                            pnlProduction.Visible = true;
                            break;
                        case "HR":
                            pnlHR.Visible = true;
                            break;
                        case "Admin":
                            pnlAdmin.Visible = true;
                            break;
                        case "Budget":
                            pnlBudget.Visible = true;
                            break;
                        case "User Profile":
                            pnlUserProfile.Visible = true;
                            break;
                        case "Costing":
                            PnlCosting.Visible = true;
                            break;
                        case "MIS":
                            MISPanel.Visible = true;
                            break;
                        case "Tool Maintenance":
                            pnlTool.Visible = true;
                            break;
                        case "NPD":
                            PanelNPD.Visible = true;
                            break;
                        case "Tool":
                            pnlTool.Visible = true;
                            break;
                        case "GST Taxation":
                            pnlExcise.Visible = true;
                            break;
                        case "DashBoard":
                            PanDash.Visible = true;
                            break;
                        case "Task":
                            panel1.Visible = true;
                            break;



                    }
                }
            }



            Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ModuleRights", "", "", "", DateTime.Now.ToString("dd/MM/yyyy"));
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    switch (Dt.Rows[i]["ModuleDescription"].ToString())
                    {
                        case "Purchase":
                            pnlPurchase.Visible = true;
                            pnlPurchase.Enabled = true;
                            break;
                        case "Stores":
                            pnlStores.Visible = true;
                            pnlStores.Enabled = true;
                            break;
                        case "Accounts":
                            pnlAccounts.Visible = true;
                            pnlAccounts.Enabled = true;
                            break;
                        case "Excise":
                            pnlExcise.Visible = true;
                            pnlExcise.Enabled = true;
                            break;
                        case "R & D":
                            pnlRandD.Visible = true;
                            pnlRandD.Enabled = true;
                            break;
                        case "Quality":
                            pnlQuality.Visible = true;
                            pnlQuality.Enabled = true;
                            break;
                        case "Marketing":
                            pnlSales.Visible = true;
                            pnlSales.Enabled = true;
                            break;
                        case "Maintenance":
                            pnlService.Visible = true;
                            pnlService.Enabled = true;
                            break;
                        case "Production":
                            pnlProduction.Visible = true;
                            pnlProduction.Enabled = true;
                            break;
                        case "HR":
                            pnlHR.Visible = true;
                            pnlHR.Enabled = true;
                            break;
                        case "Admin":
                            pnlAdmin.Visible = true;
                            pnlAdmin.Enabled = true;
                            break;
                        case "Budget":
                            pnlBudget.Visible = true;
                            pnlBudget.Enabled = true;
                            break;
                        case "User Profile":
                            pnlUserProfile.Visible = true;
                            pnlUserProfile.Enabled = true;
                            break;

                        case "Costing":
                            PnlCosting.Visible = true;
                            PnlCosting.Enabled = true;
                            break;
                        case "MIS":
                            MISPanel.Visible = true;
                            MISPanel.Enabled = true;
                            break;
                        case "Tool Maintenance":
                            pnlTool.Visible = true;
                            pnlTool.Enabled = true;
                            break;
                        case "NPD":
                            PanelNPD.Visible = true;
                            PanelNPD.Enabled = true;
                            break;
                        case "Tool":
                            pnlTool.Visible = true;
                            pnlTool.Enabled = true;
                            break;
                        case "GST Taxation":
                            pnlExcise.Visible = true;
                            pnlExcise.Enabled = true;
                            break;
                        case "DashBoard":
                            PanDash.Visible = true;
                            PanDash.Enabled = true;
                            break;
                        case "Task":
                               panel1.Visible = true;
                               panel1.Enabled = true;
                               break;

                    }
                }
            }

            //Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "NotificationRights", "", "", "", DateTime.Now.ToString("dd/MM/yyyy"));
            //if (Dt.Rows[0]["Role"].ToString() != "0")
            //{
            //    LinkNotification.Visible = true;
            //}

            else
            {
                LblUserRights.Visible = true;
            }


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
            if (pnlPurchase.BackColor == Color.Crimson)
            {
                pnlPurchase.BackColor = Color.Blue;
                pnlStores.BackColor = Color.Crimson;
                pnlProduction.BackColor = Color.Red;
                pnlRandD.BackColor = Color.DarkOrange;
                pnlQuality.BackColor = Color.Indigo;
                PnlCosting.BackColor = Color.ForestGreen;
                pnlTool.BackColor = Color.AntiqueWhite;
            }
            else if (pnlPurchase.BackColor == Color.Red)
            {
                pnlPurchase.BackColor = Color.Indigo;
                pnlStores.BackColor = Color.Blue;
                pnlProduction.BackColor = Color.ForestGreen;
                pnlRandD.BackColor = Color.Red;
                pnlQuality.BackColor = Color.DarkOrange;
                PnlCosting.BackColor = Color.Crimson;
                pnlTool.BackColor = Color.Brown;
            }
            else if (pnlPurchase.BackColor == Color.Blue)
            {
                pnlPurchase.BackColor = Color.DarkOrange;
                pnlStores.BackColor = Color.Indigo;
                pnlProduction.BackColor = Color.Blue;
                pnlRandD.BackColor = Color.Crimson;
                pnlQuality.BackColor = Color.ForestGreen;
                PnlCosting.BackColor = Color.Red;
                pnlTool.BackColor = Color.Chocolate;
            }
            else if (pnlPurchase.BackColor == Color.DarkOrange)
            {
                pnlPurchase.BackColor = Color.Red;
                pnlStores.BackColor = Color.DarkOrange;
                pnlProduction.BackColor = Color.Indigo;
                pnlRandD.BackColor = Color.ForestGreen;
                pnlQuality.BackColor = Color.Crimson;
                PnlCosting.BackColor = Color.Blue;
                pnlTool.BackColor = Color.DarkViolet;
            }
            else
            {
                pnlPurchase.BackColor = Color.Crimson;
                pnlStores.BackColor = Color.Red;
                pnlProduction.BackColor = Color.DarkOrange;
                pnlRandD.BackColor = Color.ForestGreen;
                pnlQuality.BackColor = Color.Blue;
                PnlCosting.BackColor = Color.Indigo;
                pnlTool.BackColor = Color.Goldenrod;
            }



            if (pnlAccounts.BackColor == Color.DarkMagenta)
            {
                pnlAccounts.BackColor = Color.Crimson;
                pnlSales.BackColor = Color.DeepPink;
                pnlService.BackColor = Color.RoyalBlue;
                pnlHR.BackColor = Color.SteelBlue;
                pnlExcise.BackColor = Color.DeepPink;
                pnlUserProfile.BackColor = Color.OrangeRed;
                pnlBudget.BackColor = Color.Green;
                pnlAdmin.BackColor = Color.DarkMagenta;
                pnlTool.BackColor = Color.Tomato;
            }
            else if (pnlAccounts.BackColor == Color.Crimson)
            {
                pnlAccounts.BackColor = Color.RoyalBlue;
                pnlSales.BackColor = Color.Crimson;
                pnlService.BackColor = Color.DeepPink;
                pnlHR.BackColor = Color.RoyalBlue;
                pnlExcise.BackColor = Color.SteelBlue;
                pnlUserProfile.BackColor = Color.DeepPink;
                pnlBudget.BackColor = Color.OrangeRed;
                pnlAdmin.BackColor = Color.Green;
                pnlTool.BackColor = Color.WhiteSmoke;

            }
            else if (pnlAccounts.BackColor == Color.RoyalBlue)
            {
                pnlAccounts.BackColor = Color.Green;
                pnlSales.BackColor = Color.RoyalBlue;
                pnlService.BackColor = Color.Crimson;
                pnlHR.BackColor = Color.DeepPink;
                pnlExcise.BackColor = Color.RoyalBlue;
                pnlUserProfile.BackColor = Color.SteelBlue;
                pnlBudget.BackColor = Color.DeepPink;
                pnlAdmin.BackColor = Color.OrangeRed;
            }
            else if (pnlAccounts.BackColor == Color.Green)
            {
                pnlAccounts.BackColor = Color.OrangeRed;
                pnlSales.BackColor = Color.Green;
                pnlService.BackColor = Color.RoyalBlue;
                pnlHR.BackColor = Color.Crimson;
                pnlExcise.BackColor = Color.DeepPink;
                pnlUserProfile.BackColor = Color.RoyalBlue;
                pnlBudget.BackColor = Color.SteelBlue;
                pnlAdmin.BackColor = Color.DeepPink;
            }
            else if (pnlAccounts.BackColor == Color.OrangeRed)
            {
                pnlAccounts.BackColor = Color.DeepPink;
                pnlSales.BackColor = Color.OrangeRed;
                pnlService.BackColor = Color.Green;
                pnlHR.BackColor = Color.RoyalBlue;
                pnlExcise.BackColor = Color.Crimson;
                pnlUserProfile.BackColor = Color.DeepPink;
                pnlBudget.BackColor = Color.RoyalBlue;
                pnlAdmin.BackColor = Color.SteelBlue;
            }
            else if (pnlAccounts.BackColor == Color.DeepPink)
            {
                pnlAccounts.BackColor = Color.SteelBlue;
                pnlSales.BackColor = Color.DeepPink;
                pnlService.BackColor = Color.OrangeRed;
                pnlHR.BackColor = Color.Green;
                pnlExcise.BackColor = Color.RoyalBlue;
                pnlUserProfile.BackColor = Color.Crimson;
                pnlBudget.BackColor = Color.DeepPink;
                pnlAdmin.BackColor = Color.RoyalBlue;
                pnlTool.BackColor = Color.Violet;
            }
            else
            {
                pnlAccounts.BackColor = Color.DarkMagenta;
                pnlSales.BackColor = Color.SteelBlue;
                pnlService.BackColor = Color.DeepPink;
                pnlHR.BackColor = Color.OrangeRed;
                pnlExcise.BackColor = Color.Green;
                pnlUserProfile.BackColor = Color.RoyalBlue;
                pnlBudget.BackColor = Color.Crimson;
                pnlAdmin.BackColor = Color.DeepPink;
                pnlTool.BackColor = Color.SlateGray;
            }

        }

        private void pbLogout_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Would you like to Exit?", "ISMART", MessageBoxButtons.YesNo  , MessageBoxIcon.Question) == System.Windows.Forms.DialogResult.Yes)
            {
                //con = SW.SwotConnection();
                //con.Open();
                //cmd = new SqlCommand("Update Tbl_LoginCheck Set LogOutTime=getdate(),SystemName='" + MdlAuto.StrComputerName + "' Where UserName='" + MdlAuto.StrUserName + "'", con);
                //TheReader = cmd.ExecuteReader();
                this.Close(); 
            }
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
                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    //con = SW.SwotConnection();
                    //con.Open();
                    //cmd = new SqlCommand("Update Tbl_LoginCheck Set LogOutTime=getdate(),LoginStatus=0,ActiveStatus='" + "InActive" + "',logoutsystemname='" + MdlAuto.StrComputerName + "' Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //TheReader = cmd.ExecuteReader();
                    //con.Close();
                    // timer1.Stop();
                    Environment.Exit(0);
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
                FrmPurchaseMDInew Purchase = new FrmPurchaseMDInew();
                Purchase.WindowState = FormWindowState.Maximized;
                Purchase.Show();
                Purchase.BringToFront();
                DataSet DS = new DataSet();
                DS = BL.SelectMinimumStkAlert("Fill", "", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    MinimumStockAlert MinStkAlert = new MinimumStockAlert();
                    MinStkAlert.Show();
                    MinStkAlert.BringToFront();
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

                FrmStoresMDInew Stores = new FrmStoresMDInew();
                Stores.WindowState = FormWindowState.Maximized;
                Stores.Show();
                Stores.BringToFront();
                DataSet DS = new DataSet();
                DS = BL.SelectInwardAlert("Fill", "", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    GateAlert CaliAlert = new GateAlert();
                    CaliAlert.Show();
                    CaliAlert.BringToFront();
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
                frmProductionMDInew Production = new frmProductionMDInew();
                Production.WindowState = FormWindowState.Maximized;
                Production.Show();
                Production.BringToFront();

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
                FrmRandMDInew RandD = new FrmRandMDInew();
                RandD.WindowState = FormWindowState.Maximized;
                RandD.Show();
                RandD.BringToFront();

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
                FrmQualityMDInew Quality = new FrmQualityMDInew();
                Quality.WindowState = FormWindowState.Maximized;
                Quality.Show();
                Quality.BringToFront();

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
            ShowQuality();
        }

        private void pbQuality_Click(object sender, EventArgs e)
        {
            ShowQuality();
            DataSet DS = new DataSet();
            DS = BL.SelectCaliEntryAlert("Fill", "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                CaliEntryAlert CaliAlert = new CaliEntryAlert();
                CaliAlert.Show();
                CaliAlert.BringToFront();
            }
        
           
        }

        private void ShowSales()
        {
            try
            {
                FrmOrderProcessMDInew Sales = new FrmOrderProcessMDInew();
                Sales.WindowState = FormWindowState.Maximized;
                Sales.Show();
                Sales.BringToFront();

                DataSet DS = new DataSet();
                DS = BL.SelectRiskAlert("Fill", "", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    RiskAnalysisAlert RiskAlter = new RiskAnalysisAlert();
                    RiskAlter.Show();
                    RiskAlter.BringToFront();
                }

                String EmployeeCode = "";
                String EmployeeName = "";
                if (SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SWOT" || SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SWOT1" || SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "ADMIN")
                {
                    EmployeeName = SWOT_MFG.MdlAuto.StrUserName;
                }
                else
                {
                    EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);

                    EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_employeemaster", "EmployeeCode", EmployeeCode);
                }
                DataSet DSPND = new DataSet();
                DSPND = BL.SelectRiskAlert("Fill1", EmployeeName, "");
                int rowpnd = DSPND.Tables[0].Rows.Count;
                if (rowpnd > 0)
                {

                    FrmEnquiryDashboard RiskAlter = new FrmEnquiryDashboard();
                    RiskAlter.WindowState = FormWindowState.Maximized;
                    RiskAlter.Show();
                    RiskAlter.BringToFront();
                    
                   // EnquiryPendingAlert RiskAlter = new EnquiryPendingAlert();
                    //RiskAlter.Show();
                    //RiskAlter.BringToFront();

                    ////RiskAlter.TopLevel = true;
                    ////RiskAlter.Dock = DockStyle.None;
                    ////RiskAlter.StartPosition = FormStartPosition.CenterScreen;
                    ////RiskAlter.Location = new Point(1, 0);
                    //////ContactReview.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Height) - Convert.ToInt32(ContactReview.Height)) / 2), 0);
                    ////RiskAlter.WindowState = FormWindowState.Normal;
                    //////ContactReview.Height = Convert.ToInt32(splitContainer1.ClientSize.Height);
                    ////RiskAlter.Show();
                    ////RiskAlter.BringToFront();
                }
                
                //con = SW.SwotConnection();
                //con.Open();
                //cmd = new SqlCommand("Select COUNT(*) From ViwPendingForm", con);
                //int a = Convert.ToInt32(cmd.ExecuteScalar());
                //con.Close();
                //if (a > 0)
                //{
                //    FrmPendingForm PendingForm = new FrmPendingForm();
                //    PendingForm.WindowState = FormWindowState.Normal;
                //    PendingForm.Show();
                //    PendingForm.BringToFront();
                //}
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
            //MessageBox.Show("Currently not available", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);       
            try
            {
                FrmMDIMaintenance Maintenance = new FrmMDIMaintenance();
                Maintenance.WindowState = FormWindowState.Maximized;
                Maintenance.Show();
                Maintenance.BringToFront();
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
                bool chk = false;
                string CRYPT = "";
                CRYPT = SW.SWGet_Name("UPDATEKEY", "T01_UPDATETRACKING", "1", "1");
                if (!string.IsNullOrEmpty(CRYPT))
                {
                    string descpwd;
                    descpwd = BR.DecryptData("SWOTMAYA", CRYPT);
                    if (descpwd=="DEMO")
                    {
                        chk = true;
                    }
                    else
                    {
                        chk = false;
                    }
                }
                string s = SW.SWGet_Name("AccSerialNo", "Tbl_SettingsScreen", "1", "1");
                if (s == "Monthly")
                {
                    MdlAuto.AccSerialNo = 0;
                }
                else if (s == "Yearly")
                {
                    MdlAuto.AccSerialNo = 1;
                }

                if (chk == true)
                {
                    string AccountApplicaple = "No";
                    AccountApplicaple = SW.SWGet_Name("AccApplicable", "Tbl_SettingsScreen", "1", "1");
                    if (AccountApplicaple == "Yes")
                    {
                        FrmAccountsMDInew Accounts = new FrmAccountsMDInew();
                        Accounts.WindowState = FormWindowState.Maximized;
                        Accounts.Show();
                        Accounts.BringToFront();
                    }
                    else if (AccountApplicaple == "No")
                    {
                        FrmNONAccountsMDInew Accounts = new FrmNONAccountsMDInew();
                        Accounts.WindowState = FormWindowState.Maximized;
                        Accounts.Show();
                        Accounts.BringToFront();
                    }
                }
                else
                {
                    MessageBox.Show("Kindly Contact your SWOT Support Person", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                //con = SW.SwotConnection();
                //con.Open();
                //cmd = new SqlCommand("Select COUNT(*) From ViwPendingForm", con);
                //int a = Convert.ToInt32(cmd.ExecuteScalar());
                //con.Close();
                //if (a > 0)
                //{
                //    FrmPendingForm PendingForm = new FrmPendingForm();
                //    PendingForm.WindowState = FormWindowState.Normal;
                //    PendingForm.Show();
                //    PendingForm.BringToFront();
                //}
                //String Temp = "";
                //Temp = SW.SWGet_Name("SlNo", "Tbl_ReconciliationHd", "SlDate", SW.SWDateNow().ToString("dd/MMM/yyyy"));
                //if (Temp == "")
                //{
                //    FrmReconciliation Reconciliation = new FrmReconciliation();
                //    Reconciliation.WindowState = FormWindowState.Normal;
                //    Reconciliation.StartPosition = FormStartPosition.CenterScreen;
                //    Reconciliation.TopMost = true;
                //    Reconciliation.Show();
                //    Reconciliation.BringToFront();
                //}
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
                FrmPayrollMDInew Payroll = new FrmPayrollMDInew();
                Payroll.WindowState = FormWindowState.Maximized;
                Payroll.Show();
                Payroll.BringToFront();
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


            //ShowHR();
            ShowHrmsMain();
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
                    
            
          // ShowHR();
     
          ShowHrmsMain();
        }
        private void ShowHrmsMain()
        {
            try
            {
                string Sch = SW.SWGet_Name("HRMS", "Tbl_Payroll", "1", "1");
                string Sch1 = SW.SWGet_Name("HR", "Tbl_Payroll", "1", "1");
                if (Sch1 == "1"&& Sch=="0")
                {
                    FrmPayrollMDInew Payroll = new FrmPayrollMDInew();
                    Payroll.WindowState = FormWindowState.Maximized;
                    Payroll.Show();
                    Payroll.BringToFront();
                }
                if (Sch == "1"&& Sch1=="0")
                {
                    FrmHRMSPayrollMDInew Payroll = new FrmHRMSPayrollMDInew();
                    Payroll.WindowState = FormWindowState.Maximized;
                    Payroll.Show();
                    Payroll.BringToFront();
                }
                if (Sch == "1" && Sch1 == "1")
                {
                    FrmHrmsMain Payroll = new FrmHrmsMain();
                    Payroll.WindowState = FormWindowState.Maximized;
                    Payroll.Show();
                    Payroll.BringToFront();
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

        private void ShowUser()
        {
            try
            {

                //FrmPersonalMDIParent Personal = new FrmPersonalMDIParent();
                //Personal.WindowState = FormWindowState.Maximized;
                //Personal.Show();
                //Personal.BringToFront();

                FrmUserProfileMDInew Sales = new FrmUserProfileMDInew();
                Sales.WindowState = FormWindowState.Maximized;
                Sales.Show();
                Sales.BringToFront();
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
                FrmExcise Excise = new FrmExcise();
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
                FrmBudget Budget = new FrmBudget();
                Budget.WindowState = FormWindowState.Maximized;
                Budget.Show();
                Budget.BringToFront();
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
                FrmAdminMDInew Admin = new FrmAdminMDInew();
                Admin.WindowState = FormWindowState.Maximized;
                Admin.Show();
                Admin.BringToFront();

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
                FrmCostingMDInew Admin = new FrmCostingMDInew();
                Admin.WindowState = FormWindowState.Maximized;
                Admin.Show();
                Admin.BringToFront();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void ShowTask()
        {
            try
            {
                FrmTaskMDInew Admin = new FrmTaskMDInew();
                Admin.WindowState = FormWindowState.Maximized;
                Admin.Show();
                Admin.BringToFront();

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
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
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

        private void LnkApprovalPnd_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {

            //ShowQuality();
            //DataSet DS = new DataSet();
            //DS = BL.SelectCaliEntryAlert("Fill", "", "");
            //int row = DS.Tables[0].Rows.Count;
            //if (row > 0)
            //{
            //    CaliEntryAlert CaliAlert = new CaliEntryAlert();
            //    CaliAlert.Show();
            //    CaliAlert.BringToFront();
            //}
            //if (MdlAuto.PendingApprovalCount > 0)
            //{
            //    FrmApprovalPending ApprovedWorkOrder = new FrmApprovalPending();
            //    //FrmApp ApprovalPending = new FrmApp();
            //    ApprovedWorkOrder.ShowDialog();
            //}
        }

        private void ShowTool()
        {
            try
            {
                frmToolMDInew Production = new frmToolMDInew();
                Production.WindowState = FormWindowState.Maximized;
                Production.Show();
                Production.BringToFront();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void pbTool_Click(object sender, EventArgs e)
        {
            ShowTool();
        }

        private void pnlAccounts_Paint(object sender, PaintEventArgs e)
        {

        }

       
        private void ShowMISD()
        {
            try
            {

                FrmMISMain MIS = new FrmMISMain();
                MIS.WindowState = FormWindowState.Maximized;
                MIS.Show();
                MIS.BringToFront();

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

        private void MISptur_Click(object sender, EventArgs e)
        {
            ShowMISD();

        }

        private void MISPanel_Click(object sender, EventArgs e)
        {
            ShowMISD();
        }

        private void pictureBox2_Click(object sender, EventArgs e)
        {
            ShowNPD();
        }

        private void ShowDash()
        {
            try
            {
                FrmDashBoard DashBoard = new FrmDashBoard();
                DashBoard.WindowState = FormWindowState.Maximized;
                DashBoard.Show();
                DashBoard.BringToFront();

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
        private void ShowNPD()
        {
            try
            {
                FrmNPD RandD = new FrmNPD();
                RandD.WindowState = FormWindowState.Maximized;
                RandD.Show();
                RandD.BringToFront();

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
        private void panel1_Paint(object sender, PaintEventArgs e)
        {
            //ShowNPD();
        }

        private void PanelNPD_Click(object sender, EventArgs e)
        {
            ShowNPD();
        }

        private void PanDash_Click(object sender, EventArgs e)
        {
            ShowDash();
        }

        //private void PanDash_Paint(object sender, PaintEventArgs e)
        //{

        //}

        private void PicDash_Click(object sender, EventArgs e)
        {
            ShowDash();
        }

        private void LinkWorkOrder_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            try
            {
                DataSet DS2 = new DataSet();
                DataSet DS = new DataSet();
                string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);

                DS2 = BL.SelectDOC(s);
                int apprPendingCount = DS2.Tables[0].Rows.Count;
                LinkWorkOrder.Text = "Pending for Approval (" + apprPendingCount + ")";

                DS = BL.SelectDOC(s);
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    
                    FrmDocTypeRpt PurchaseNew1 = new FrmDocTypeRpt();
                    PurchaseNew1.Show();
                    PurchaseNew1.BringToFront();
                    frmMain_Load("", new EventArgs());
                    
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

        private void TmrPndCount_Tick(object sender, EventArgs e)
        {
            if (MdlAuto.ApprovalCount == 1)
            {
                DSPending = BL.SelectDOC(EmployeeCode);
                int apprPendingCount = DSPending.Tables[0].Rows.Count;
                LinkWorkOrder.Text = "Pending for Approval (" + apprPendingCount + ")";
                DataSet DS2 = new DataSet();
                DS2 = BL.SelectNotific(EmployeeCode, "NotificCount", MdlAuto.StrAccYear);
                int apprPendingCount1 = DS2.Tables[0].Rows.Count;
                LinkNotification.Text = "Notification (" + apprPendingCount1 + ")";
            }
        }

        private void PanDash_Paint(object sender, PaintEventArgs e)
        {

        }

        private void LinkNotification_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            try
            {
                DataSet DS2 = new DataSet();
                DataSet DS = new DataSet();
                string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);

                DS2 = BL.SelectNotific(s, "NotificCount", MdlAuto.StrAccYear);
                int apprPendingCount1 = DS2.Tables[0].Rows.Count;

                LinkNotification.Text = "Notification (" + apprPendingCount1 + ")";

                DS = BL.SelectNotific(s, "NotificCount", MdlAuto.StrAccYear);
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    FrmNotification PurchaseNew1 = new FrmNotification();
                    PurchaseNew1.Show();
                    PurchaseNew1.BringToFront();
                    PurchaseNew1.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
                    //PurchaseNew1.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                    //PurchaseNew1.Location = new System.Drawing.Point((FrmNotification.ActiveForm.Location.X + CustEnquiry.ActiveForm.Width / 2) - (PurchaseNew1.Width / 2), (CustEnquiry.ActiveForm.Location.Y + CustEnquiry.ActiveForm.Height / 2) - (PurchaseNew1.Height / 2));
                    //PurchaseNew1.Show(CustEnquiry.ActiveForm);
                   
                   // frmMain_Load("", new EventArgs());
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

        private void PicRefresh_Click(object sender, EventArgs e)
        {
            DataSet DS2 = new DataSet();
            DataSet DS = new DataSet();
            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);

            DS2 = BL.SelectDOC(s);
            int apprPendingCount = DS2.Tables[0].Rows.Count;
            LinkWorkOrder.Text = "Pending for Approval (" + apprPendingCount + ")";
        }

        private void panel1_Click(object sender, EventArgs e)
        {
            ShowTask();
        }

        private void panel1_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void panel1_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No;
        }

        private void pictureBox3_Click(object sender, EventArgs e)
        {
            ShowTask();
            DataSet DS = new DataSet();
            DS = BL.SelectTaskEntryAlert("Fill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                SubConDCValidityDateExpiredDetails SubConDCValidityDateExpiredDetails = new SubConDCValidityDateExpiredDetails();
                SubConDCValidityDateExpiredDetails.Show();
                SubConDCValidityDateExpiredDetails.BringToFront();
            }
        }

        private void pictureBox3_MouseEnter(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pictureBox3_MouseHover(object sender, EventArgs e)
        {
            Cursor = Cursors.Hand;
        }

        private void pictureBox3_MouseLeave(object sender, EventArgs e)
        {
            Cursor = Cursors.No;
        }

        private void pictureBox4_Click(object sender, EventArgs e)
        {
            try
            {
                DataSet DS2 = new DataSet();
                DataSet DS = new DataSet();
                string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);

                DS2 = BL.SelectNotific(s, "NotificCount", MdlAuto.StrAccYear);
                int apprPendingCount1 = DS2.Tables[0].Rows.Count;

                LinkNotification.Text = "Notification (" + apprPendingCount1 + ")";

                DS = BL.SelectNotific(s, "NotificCount", MdlAuto.StrAccYear);
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    FrmNotification PurchaseNew1 = new FrmNotification();
                    PurchaseNew1.Show();
                    PurchaseNew1.BringToFront();
                    PurchaseNew1.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
                    //PurchaseNew1.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                    //PurchaseNew1.Location = new System.Drawing.Point((FrmNotification.ActiveForm.Location.X + CustEnquiry.ActiveForm.Width / 2) - (PurchaseNew1.Width / 2), (CustEnquiry.ActiveForm.Location.Y + CustEnquiry.ActiveForm.Height / 2) - (PurchaseNew1.Height / 2));
                    //PurchaseNew1.Show(CustEnquiry.ActiveForm);

                    // frmMain_Load("", new EventArgs());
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

        private void pnlHR_Paint(object sender, PaintEventArgs e)
        {

        }

        private void Clock_Load(object sender, EventArgs e)
        {
            timer1_Tick(timer2, e);
        }

        private void pnlRandD_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pnlBudget_Paint(object sender, PaintEventArgs e)
        {

        }

        private void lblExcise_Click(object sender, EventArgs e)
        {

        }

        private void timer1_Tick(object sender, EventArgs e)
        {
            if (this.Width - 300 <= xpos)
            {
                //this.lblServerName2.Location = new System.Drawing.Point(0, ypos);
                //xpos = 0;
            }
            //else
            //{
            //    this.lblServerName2.Location = new System.Drawing.Point(xpos, ypos);
            //    xpos += 2;
            //}
            //if (xpos > 0 && xpos < 200)
            //{
            //    lblServerName2.ForeColor = Color.White;
            //}
            //else if (xpos > 200 && xpos < 500)
            //{
            //    lblServerName2.ForeColor = Color.Violet;
            //}
            //else if (xpos > 500)
            //{
            //    lblServerName2.ForeColor = Color.Plum;
            //}
        }

        private void timer2_Tick(object sender, EventArgs e)
        {
            DateTime saveUtcNow = DateTime.UtcNow;
            DateTime France = saveUtcNow.AddHours(1);
        }

        private void pnlPurchase_Paint(object sender, PaintEventArgs e)
        {

        }

    
    }
}
