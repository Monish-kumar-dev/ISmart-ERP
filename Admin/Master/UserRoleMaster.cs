using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using C1.Win.C1FlexGrid.Classic;

namespace SWOT_MFG
{
    public partial class UserRoleMaster : Form
    {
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

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocatesch = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataRow DRow1;
        String StrAction, ErrorResult, RowDelete = "";
        int _intIncNo;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public UserRoleMaster()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void UserRoleMaster_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Admin", "Role Master");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            GrdRole.AllowEditing = true;
            Process("");
        }

        private void UserRoleMaster_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
        }

        private void UserRoleMaster_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Admin", "Role Master");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void Process(string RoleNo)
        {
            GrdRole.Cols = 8;
            GrdRole.Rows = 1;
            DataSet DS = new DataSet();
            GrdRole.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            GrdRole.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdRole.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            GrdRole.Tree.Style = TreeStyleFlags.Simple;
            GrdRole.Tree.Column = 0;
            //set merging, dragging and freezing permissions
            GrdRole.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdRole.AllowDragging = AllowDraggingEnum.None;
            GrdRole.AllowFreezing = AllowFreezingEnum.None;
            GrdRole.AllowSorting = AllowSortingEnum.None;
            GrdRole[0, 0] = "Module Name";
            GrdRole[0, 1] = "Screen Name";
            GrdRole[0, 2] = "All Rights";
            GrdRole[0, 3] = "Add";
            GrdRole[0, 4] = "Edit";
            GrdRole[0, 5] = "View";
            GrdRole[0, 6] = "Delete";
            GrdRole.set_ColWidth(0, 150);
            GrdRole.set_ColWidth(1, 250);
            GrdRole.OutlineCol = 0;
            if (BtnSubmit.Text == "&Submit")
            {
                DS = BL.SelectUserRoleMaster("", "FillData", "", "","","");
            }
            else
            {
                DS = BL.SelectUserRoleMaster(RoleNo, "SelectDt", "", "","","");
            }
            if (DS.Tables[0].Rows.Count > 0)
            {
                GrdRole.FrozenCols = 2;
                GrdRole.OutlineCol = 0;
                 
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    GrdRole.Rows = GrdRole.Rows + 1;
                    GrdRole.set_IsSubtotal(GrdRole.Rows - 1, true);
                    GrdRole.set_RowOutlineLevel(GrdRole.Rows - 1, 0);
                    if (BtnSubmit.Text == "&Submit")
                    {
                        GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[0].Rows[i]["ModuleDescription"].ToString();
                        GrdRole.Rows = GrdRole.Rows + 1;
                        GrdRole[GrdRole.Rows - 1, 1] = "Select All";
                    }
                    else
                    {
                        GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[0].Rows[i]["ModuleDescription"].ToString();
                        if (DS.Tables[8].Rows.Count > 0)
                        {
                            GrdRole.Rows = GrdRole.Rows + 1;
                            GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[8].Rows[i]["ScreenName"].ToString();
                            GrdRole[GrdRole.Rows - 1, 2] = DS.Tables[8].Rows[i]["AllRights"];
                            GrdRole[GrdRole.Rows - 1, 3] = DS.Tables[8].Rows[i]["Add1"];
                            GrdRole[GrdRole.Rows - 1, 4] = DS.Tables[8].Rows[i]["Edit1"];
                            GrdRole[GrdRole.Rows - 1, 5] = DS.Tables[8].Rows[i]["View1"];
                            GrdRole[GrdRole.Rows - 1, 6] = DS.Tables[8].Rows[i]["Delete1"];
                        }
                    }
                    if (DS.Tables[1].Rows.Count > 0)
                    {
                        for (int j = 0; j < DS.Tables[1].Rows.Count; j++)
                        {
                            if (DS.Tables[0].Rows[i]["ModuleSlNo"].ToString() == DS.Tables[1].Rows[j]["ParentId"].ToString())
                            {
                                GrdRole.Rows = GrdRole.Rows + 1;
                                GrdRole.set_IsSubtotal(GrdRole.Rows - 1, false);
                                GrdRole.set_RowOutlineLevel(GrdRole.Rows - 1, 1);
                                if (BtnSubmit.Text == "&Submit")
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[1].Rows[j]["ModuleDefiner"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[1].Rows[j]["ModuleDescription"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[1].Rows[j]["ParentId"].ToString();
                                }
                                else
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[1].Rows[j]["ModuleType"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[1].Rows[j]["ScreenName"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 2] = DS.Tables[1].Rows[j]["AllRights"];
                                    GrdRole[GrdRole.Rows - 1, 3] = DS.Tables[1].Rows[j]["Add1"];
                                    GrdRole[GrdRole.Rows - 1, 4] = DS.Tables[1].Rows[j]["Edit1"];
                                    GrdRole[GrdRole.Rows - 1, 5] = DS.Tables[1].Rows[j]["View1"];
                                    GrdRole[GrdRole.Rows - 1, 6] = DS.Tables[1].Rows[j]["Delete1"];
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[1].Rows[j]["ParentId"].ToString();
                                }
                            }
                        }
                    }
                    if (DS.Tables[2].Rows.Count > 0)
                    {
                        for (int k = 0; k < DS.Tables[2].Rows.Count; k++)
                        {
                            if (DS.Tables[0].Rows[i]["ModuleSlNo"].ToString() == DS.Tables[2].Rows[k]["ParentId"].ToString())
                            {
                                GrdRole.Rows = GrdRole.Rows + 1;
                                GrdRole.set_IsSubtotal(GrdRole.Rows - 1, false);
                                GrdRole.set_RowOutlineLevel(GrdRole.Rows - 1, 1);
                                if (BtnSubmit.Text == "&Submit")
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[2].Rows[k]["ModuleDefiner"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[2].Rows[k]["ModuleDescription"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[2].Rows[k]["ParentId"].ToString();
                                }
                                else
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[2].Rows[k]["ModuleType"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[2].Rows[k]["ScreenName"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 2] = DS.Tables[2].Rows[k]["AllRights"];
                                    GrdRole[GrdRole.Rows - 1, 3] = DS.Tables[2].Rows[k]["Add1"];
                                    GrdRole[GrdRole.Rows - 1, 4] = DS.Tables[2].Rows[k]["Edit1"];
                                    GrdRole[GrdRole.Rows - 1, 5] = DS.Tables[2].Rows[k]["View1"];
                                    GrdRole[GrdRole.Rows - 1, 6] = DS.Tables[2].Rows[k]["Delete1"];
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[2].Rows[k]["ParentId"].ToString();
                                }

                            }
                        }
                    }
                    if (DS.Tables[3].Rows.Count > 0)
                    {
                        for (int l = 0; l < DS.Tables[3].Rows.Count; l++)
                        {
                            if (DS.Tables[0].Rows[i]["ModuleSlNo"].ToString() == DS.Tables[3].Rows[l]["ParentId"].ToString())
                            {
                                GrdRole.Rows = GrdRole.Rows + 1;
                                GrdRole.set_IsSubtotal(GrdRole.Rows - 1, false);
                                GrdRole.set_RowOutlineLevel(GrdRole.Rows - 1, 1);
                                if (BtnSubmit.Text == "&Submit")
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[3].Rows[l]["ModuleDefiner"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[3].Rows[l]["ModuleDescription"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[3].Rows[l]["ParentId"].ToString();
                                }
                                else
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[3].Rows[l]["ModuleType"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[3].Rows[l]["ScreenName"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 2] = DS.Tables[3].Rows[l]["AllRights"];
                                    GrdRole[GrdRole.Rows - 1, 3] = DS.Tables[3].Rows[l]["Add1"];
                                    GrdRole[GrdRole.Rows - 1, 4] = DS.Tables[3].Rows[l]["Edit1"];
                                    GrdRole[GrdRole.Rows - 1, 5] = DS.Tables[3].Rows[l]["View1"];
                                    GrdRole[GrdRole.Rows - 1, 6] = DS.Tables[3].Rows[l]["Delete1"];
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[3].Rows[l]["ParentId"].ToString();
                                }
                            }
                        }
                    }
                    if (DS.Tables[4].Rows.Count > 0)
                    {
                        for (int m = 0; m < DS.Tables[4].Rows.Count; m++)
                        {
                            if (DS.Tables[0].Rows[i]["ModuleSlNo"].ToString() == DS.Tables[4].Rows[m]["ParentId"].ToString())
                            {
                                GrdRole.Rows = GrdRole.Rows + 1;
                                GrdRole.set_IsSubtotal(GrdRole.Rows - 1, false);
                                GrdRole.set_RowOutlineLevel(GrdRole.Rows - 1, 1);
                                if (BtnSubmit.Text == "&Submit")
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[4].Rows[m]["ModuleDefiner"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[4].Rows[m]["ModuleDescription"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[4].Rows[m]["ParentId"].ToString();
                                }
                                else
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[4].Rows[m]["ModuleType"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[4].Rows[m]["ScreenName"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 2] = DS.Tables[4].Rows[m]["AllRights"];
                                    GrdRole[GrdRole.Rows - 1, 3] = DS.Tables[4].Rows[m]["Add1"];
                                    GrdRole[GrdRole.Rows - 1, 4] = DS.Tables[4].Rows[m]["Edit1"];
                                    GrdRole[GrdRole.Rows - 1, 5] = DS.Tables[4].Rows[m]["View1"];
                                    GrdRole[GrdRole.Rows - 1, 6] = DS.Tables[4].Rows[m]["Delete1"];
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[4].Rows[m]["ParentId"].ToString();
                                }
                            }
                        }
                    }
                    if (DS.Tables[5].Rows.Count > 0)
                    {
                        for (int n = 0; n < DS.Tables[5].Rows.Count; n++)
                        {
                            if (DS.Tables[0].Rows[i]["ModuleSlNo"].ToString() == DS.Tables[5].Rows[n]["ParentId"].ToString())
                            {
                                GrdRole.Rows = GrdRole.Rows + 1;
                                GrdRole.set_IsSubtotal(GrdRole.Rows - 1, false);
                                GrdRole.set_RowOutlineLevel(GrdRole.Rows - 1, 1);
                                if (BtnSubmit.Text == "&Submit")
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[5].Rows[n]["ModuleDefiner"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[5].Rows[n]["ModuleDescription"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[5].Rows[n]["ParentId"].ToString();
                                }
                                else
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[5].Rows[n]["ModuleType"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[5].Rows[n]["ScreenName"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 2] = DS.Tables[5].Rows[n]["AllRights"];
                                    GrdRole[GrdRole.Rows - 1, 3] = DS.Tables[5].Rows[n]["Add1"];
                                    GrdRole[GrdRole.Rows - 1, 4] = DS.Tables[5].Rows[n]["Edit1"];
                                    GrdRole[GrdRole.Rows - 1, 5] = DS.Tables[5].Rows[n]["View1"];
                                    GrdRole[GrdRole.Rows - 1, 6] = DS.Tables[5].Rows[n]["Delete1"];
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[5].Rows[n]["ParentId"].ToString();
                                }
                            }
                        }
                    }
                    if (DS.Tables[6].Rows.Count > 0)
                    {
                        for (int p = 0; p < DS.Tables[6].Rows.Count; p++)
                        {
                            if (DS.Tables[0].Rows[i]["ModuleSlNo"].ToString() == DS.Tables[6].Rows[p]["ParentId"].ToString())
                            {
                                GrdRole.Rows = GrdRole.Rows + 1;
                                GrdRole.set_IsSubtotal(GrdRole.Rows - 1, false);
                                GrdRole.set_RowOutlineLevel(GrdRole.Rows - 1, 1);
                                if (BtnSubmit.Text == "&Submit")
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[6].Rows[p]["ModuleDefiner"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[6].Rows[p]["ModuleDescription"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[6].Rows[p]["ParentId"].ToString();
                                }
                                else
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[6].Rows[p]["ModuleType"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[6].Rows[p]["ScreenName"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 2] = DS.Tables[6].Rows[p]["AllRights"];
                                    GrdRole[GrdRole.Rows - 1, 3] = DS.Tables[6].Rows[p]["Add1"];
                                    GrdRole[GrdRole.Rows - 1, 4] = DS.Tables[6].Rows[p]["Edit1"];
                                    GrdRole[GrdRole.Rows - 1, 5] = DS.Tables[6].Rows[p]["View1"];
                                    GrdRole[GrdRole.Rows - 1, 6] = DS.Tables[6].Rows[p]["Delete1"];
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[6].Rows[p]["ParentId"].ToString();
                                }
                            }
                        }
                    }
                    if (DS.Tables[7].Rows.Count > 0)
                    {
                        for (int q = 0; q < DS.Tables[7].Rows.Count; q++)
                        {
                            if (DS.Tables[0].Rows[i]["ModuleSlNo"].ToString() == DS.Tables[7].Rows[q]["ParentId"].ToString())
                            {
                                GrdRole.Rows = GrdRole.Rows + 1;
                                GrdRole.set_IsSubtotal(GrdRole.Rows - 1, false);
                                GrdRole.set_RowOutlineLevel(GrdRole.Rows - 1, 1);
                                if (BtnSubmit.Text == "&Submit")
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[7].Rows[q]["ModuleDefiner"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[7].Rows[q]["ModuleDescription"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[7].Rows[q]["ParentId"].ToString();
                                }
                                else
                                {
                                    GrdRole[GrdRole.Rows - 1, 0] = DS.Tables[7].Rows[q]["ModuleType"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 1] = DS.Tables[7].Rows[q]["ScreenName"].ToString();
                                    GrdRole[GrdRole.Rows - 1, 2] = DS.Tables[7].Rows[q]["AllRights"];
                                    GrdRole[GrdRole.Rows - 1, 3] = DS.Tables[7].Rows[q]["Add1"];
                                    GrdRole[GrdRole.Rows - 1, 4] = DS.Tables[7].Rows[q]["Edit1"];
                                    GrdRole[GrdRole.Rows - 1, 5] = DS.Tables[7].Rows[q]["View1"];
                                    GrdRole[GrdRole.Rows - 1, 6] = DS.Tables[7].Rows[q]["Delete1"];
                                    GrdRole[GrdRole.Rows - 1, 7] = DS.Tables[7].Rows[q]["ParentId"].ToString();
                                }
                            }
                        }
                    }
                
                }
                GrdRole.Tree.Show(1);
            }
        }

        private void GrdRole_CellChanged(object sender, RowColEventArgs e)
        {
            
        }

        private void GrdRole_Click(object sender, EventArgs e)
        {
            CellChanged(0);
        }

        private DataSet ReturnData()
        {
             DataSet DT = new DataSet();
            if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "Purchase")
            {
                DT = BL.SelectUserRoleMaster("Purchase", "Count",  "", "","","");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "Tool Maintenance")
            {
                DT = BL.SelectUserRoleMaster("Tool Maintenance", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "Stores")
            {
                DT = BL.SelectUserRoleMaster("Stores", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "Accounts")
            {
                DT = BL.SelectUserRoleMaster("Accounts", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "Excise")
            {
                DT = BL.SelectUserRoleMaster("Excise", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "R & D")
            {
                DT = BL.SelectUserRoleMaster("R & D", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "Quality")
            {
                DT = BL.SelectUserRoleMaster("Quality", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "Budget")
            {
                DT = BL.SelectUserRoleMaster("Budget", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "Marketing")
            {
                DT = BL.SelectUserRoleMaster("Marketing", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "Service")
            {
                DT = BL.SelectUserRoleMaster("Service", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "Production")
            {
                DT = BL.SelectUserRoleMaster("Production", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "HR")
            {
                DT = BL.SelectUserRoleMaster("HR", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "Admin")
            {
                DT = BL.SelectUserRoleMaster("Admin", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "Maintenance")
            {
                DT = BL.SelectUserRoleMaster("Maintenance", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "Costing")
            {
                DT = BL.SelectUserRoleMaster("Costing", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "NPD")
            {
                DT = BL.SelectUserRoleMaster("NPD", "Count", "", "", "", "");
            }
           
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "MIS")
            {
                DT = BL.SelectUserRoleMaster("MIS", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "MIS Quality")
            {
                DT = BL.SelectUserRoleMaster("MIS Quality", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "MIS Stores")
            {
                DT = BL.SelectUserRoleMaster("MIS Stores", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "MIS Production")
            {
                DT = BL.SelectUserRoleMaster("MIS Production", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "MIS Sales")
            {
                DT = BL.SelectUserRoleMaster("MIS Sales", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "User Profile")
            {
                DT = BL.SelectUserRoleMaster("User Profile", "Count", "", "", "", "");
            }
            else if (Convert.ToString(GrdRole[GrdRole.RowSel - 1, 0]) == "DashBoard")
            {
                DT = BL.SelectUserRoleMaster("DashBoard", "Count", "", "", "", "");
            }
            return DT;
        }

        private void CellChanged(int Status)
        {
            if (GrdRole.ColSel == 3 || GrdRole.ColSel == 4)
            {
                bool Check = Convert.ToBoolean(GrdRole[GrdRole.RowSel, GrdRole.ColSel]);
                if (Status == 1)
                {
                    if (Check == false)
                    {
                        GrdRole[GrdRole.RowSel, 5] = true;
                    }
                 
                }
                else
                {
                    if (Check == true)
                    {
                        GrdRole[GrdRole.RowSel, 5] = true;
                    }
                   
                }

                if (Convert.ToString(GrdRole[GrdRole.RowSel, 1]) == "Select All")
                {
                    DataSet DT = new DataSet();
                    DT = ReturnData();
                    bool Check1 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 2]);
                    if (Status == 1)
                    {
                        if (Check1 == false)
                        {
                            for (int i = 0; i < DT.Tables[0].Rows.Count; i++)
                            {
                                int CurrentRow = GrdRole.RowSel + i;
                                GrdRole[CurrentRow + 1, 5] = true;
                            }
                        }
                    }
                    else
                    {
                        if (Check == true)
                        {
                            for (int i = 0; i < DT.Tables[0].Rows.Count; i++)
                            {
                                int CurrentRow = GrdRole.RowSel + i;
                                GrdRole[CurrentRow + 1, 5] = true;
                            }
                        }

                    }
                }   
            }

            if (GrdRole.ColSel == 2)
            {
                if (Convert.ToString(GrdRole[GrdRole.RowSel, 1]) == "Select All")
                {
                    DataSet DT = new DataSet();
                    DT = ReturnData();
                     bool Check1 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 2]);
                     if (Status == 1)
                     {
                         if (Check1 == true)
                         {
                             GrdRole[GrdRole.RowSel, 3] = false;
                             GrdRole[GrdRole.RowSel, 4] = false;
                             GrdRole[GrdRole.RowSel, 5] = false;
                             GrdRole[GrdRole.RowSel, 6] = false;
                             for (int i = 0; i < DT.Tables[0].Rows.Count; i++)
                             {
                                 int CurrentRow = GrdRole.RowSel + i;
                                     GrdRole[CurrentRow + 1, 2] = false;
                                     GrdRole[CurrentRow + 1, 3] = false;
                                     GrdRole[CurrentRow + 1, 4] = false;
                                     GrdRole[CurrentRow + 1, 5] = false;
                                     GrdRole[CurrentRow + 1, 6] = false;
                             }
                         }
                         else
                         {
                             GrdRole[GrdRole.RowSel, 3] = true;
                             GrdRole[GrdRole.RowSel, 4] = true;
                             GrdRole[GrdRole.RowSel, 5] = true;
                             GrdRole[GrdRole.RowSel, 6] = true;
                             for (int i = 0; i < DT.Tables[0].Rows.Count; i++)
                             {
                                 int CurrentRow = GrdRole.RowSel + i;
                                     GrdRole[CurrentRow + 1, 2] = true;
                                     GrdRole[CurrentRow + 1, 3] = true;
                                     GrdRole[CurrentRow + 1, 4] = true;
                                     GrdRole[CurrentRow + 1, 5] = true;
                                     GrdRole[CurrentRow + 1, 6] = true;
                             }
                         }
                     }
                     else
                     {
                         if (Check1 == true)
                         {
                             for (int i = 0; i <= DT.Tables[0].Rows.Count; i++)
                             {
                                 int CurrentRow = GrdRole.RowSel + i;
                                     GrdRole[CurrentRow, 2] = true;
                                     GrdRole[CurrentRow, 3] = true;
                                     GrdRole[CurrentRow, 4] = true;
                                     GrdRole[CurrentRow, 5] = true;
                                     GrdRole[CurrentRow, 6] = true;
                             }
                         }
                         else
                         {
                             for (int i = 0; i <= DT.Tables[0].Rows.Count; i++)
                             {
                                 int CurrentRow = GrdRole.RowSel + i;
                                     GrdRole[CurrentRow, 2] = false;
                                     GrdRole[CurrentRow, 3] = false;
                                     GrdRole[CurrentRow, 4] = false;
                                     GrdRole[CurrentRow, 5] = false;
                                     GrdRole[CurrentRow, 6] = false;
                             }
                         }
                     }
                }
                bool Check = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 2]);
                if (Convert.ToString(GrdRole[GrdRole.RowSel, 7]) != "")
                {
                    if (Status == 1)
                    {
                        if (Check == true)
                        {
                            GrdRole[GrdRole.RowSel, 3] = false;
                            GrdRole[GrdRole.RowSel, 4] = false;
                            GrdRole[GrdRole.RowSel, 5] = false;
                            GrdRole[GrdRole.RowSel, 6] = false;
                        }
                        else
                        {
                            GrdRole[GrdRole.RowSel, 3] = true;
                            GrdRole[GrdRole.RowSel, 4] = true;
                            GrdRole[GrdRole.RowSel, 5] = true;
                            GrdRole[GrdRole.RowSel, 6] = true;
                        }
                    }
                    else
                    {
                        if (Check == true)
                        {
                            GrdRole[GrdRole.RowSel, 3] = true;
                            GrdRole[GrdRole.RowSel, 4] = true;
                            GrdRole[GrdRole.RowSel, 5] = true;
                            GrdRole[GrdRole.RowSel, 6] = true;
                        }
                        else
                        {
                            GrdRole[GrdRole.RowSel, 3] = false;
                            GrdRole[GrdRole.RowSel, 4] = false;
                            GrdRole[GrdRole.RowSel, 5] = false;
                            GrdRole[GrdRole.RowSel, 6] = false;
                        }
                    }
                }

                //validate All Rights Click
                string ParentId = Convert.ToString(GrdRole[GrdRole.RowSel, 7]);
                for (int x = 1; x < GrdRole.Rows; x++)
                {
                    if (ParentId == Convert.ToString(GrdRole[x, 7]) && Convert.ToString(GrdRole[x - 1, 1]) == "Select All")
                    {
                        bool Check3 = Convert.ToBoolean(GrdRole[x - 1, GrdRole.ColSel]);
                        bool Check5 = Convert.ToBoolean(GrdRole[x - 1, 2]);
                        bool Check4 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, GrdRole.ColSel]);
                        if (Status == 1)
                        {
                            if (Check3 == true && Check4 == true)
                            {
                                GrdRole[x - 1, GrdRole.ColSel] = false;
                            }
                            if (Check3 == true && Check4 == true)
                            {
                                GrdRole[x - 1, 2] = false;
                                GrdRole[x - 1, 3] = false;
                                GrdRole[x - 1, 4] = false;
                                GrdRole[x - 1, 5] = false;
                                GrdRole[x - 1, 6] = false;
                            }
                        }
                        else
                        {
                            if (Check3 == true && Check4 == false)
                            {
                                GrdRole[x - 1, GrdRole.ColSel] = false;
                            }
                            if (Check3 == true && Check4 == false )
                            {
                                GrdRole[x - 1, 2] = false;
                                GrdRole[x - 1, 3] = false;
                                GrdRole[x - 1, 4] = false;
                                GrdRole[x - 1, 5] = false;
                                GrdRole[x - 1, 6] = false;
                            }
                        }
                    }
                }

            }

            if (GrdRole.ColSel == 3 || GrdRole.ColSel == 4 || GrdRole.ColSel == 5 || GrdRole.ColSel == 6)
            {
                //Validate herizontal Check box
                bool Check = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 2]);
                bool Check1 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, GrdRole.ColSel]);
                bool Checked1 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 3]);
                bool Checked2 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 4]);
                bool Checked3 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 5]);
                bool Checked4 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 6]);
                if (Status == 1)
                {
                    int xyz = GrdRole.ColSel;
                    bool Checked5 = true;
                    bool Checked6 = true;
                    bool Checked7 = true;
                    bool Checked8 = true;
                    if (xyz == 3)
                    {
                         Checked5 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, xyz]);
                         Checked6 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 4]);
                         Checked7 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 5]);
                         Checked8 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 6]);
                    }
                    else if (xyz == 4)
                    {
                        Checked5 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, xyz]);
                        Checked6 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 3]);
                        Checked7 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 5]);
                        Checked8 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 6]);
                    }
                    else if (xyz == 5)
                    {
                        Checked5 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, xyz]);
                        Checked6 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 3]);
                        Checked7 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 4]);
                        Checked8 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 6]);
                    }
                    else if (xyz == 6)
                    {
                        Checked5 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, xyz]);
                        Checked6 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 3]);
                        Checked7 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 4]);
                        Checked8 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, 5]);
                    }
                    if (Checked5 == false && Checked6 == true && Checked7 == true && Checked8 == true && Check1 == false)
                    {
                        GrdRole[GrdRole.RowSel, 2] = true;
                    }
                    if (Check == true && Check1 == true)
                    {
                        GrdRole[GrdRole.RowSel, 2] = false;
                    }
                   
                }
                else
                {
                    if (Check == true && Check1 == false)
                    {
                        GrdRole[GrdRole.RowSel, 2] = false;
                    }
                    if (Checked1 == true && Checked2 == true && Checked3 == true && Checked4 == true && Check1 == true)
                    {
                        GrdRole[GrdRole.RowSel, 2] = true;
                    }
                }

                //change select all in vertical check box
                if (Convert.ToString(GrdRole[GrdRole.RowSel, 1]) == "Select All")
                {
                    DataSet DT = new DataSet();
                    DT = ReturnData();
                    bool Check2 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, GrdRole.ColSel]);
                    if (Status == 1)
                    {
                        if (Check2 == true)
                        {
                            for (int i = 0; i < DT.Tables[0].Rows.Count; i++)
                            {
                                int CurrentRow = GrdRole.RowSel + i;
                                int CurrentCol = GrdRole.ColSel;
                                GrdRole[CurrentRow + 1, CurrentCol] = false;
                            }
                        }
                        else
                        {
                            for (int i = 0; i < DT.Tables[0].Rows.Count; i++)
                            {
                                int CurrentRow = GrdRole.RowSel + i;
                                int CurrentCol = GrdRole.ColSel;
                                GrdRole[CurrentRow + 1, CurrentCol] = true;
                            }
                        }
                    }
                    else
                    {
                        if (Check2 == true)
                        {
                            for (int i = 0; i <= DT.Tables[0].Rows.Count; i++)
                            {
                                int CurrentRow = GrdRole.RowSel + i;
                                int CurrentCol = GrdRole.ColSel;
                                GrdRole[CurrentRow, CurrentCol] = true;
                            }
                        }
                        else
                        {
                            for (int i = 0; i <= DT.Tables[0].Rows.Count; i++)
                            {
                                int CurrentRow = GrdRole.RowSel + i;
                                int CurrentCol = GrdRole.ColSel;
                                GrdRole[CurrentRow, CurrentCol] = false;
                            }
                        }
                    }
                }

                //Validate veritical check box
                string ParentId = Convert.ToString(GrdRole[GrdRole.RowSel, 7]);
                for (int x = 1; x < GrdRole.Rows; x++)
                {
                    if (ParentId == Convert.ToString(GrdRole[x, 7]) && Convert.ToString(GrdRole[x-1, 1]) == "Select All")
                    {
                        bool Check3 = Convert.ToBoolean(GrdRole[x-1, GrdRole.ColSel]);
                        bool Check5 = Convert.ToBoolean(GrdRole[x - 1, 2]);
                        bool Check4 = Convert.ToBoolean(GrdRole[GrdRole.RowSel, GrdRole.ColSel]);
                        if (Status == 1)
                        {
                            if (Check3 == true && Check4 == true)
                            {
                                GrdRole[x-1, GrdRole.ColSel] = false;
                            }
                            if (Check3 == true && Check4 == true && Check5==true)
                            {
                                GrdRole[x - 1, 2] = false;
                                GrdRole[x - 1, GrdRole.ColSel] = false;
                                //GrdRole[x - 1, 4] = false;
                                //GrdRole[x - 1, 5] = false;
                                //GrdRole[x - 1, 6] = false;
                            }
                        }
                        else
                        {
                            if (Check3 == true && Check4 == false)
                            {
                                GrdRole[x-1, GrdRole.ColSel] = false;
                            }
                            if (Check3 == true && Check4 == false && Check5 == true)
                            {
                                GrdRole[x - 1, 2] = false;
                                GrdRole[x - 1, GrdRole.ColSel] = false;
                                //GrdRole[x - 1, 4] = false;
                                //GrdRole[x - 1, 5] = false;
                                //GrdRole[x - 1, 6] = false;
                            }
                        }
                    }
                }

            }
        }

        private void GrdRole_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.Space;
             int keyCode1 = (int)Keys.Enter;
             if ((int)e.KeyCode == keyCode1)
             {
                 if (GrdRole.ColSel >= 2)
                 {
                     bool Check = Convert.ToBoolean(GrdRole[GrdRole.RowSel, GrdRole.ColSel]);
                     if (Check == true)
                     {
                         GrdRole[GrdRole.RowSel, GrdRole.ColSel] = false;
                     }
                     else
                     {
                         GrdRole[GrdRole.RowSel, GrdRole.ColSel] = true;
                     }
                 }
             }
             if ((int)e.KeyCode == keyCode)
            {
                CellChanged(1);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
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
                if (StrAction == "Save")
                {
                    if (!SW.ChkRepeatData("UserRoleMasterHd", "RoleName", TxtRoleName.Text))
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

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                if (!SW.ChkRepeatData("UserRoleMasterHd", "RoleName", TxtRoleName.Text) == true)
                {
                    return;
                }

                CodeGen();
            }
              DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();

                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("ModuleType", typeof(string)));
                DtData.Columns.Add(new DataColumn("ScreenName", typeof(string)));
                DtData.Columns.Add(new DataColumn("ParentId", typeof(string)));
                DtData.Columns.Add(new DataColumn("AllRights", typeof(Int16)));
                DtData.Columns.Add(new DataColumn("Add1", typeof(Int16)));
                DtData.Columns.Add(new DataColumn("Edit1", typeof(Int16)));
                DtData.Columns.Add(new DataColumn("View1", typeof(Int16)));
                DtData.Columns.Add(new DataColumn("Delete1", typeof(Int16)));

                for (int i = 1; i < GrdRole.Rows; i++)
                {
                    if (Convert.ToString(GrdRole[i, 1]) != "")
                    {
                        DRow = DtData.NewRow();
                        DRow["ModuleType"] = Convert.ToString(GrdRole[i, 0]);
                        DRow["ScreenName"] = Convert.ToString(GrdRole[i, 1]);
                        DRow["ParentId"] = Convert.ToString(GrdRole[i, 7]);
                        DRow["AllRights"] = Convert.ToInt16(GrdRole[i, 2]);
                        DRow["Add1"] = Convert.ToInt16(GrdRole[i, 3]);
                        DRow["Edit1"] = Convert.ToInt16(GrdRole[i, 4]);
                        DRow["View1"] = Convert.ToInt16(GrdRole[i, 5]);
                        DRow["Delete1"] = Convert.ToInt16(GrdRole[i, 6]);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }

                DtInsert = BL.UserRoleMaster(TxtRoleCode.Text, TxtRoleName.Text, MdlAuto.StrUserName, FlagType, DtAllocate);
                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Role Code" + " " + TxtRoleCode.Text + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DefaultValue();
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
        }

        private void DefaultValue()
        {
            SW.SetFunctionalrights("Admin", "Role Master");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, StrAction);
            SW.SWCntrlsClear(this);
            BtnSubmit.Text = "&Submit";
            TxtRoleName.Enabled = true;
            Process("");
            TxtRoleName.Focus();
        }

        private void CodeGen()
        {
            _intIncNo = SW.SWGetMaxCode("UserRoleMasterHd", "RoleSlNo", "", "", "", "");
            TxtRoleCode.Text = Convert.ToString(string.Format("{0:D3}", _intIncNo));
        }

        private void TxtRoleName_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtRoleName, 2, 50, "Role Name");
            if (BtnSubmit.Text == "&Submit")
            {
                if (!SW.ChkRepeatData("UserRoleMasterHd", "RoleName", TxtRoleName.Text))
                {
                    TxtRoleName.Clear();
                    TxtRoleName.Focus();
                }
            }
        }

        private void TxtRoleName_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtRoleName, e);       
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                DefaultValue();
            }
        }

        private void FillGrid(string Type)
        {
            FlxGrdRoleMaster.Rows.Count = 1;
            DataSet dt = new DataSet();
            if (Type == "ShowAll")
            {
                dt = BL.SelectUserRoleMaster("", "FillGrid", "", "", "", "");
            }
            else if (Type == "")
            {
                dt = BL.SelectUserRoleMaster("", "FillGrid1", CurrentPageIndex.ToString(), CmbPageSize.Text, "", "");
            }
            else
            {
                dt = BL.SelectUserRoleMaster(TxtSRoleCode.Text, "Get", "", "", "", "");
            }
            if (dt.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < dt.Tables[0].Rows.Count; i++)
                {
                    FlxGrdRoleMaster.Rows.Add();
                    if (Type != "Get" && Type != "ShowAll")
                    {
                        FlxGrdRoleMaster[i + 1, 0] = dt.Tables[0].Rows[i]["RowNumber"].ToString();
                    }
                    FlxGrdRoleMaster[i + 1, 1] = dt.Tables[0].Rows[i]["RoleCode"].ToString();
                    FlxGrdRoleMaster[i + 1, 2] = dt.Tables[0].Rows[i]["RoleName"].ToString();

                }
            }
            if (Type != "")
            {
                SW.SWRowHeaderNocomp(FlxGrdRoleMaster);
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("");

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("");
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillGrid("");
                }
            }
            else
            {
                MessageBox.Show("Page Number Should Not be Empty");
            }
        }

        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectUserRoleMaster1("", "FillGrid", "", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0)
            {
                this.TotalPage += 1;
            }

        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlxGrdRoleMaster.Rows.Count > 1)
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

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (FlxGrdRoleMaster.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FillGrid("Get");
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
            FillGrid("");
            TxtPageNo_Validated("", e);
            TxtSRoleCode.Focus();
        }

        private void TblRole_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TblRole.SelectedTab.Text == "Edit")
            {
                CmbPageSize.Text = "10";
                FillGrid("");
                if (FlxGrdRoleMaster.Rows.Count > 1)
                {
                    CmbPageSize.Text = "10";
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = "1";
                    FillGrid("");
                    TxtSRoleCode.Focus();
                }
                else
                {
                    TabChange();
                }
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }
            }
        }

        private void TabChange()
        {
            FillGrid("");
            TxtPageNo.ReadOnly = true;
            CmbPageSize.Text = "10";
            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            TxtPageNo.Text = "1";
            BtnFirst.Visible = false;
            BtnLast.Visible = false;
            BtnPrevious.Visible = false;
            BtnNext.Visible = false;
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSRoleCode.Clear();
            TxtSRoleName.Clear();
            FillGrid("ShowAll");
            TxtSRoleCode.Focus();
        }

        private void FlxGrdRoleMaster_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = FlxGrdRoleMaster.Row;
            int CurrentRow1 = FlxGrdRoleMaster.MouseRow;
            if (CurrentRow >= 1 && CurrentRow1 > 0)
            {
                if (Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]) != "")
                {
                    if (FlxGrdRoleMaster.ColSel == 3)
                    {
                        SW.SetFunctionalrights("Admin", "Role Master");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        SW.SWFormButtonStatus(this, "Update");
                        TxtRoleCode.Text = Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]);
                        TxtRoleName.Text = Convert.ToString(FlxGrdRoleMaster[CurrentRow, 2]);
                        Process(Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]));
                        TblRole.SelectedTab = Add;
                        TxtRoleName.Enabled = false;
                        FlxGrdRoleMaster.Col = 1;
                    }
                    else if (FlxGrdRoleMaster.ColSel == 4)
                    {
                        SW.SetFunctionalrights("Admin", "Role Master");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Role Code", "Tbl_LoginDetails", "Role", Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]), "", "", "User Creation"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectUserRoleMaster1(Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]), "Delete", "", "", "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                FlxGrdRoleMaster.Col = 1;
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    DefaultValue();
                                    CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                    this.CurrentPageIndex = 1;
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    FillGrid("");
                                    TxtPageNo.Text = "1";
                                    if (FlxGrdRoleMaster.Rows.Count > 1)
                                    {
                                        TabChange();
                                    }
                                    TxtSRoleCode.Focus();
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                            FlxGrdRoleMaster.Col = 1;
                        }
                    }
                }
            }
        }

        private void TxtSRoleCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("RoleCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRoleMaster");
            FrmV.ShowDialog(this);
        }

        private void TxtSRoleCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("RoleCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRoleMaster");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSRoleCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("RoleCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UserRoleMaster");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSRoleCode_Enter(object sender, EventArgs e)
        {
            LblF11.Visible = true;
        }

        private void TxtSRoleCode_Leave(object sender, EventArgs e)
        {
            LblF11.Visible = false;
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "RoleCode":
                    SW.SWComSearch("UserRights", "USERROLECODE", "RoleCode", "", "", "", "", "", "", "", "", "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "RoleCode":
                    TxtSRoleCode.Text = FrmViewNew.listvar;
                    TxtSRoleName.Text = FrmViewNew.ListSubVar;
                    break;

            }
        }
    }
}
