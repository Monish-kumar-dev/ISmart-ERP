using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class ReleaseScreen : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        private int Release = 8;
        public ReleaseScreen()
        {
            InitializeComponent();
        }

        private void ReleaseScreen_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Quality", "Lock Release");
            SW.SWFormButtonStatus(this, StrAction);
            CmbType.SelectedIndex = 0;
            DisplayLock();
        }
        private void DisplayLock()
        {

            GridRelease.Rows.Count = 1;
            DataTable DT = BL.ReleaseSelect("Lock", "","","","");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridRelease.Rows.Add();
                    GridRelease[i + 1, 1] = DT.Rows[i]["Type"].ToString();
                    GridRelease[i + 1, 2] = DT.Rows[i]["TransNo"].ToString();
                    GridRelease[i + 1, 3] = Convert.ToDateTime(DT.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                    GridRelease[i + 1, 4] = DT.Rows[i]["Code"].ToString();
                    GridRelease[i + 1, 5] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[i]["Code"].ToString());
                    GridRelease[i + 1, 6] = DT.Rows[i]["ItemCode"].ToString();
                    GridRelease[i + 1, 7] = DT.Rows[i]["NoofRelease"].ToString();
                }
                SW.SWRowHeaderNocomp(GridRelease);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            int Count = 0;
            int RowCount = GridRelease.Rows.Count;
            int j = 0, i = 0;
            while (j < RowCount - 1)
            {
                if (Convert.ToBoolean(GridRelease[j + 1, 8]) != true)
                {
                    Count = Count + 1;
                    j = j + 1;
                }
                else
                {
                    j = j + 1;
                }
            }
            if (RowCount != Count + 1)
            {
                while (i < RowCount - 1)
                {
                    if (Convert.ToBoolean(GridRelease[i + 1, 8]) != true)
                    {
                        GridRelease.Rows.Remove(GridRelease.Rows[i + 1]);
                        RowCount = GridRelease.Rows.Count;
                        SW.SWRowHeaderNocomp(GridRelease);
                    }
                    else
                    {
                        i = i + 1;
                    }
                }
            }
            else
            {
                MessageBox.Show("Select Any one to Approval");
                GridRelease.Col = 8;
                return;
            }


            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";

                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "UserMenuDetailsSales", "Parent", "Item Approval", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }

                if (MdlAuto.StrUpate == "0")
                {

                    MessageBox.Show("Save Not Alloewd", SW.strCompanyName);
                    return;
                }

                SW.SWTxtBoxReadOnlyFalse(this);
                SW.SetFunctionalrights("Quality", "Lock Release");
                SW.SWFormButtonStatus(this, StrAction);
                BtnSubmit.Text = "&Submit";
                GridRelease.Enabled = true;
                if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                    DisplayLock();
                   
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
            DataTable DtInsert = new DataTable();
           
            int selectedRow = GridRelease.Row;
            for (int i = 0; i < GridRelease.Rows.Count; i++)
            {
                String Approved = Convert.ToString(GridRelease[i, 8]);
                String ChkApproved;
                if (Approved == "True")
                {
                    ChkApproved = "1";
                }
                else
                {
                    ChkApproved = "0";
                }
                if (ChkApproved == "1")
                {

                    int j = Convert.ToInt16(GridRelease[i, 7]) + 1;
                    DtInsert = BL.ReleaseSelect("Update", Convert.ToString(GridRelease[i, 2]), Convert.ToString(j),"","");
                }
            }
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Released SucessFully", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridRelease.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                DisplayLock();
                CmbType.Text = "Select";

                SW.SetFunctionalrights("Quality", "Lock Release");
                SW.SWFormButtonStatus(this, StrAction);
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            GridRelease.Rows.Count = 1;
            DisplayLock();
            CmbType.Text = "Select";
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            
                GridRelease.Rows.Count = 1;
                DataTable DT = BL.ReleaseSelect("Get", CmbType.Text,"",TxtlocationCode.Text,TxtvendorCode.Text);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridRelease.Rows.Add();
                        GridRelease[i + 1, 1] = DT.Rows[i]["Type"].ToString();
                        GridRelease[i + 1, 2] = DT.Rows[i]["TransNo"].ToString();
                        GridRelease[i + 1, 3] = Convert.ToDateTime(DT.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                        GridRelease[i + 1, 4] = DT.Rows[i]["Code"].ToString();
                        GridRelease[i + 1, 5] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[i]["Code"].ToString());
                        GridRelease[i + 1, 6] = DT.Rows[i]["ItemCode"].ToString();
                        GridRelease[i + 1, 7] = DT.Rows[i]["NoofRelease"].ToString();
                    }
                    SW.SWRowHeaderNocomp(GridRelease);
                }
           
        }

        private void button1_Click(object sender, EventArgs e)
        {
           
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GridRelease.Rows.Count = 1;
            DisplayLock();
            TxtvendorCode.Clear();
            TxtvendorName.Clear();
            TxtlocationCode.Clear();
            TxtLocationName.Clear();
            CmbType.Text = "Select";
        }


        public void Callsearch(string _strOpt)
        {
          try
         {
            switch (_strOpt)
            {

                case "Location":
                    SW.SWComSearch("Marketcallsearch1", "ReleaseLocation", "Location",TxtvendorCode.Text,CmbType.Text, "", "", "", "", "", "", "");
                    break;
                case "Vendor":
                    SW.SWComSearch("Marketcallsearch1", "ReleaseVendor", "Vendor", TxtlocationCode.Text, CmbType.Text, "", "", "", "", "", "", "");
                    break;
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
         {
             try
             {
                 switch (SWOT_MFG.MdlAuto.Tmpfield)
                 {
                     case "Location":
                         TxtlocationCode.Text = FrmViewNew.listvar;
                         TxtLocationName.Text = FrmViewNew.ListSubVar;
                         break;
                     case "Vendor":
                         TxtvendorCode.Text = FrmViewNew.listvar;
                         TxtvendorName.Text = FrmViewNew.ListSubVar;
                         break;


                 }
             }
              
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
         }

         private void TxtLocationName_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("Location");
                 SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Release");
                 FrmV.Show(this);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
         {
             if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
             {
                 Callsearch("Location");
                 SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Release");
                 FrmV.ShowDialog(this);
                 e.Handled = true;
             }
             e.Handled = true;    
         }

         private void TxtLocationName_Leave(object sender, EventArgs e)
         {
             lblhelp.Visible = false;
         }

         private void TxtLocationName_Enter(object sender, EventArgs e)
         {
             lblhelp.Visible = true;
         }

         private void TxtvendorName_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("Vendor");
                 SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Release");
                 FrmV.Show(this);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void TxtvendorName_Enter(object sender, EventArgs e)
         {
             lblhelp1.Visible = true;
         }

         private void TxtvendorName_KeyDown(object sender, KeyEventArgs e)
         {
             if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
             {
                 int keyCode = (int)Keys.F1;
                 if ((int)e.KeyCode == keyCode)
                 {
                     Callsearch("Vendor");
                     SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Release");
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

         private void TxtvendorName_KeyPress(object sender, KeyPressEventArgs e)
         {
             if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
             {
                 Callsearch("Vendor");
                 SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Release");
                 FrmV.ShowDialog(this);
                 e.Handled = true;
             }
             e.Handled = true;   
         }

         private void TxtvendorName_Leave(object sender, EventArgs e)
         {
             lblhelp1.Visible = false;
         }
    }
}
