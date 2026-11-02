using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;
using C1.Win.C1FlexGrid;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmPackingStandard : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();
        string FileExtension = "";
        String FilePath = "";
        String UplodeFile = "";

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

        public FrmPackingStandard()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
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
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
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
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {

                _intIncNo = SW.SWGetMaxCode("Tbl_PackingStandHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtEntryNo.Text = TmpInc.ToString();
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());



                //IncNo = SW.SWGetMaxCode("[Tbl_TeamFeasbilityHd]", "IncNo", "AccYear", "LocationCode", MdlAuto.StrAccYear, TxtLocationCode.Text);
                //TxtEntryNo.Text = Convert.ToString(String.Format("{0:D5}", IncNo));
                //TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //txtAccYear.Text = MdlAuto.StrAccYear;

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

        private void InsertTable(string Type)
        {
            int Customer = 0, Sea = 0, CartoonBox = 0, Bin = 0, Container = 0, HDPEbag = 0, PolytheneCover = 0, Others=0;
           
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text;
            if (ChkCustomer.Checked == true)
            {
                Customer = 1;
            }
            if (ChkSea.Checked == true)
            {
                Sea = 1;
            }
            if (ChkCartoon.Checked == true)
            {
                CartoonBox = 1;
            }
            if (ChkBin.Checked == true)
            {
                Bin = 1;
            }
            if (ChkContainer.Checked == true)
            {
                Container = 1;
            }
            if (ChkBag.Checked == true)
            {
                HDPEbag = 1;
            }
            if (ChkPolythene.Checked == true)
            {
                PolytheneCover = 1;
            }
            if (ChkOthers.Checked == true)
            {
                Others = 1;
            }

            //if (TxtDrawingPath.Text != "")
            //{
            //    String Path = TxtDrawingPath.Text;
            //    string item = TxtPartNo.Text;
            //   FileCopy2(Path, item);
            //}
            string photo;
            photo = TxtDrawingPath.Text;
            pictureBox1.ImageLocation = photo.ToString();
            pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;
            string filename = photo;
            byte[] ImageByte = System.IO.File.ReadAllBytes(filename);




            DtInsert = BL.InsertPackingStandard(TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text, txtAccYear.Text, TxtEntryDate.Text, TxtCustcode.Text, TxtCustName.Text, TxtPartNo.Text, TxtPartName.Text, SWOT_MFG.MdlAuto.StrUserName,
             Customer, Sea, CartoonBox, Bin, Container, HDPEbag, PolytheneCover, Others, TxtSize.Text, 
             TxtComponent.Text, TxtWeight.Text, TxtPackage.Text, Type, TmpInc, TxtLocationCode.Text,
             TxtDrawingPath.Text, ImageByte, TxtPreparedBy.Text,TxtApprovedBy.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtPartNo.Focus();
                    FillGrid();
                    CodeGen();
                    pictureBox1.ImageLocation = null;
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            
        }

        private void FillGrid()
        {
            GrdSTeamFeasb.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectPackingStandard("", "Fill");
          
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSTeamFeasb.Rows.Add();
                    GrdSTeamFeasb[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSTeamFeasb[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdSTeamFeasb[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                    GrdSTeamFeasb[i + 1, 4] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdSTeamFeasb[i + 1, 5] = DS.Tables[0].Rows[i]["PartName"].ToString();
                   
                }
            }

            
          
            SW.SWRowHeaderNoComp(GrdSTeamFeasb);
            //pictureBox1.ImageLocation = null;
        }


        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Part":
                        SW.SWComSearch("Select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a,Tbl_NpdPartMaster b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (select distinct d.PartNo from Tbl_PackingStandHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "","","", "", "", "", "", 0, "");
                        break;

                    //case "Part":
                    //    SW.SWComSearch("Select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a,Tbl_NpdPartMaster b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "EntryNo":
                        SW.SWComSearch("select distinct EntryNo,EntryDate,CustomerName,PartNo,PartName from Tbl_PackingStandHd", "EntryNo", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "Asc", "CustomerName", "Customer Name", "PartNo", "Part No", "PartName", "Part Name", "", "", "", "", "", 0, "");
                        break;
                    //case "Customer":
                    //    SW.SWComSearch("select CustomerCode,CustomerName from Tbl_Customer", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtCustcode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;
                        
                        break;
                    case "EntryNo":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;

                    //case "Customer":
                    //    TxtCustcode.Text = FrmView.listvar;
                    //    TxtCustName.Text = FrmView.ListSubVar;
                    //    break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "ApprovedBy":
                        //FlexGrdNet.Rows.Add();
                        TxtApprovedBy.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectPackingStandard(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                
               // TxtEntryNo.Text = DS.Tables[0].Rows[0]["EntryNo"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                txtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = DS.Tables[0].Rows[0]["PartName"].ToString();
            
                TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                TxtCustcode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();

                TxtSize.Text = DS.Tables[0].Rows[0]["Size"].ToString();
                TxtDrawingPath.Text = DS.Tables[0].Rows[0]["DrawingPath"].ToString();
                TxtComponent.Text = DS.Tables[0].Rows[0]["NoOfComponents"].ToString();
                TxtWeight.Text = DS.Tables[0].Rows[0]["WeightOfSingleComp"].ToString();
                TxtPackage.Text = DS.Tables[0].Rows[0]["WeightOfPackage"].ToString();
                if (DS.Tables[0].Rows[0]["Customer"].ToString() == "1")
                {
                    ChkCustomer.Checked = true;
                }
                if (DS.Tables[0].Rows[0]["Sea"].ToString() == "1")
                {
                    ChkSea.Checked = true;

                }
                if (DS.Tables[0].Rows[0]["CartoonBox"].ToString() == "1")
                {
                    ChkCartoon.Checked = true;

                }
                if (DS.Tables[0].Rows[0]["Bin"].ToString() == "1")
                {
                    ChkBin.Checked = true;
                }
                if (DS.Tables[0].Rows[0]["Container"].ToString() == "1")
                {
                    ChkContainer.Checked = true;

                }
                if (DS.Tables[0].Rows[0]["HDPEbag"].ToString() == "1")
                {
                    ChkBag.Checked = true;

                }
                if (DS.Tables[0].Rows[0]["PolytheneCover"].ToString() == "1")
                {
                    ChkPolythene.Checked = true;

                }
                if (DS.Tables[0].Rows[0]["Others"].ToString() == "1")
                {
                    ChkOthers.Checked = true;

                }
                MemoryStream ms = new MemoryStream((byte[])DS.Tables[0].Rows[0]["ImageByte"]);
                pictureBox1.Image = new Bitmap(ms);
                TxtPreparedBy.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();

            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntryNo.Clear();
                FillGrid();
                TxtSEntryNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdSTeamFeasb);
        }


       



        private void GrdSTeamFeasb_CellContentClick(object sender, DataGridViewCellEventArgs e)
        
        {
            //try
            //{
            //    if (Convert.ToString(GrdSTeamFeasb.CurrentRow.Cells[0].Value) != "")
            //    {
            //        if (GrdSTeamFeasb.CurrentCell.ColumnIndex == 5)
            //        {
            //           // FrmTeamFeasbility_Activated("", e);
            //            StrAction = "Update";
            //            BtnSubmit.Text = "&Update";
            //            String[] Sps = Convert.ToString(GrdSTeamFeasb.CurrentRow.Cells[0].Value).Split('/');
            //          //  TxtEntryNo.Text = Sps[0];
            //         //   txtAccYear.Text = Sps[1];
            //        //    String[] Sps = Convert.ToString(GrdSTeamFeasb.CurrentRow.Cells[0].Value).Split('/');
            //            TxtEntryNo.Text = Sps[0].Substring(Sps[0].Length - 5, 5); ;
            //            DisplayHeaderTable(Convert.ToString(GrdSTeamFeasb.CurrentRow.Cells[0].Value));
                     
            //            TblCtrlTeamFeasb.SelectedTab = Add;

            //            SW.SWFormButtonStatus(this, "Update");
            //        }
            //        else if (GrdSTeamFeasb.CurrentCell.ColumnIndex == 6)
            //        {
            //           // FrmTeamFeasbility_Activated("", e);
            //            //if (MdlAuto.StrDelete == "0")
            //            //{
            //            //    MessageBox.Show("Delete not allow", CompanyName);
            //            //    return;
            //            //}

            //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //            {
            //                String StrDeleteErrorResult;
            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.DeletePackingStandard(Convert.ToString(GrdSTeamFeasb.CurrentRow.Cells[0].Value), "Delete");
            //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                if (StrDeleteErrorResult == "547")
            //                {
            //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                }
            //                else if (StrDeleteErrorResult == "No Error")
            //                {
            //                    MessageBox.Show("Deleted Successfully", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //                    TxtSEntryNo.Clear();
            //                    FillGrid();
            //                    CodeGen();
            //                }
            //                else
            //                {
            //                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }


        private void FrmTeamFeasbility_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
             //   Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Team Feasibility Commitment", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
            //    Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Team Feasibility Commitment", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSTeamFeasb_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdSTeamFeasb);
        }

        private void GrdSTeamFeasb_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdSTeamFeasb);
        }
        private void FrmTeamFeasbility_FormClosing(object sender, FormClosingEventArgs e)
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
                    con.Close();
                    Environment.Exit(0);
                }
                //e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
                //SW.SWFormButtonStatus(this, "Exit");
                SW.SetFunctionalrights("NPD", "Packing Standard");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                // BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("NPD", "Packing Standard");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtPartNo.Focus();
                   
                   
                    FillGrid();
                    CodeGen();
                  
                    //string photo;
                    //photo = TxtDrawingPath.Text;
                    //pictureBox1.ImageLocation = photo.ToString();
                    ////pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;
                    //string filename = photo;
                    //byte[] ImageByte = System.IO.File.ReadAllBytes(filename);
                    //pictureBox1.ImageLocation = null;
                    pictureBox1.Image = null;
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTeamFeasbility_Load(object sender, EventArgs e)
        {
            try
            {
               

                //SW.SWGridColor(GrdSTeamFeasb);
                SW.SWRowHeaderNoComp(GrdSTeamFeasb);
                SW.SetFunctionalrights("NPD", "Packing Standard");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
               // CodeGen();
                FillGrid();
                TxtLocationCode.Focus();
                CodeGen();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingStandard");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Customer");
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingStandard");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            TxtLocationCode.Focus();
                            return;
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
               if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingStandard");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtPartNo.ReadOnly = true;
                }
                else
                {
                    TxtPartNo.ReadOnly = true;
                }

                lblhelp.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    lblhelp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
              if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingStandard");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingStandard");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtPartNo.ReadOnly = true;
                }
                else
                {
                    TxtPartNo.ReadOnly = true;
                }

                label3.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingStandard");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Location Should be Empty");
                    TxtLocationCode.Focus();
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    label3.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingStandard");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                Callsearch("EntryNo");
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingStandard");
                    FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                Callsearch("EntryNo");
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingStandard");
                    FrmV.Show(this);
                }

                else
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {

                lblSHelp1.Visible = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
        {
            try
            {

                lblSHelp1.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {

                    GrdSTeamFeasb.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string Search = Convert.ToString(TxtSEntryNo.Text);
                    DS = BL.SelectPackingStandard(Search, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSTeamFeasb.Rows.Add();
                            GrdSTeamFeasb[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdSTeamFeasb[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdSTeamFeasb[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                            GrdSTeamFeasb[i + 1, 4] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdSTeamFeasb[i + 1, 5] = DS.Tables[0].Rows[i]["PartName"].ToString();

                        }
                    }
                }
                SW.SWRowHeaderNoComp(GrdSTeamFeasb);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

        private void FrmTeamFeasbility_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

        

        

      
        private void TblCtrlTeamFeasb_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {

                if (TblCtrlTeamFeasb.SelectedTab.Text == "Edit")
                {
                    SW.SetFunctionalrights("NPD", "Packing Standard");
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");

                    pictureBox1.ImageLocation = null;
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {

                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                        pictureBox1.ImageLocation = null;
                    }
                }



            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdSTeamFeasb);
        }

        private void GrdTeamFeasb_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void TxtTargetDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    int keyascii = 0;
            //    keyascii = Convert.ToInt32(e.KeyChar);
            //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            //    {
            //        if (SW.SWDateChar(keyascii) != 0)
            //        {
            //            SW.SWDate(keyascii, TxtTargetDate);
            //            e.Handled = true;
            //        }
            //        else
            //        {
            //            e.Handled = true;
            //        }
            //    }
            //    else
            //    {
            //        e.Handled = false;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingStandard");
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
            label19.Visible = true;
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PackingStandard");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingStandard");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryDate_Leave(object sender, EventArgs e)
        {
            //if (TxtEntryDate.Text != "")
            //{
            //    SW.IsDate(TxtEntryDate.Text);
            //    TxtEntryDate.Clear();
            //    TxtEntryDate.Focus();
            //}
            //else
            //{
            //    MessageBox.Show("Type Invalid Date");
            //}
        }

        private void TxtTargetDate_Leave(object sender, EventArgs e)
        {
           // TxtTargetDate.Text = Convert.ToDateTime((DTP2.Text)).ToString("dd/MM/yyyy");
        }

        private void GrdSTeamFeasb_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdSTeamFeasb);
        }

        private void TxtTargetDate_Validated(object sender, EventArgs e)
        {
            //if (TxtTargetDate.Text.Length == 10)
            //{
            //    if (Convert.ToDateTime(TxtTargetDate.Text) > SW.SWDateNow())
            //    {
            //        MessageBox.Show("Date should not be greater then current date", SW.strCompanyName);
            //        TxtTargetDate.Clear();
            //    }


            //}
        }

        private void label9_Click(object sender, EventArgs e)
        {

        }

        private void GrdSTeamFeasb_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdSTeamFeasb.MouseRow > 0)
                {
                    int CurrentRow = GrdSTeamFeasb.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]) != "" || Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]) != null)
                        {
                            if (GrdSTeamFeasb.ColSel == 6)
                            {
                                SW.SetFunctionalrights("NPD", "Packing Standard");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                TxtPreparedBy.Text = MdlAuto.StrUserName;

                                TblCtrlTeamFeasb.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                GrdSTeamFeasb.Col = 1;
                            }
                            else if (GrdSTeamFeasb.ColSel == 7)
                            {

                                StrAction = "Delete";
                                GrdSTeamFeasb.Col = 1;
                                string SchNo = Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeletePackingStandard(Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]), "Delete");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        //if (StrDeleteErrorResult == "547")
                                        //{
                                        //    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        //}
                                        //else if (StrDeleteErrorResult == "No Error")
                                        //{
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtEntryNo.Clear();
                                            FillGrid();
                                            //GrdSTeamFeasb.Rows.Count = 1;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            //GrdSTeamFeasb.Rows.Count = 2;
                                            //int Row = GrdSTeamFeasb.Row;
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


                                        }
                                        //else
                                        //{
                                        //    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        //}
                                    }

                                    //}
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

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtPartNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtDrawingPath.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtDrawingPath.Text));
                }
            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            if (TxtDrawingPath.Text != "")
            {
                string StrFolderPath = "";
                String Path = Convert.ToString(TxtDrawingPath.Text);
                string item = Convert.ToString(TxtPartNo.Text);
                FileCopy2(Path, item);
                TxtDrawingPath.Text = Convert.ToString(UplodeFile);
                MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
                //StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Images\\Channels.jpg";
                //pictureBox1.ImageLocation = StrFolderPath;

                StrFolderPath = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Image File|*.jpg||*.gif||*.bmp";
                StrFolderPath = TxtDrawingPath.Text;
                pictureBox1.ImageLocation = StrFolderPath;
                pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;

            }
        }

        private void FileCopy2(string filepath, string Item)
        {
            try
            {
            //    if (Convert.ToString(filepath) != "")
            //    {
            //        //string Loc = TxtLocationCode.Text;
            //        //string Part = TxtItemName.Text;
            //        string com = TxtPartNo.Text;
            //        string sp = filepath;
            //        string[] sps;
            //        sps = sp.Split(".".ToCharArray());


            //        string fileName = com + Convert.ToString(Convert.ToString(TxtEntryNo.Text));

            //        string sourcePath = filepath;
            //        string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\PackingStandard";

            //        string sourceFile = System.IO.Path.Combine(sourcePath);
            //        UplodeFile = System.IO.Path.Combine(sourcePath);
            //        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

            //        if (!System.IO.Directory.Exists(targetPath))
            //        {
            //            System.IO.Directory.CreateDirectory(targetPath);
            //        }
            //        UplodeFile = destFile;

            //        string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\PackingStandard\\" + fileName + "." + sps.Last();
            //        string File = Path.GetFileName(ExsitFile);

            //        if (File == fileName + "." + sps.Last())
            //        {
            //            try
            //            {
            //                System.IO.File.Delete(ExsitFile);
            //            }
            //            catch (IOException iox)
            //            {
            //                Console.WriteLine(iox.Message);
            //            }
            //        }
            //        System.IO.File.Copy(sourceFile, destFile, true);
            //    }

                
            //}
           
           
            //catch (System.IO.IOException e)
            //{
            //    Console.WriteLine(e.Message);
            //    return;
            //}
                string sp = TxtDrawingPath.Text;
                string[] sps;
                
                sps = sp.Split(".".ToCharArray());
                string fileName =  TxtEntryNo.Text + TxtPartNo.Text;
                string sourcePath = TxtDrawingPath.Text;
                string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\PackingStandard";

                string sourceFile = System.IO.Path.Combine(sourcePath);
                UplodeFile = System.IO.Path.Combine(sourcePath);
                string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                if (!System.IO.Directory.Exists(targetPath))
                {
                    System.IO.Directory.CreateDirectory(targetPath);
                }
                UplodeFile = destFile;
                string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\PackingStandard\\" + fileName + "." + sps.Last();
                string File = Path.GetFileName(ExsitFile);

                if (File == fileName + "." + sps.Last())
                {
                    try
                    {
                        System.IO.File.Delete(ExsitFile);
                    }
                    catch (IOException iox)
                    {
                        Console.WriteLine(iox.Message);
                    }
                }
                System.IO.File.Copy(sourceFile, destFile, true);
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void TxtDrawingPath_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingStandard");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingStandard");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEntryDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtEntryDate);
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
                MessageBox.Show(ex.Message.ToString());
            }


        }


      

        
    }
}

