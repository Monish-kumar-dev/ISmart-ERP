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
    public partial class FrmClientMaster : Form
    {
        SWOTCommon SW = new SWOTCommon();
        String StrAction;
        Blayer BL = new Blayer();
        DataTable DtData = new DataTable();
        public FrmClientMaster()
        {
            InitializeComponent();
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

                if (TxtClientCode.Text == "")
                {
                    MessageBox.Show("Client Code Should Not be empty", SW.strCompanyName, MessageBoxButtons.OK);
                    TxtClientCode.Focus();
                    return;
                }
                
                if(TxtClientName.Text == "")
                {
                    MessageBox.Show("Client Name Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK);
                    TxtClientName.Focus();
                    return;
                       
               }

                if (TxtNoOfUsers.Text == "")
                {
                    MessageBox.Show("No Of Users Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK);
                    TxtClientName.Focus();
                    return;
                }
                       
                

                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);

                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {

                    FlagType = "Insert";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Delete")
                {
                    FlagType = "Delete";
                    InsertTable(FlagType);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void InsertTable(String FlagType)
        {
            
            DataTable DtData = new DataTable();
            DtData.Rows.Clear();
            DtData = BL.ClientMaster(TxtClientCode.Text,TxtClientName.Text,TxtAdd.Text,TxtAdd1.Text,TxtPinCode.Text,TxtMobileNo.Text,TxtMail.Text,TxtCity.Text,TxtState.Text,
                TxtCountry.Text, TxtFax.Text, TxtGst.Text, TxtNoOfUsers.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),FlagType);

            MessageBox.Show("" + DtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

            
            BtnSubmit.Text = "&Submit";
            
            //DtData.Rows.Clear();
            SW.SWCntrlsClear(this);
            SW.SetFunctionalrights("Admin", "Client Master");
            FlxClientMaster.Rows.Count = 1;
            FlxClientMaster.Rows.Count = 2;
            FillGrid();
       
        }
        private void FillGrid()
        {
            FlxClientMaster.Rows.Count = 1;
            int Selectedrow = FlxClientMaster.Row;
            DataTable dt1 = new DataTable();
            dt1 = BL.ClientMaster("", "", "Fill");

            if (dt1.Rows.Count > 0)
            {
                for (int i = 0; i < dt1.Rows.Count; i++)
                {
                    FlxClientMaster.Rows.Add();
                    FlxClientMaster[i + 1, 1] = dt1.Rows[i]["ClientCode"].ToString();
                    FlxClientMaster[i + 1, 2] = dt1.Rows[i]["ClientName"].ToString();
                   
                }
                SW.SWRowHeaderNocomp(FlxClientMaster);
            }
        }

        private void FrmClientMaster_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Admin", "Client Master");
            FillGrid();
        }

        private void FlxClientMaster_MouseClick(object sender, MouseEventArgs e)
        {
            //int selectedRow = FlxClientMaster.Row;
            int CurrentRow = FlxClientMaster.Row;

            // if (Convert.ToString(FlxClientMaster[CurrentRow, 1]) != "")
            //{
             int Selectedrow = FlxClientMaster.Row;
                if (FlxClientMaster.MouseRow > 0)
                {
                    if (Convert.ToString(FlxClientMaster[Selectedrow, 1]) != "")
                    {
                        if (FlxClientMaster.ColSel == 3)
                        {
                            SW.SetFunctionalrights("Admin", "Client Master");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                           // FlxClientMaster.Rows.Count = 1;
                            DataTable dt1 = new DataTable();
                            dt1 = BL.ClientMaster(Convert.ToString(FlxClientMaster[Selectedrow, 1]), "", "Update1");
                            if (dt1.Rows.Count > 0)
                            {
                                TxtClientCode.Text = dt1.Rows[0]["ClientCode"].ToString();
                                TxtClientName.Text = dt1.Rows[0]["ClientName"].ToString();
                                TxtAdd.Text = dt1.Rows[0]["Address"].ToString();
                                TxtAdd1.Text = dt1.Rows[0]["Address1"].ToString();
                                TxtCity.Text = dt1.Rows[0]["City"].ToString();
                                TxtState.Text = dt1.Rows[0]["State"].ToString();
                                TxtCountry.Text = dt1.Rows[0]["Country"].ToString();
                                TxtPinCode.Text = dt1.Rows[0]["PinCode"].ToString();
                                TxtMobileNo.Text = dt1.Rows[0]["MobileNo"].ToString();
                                TxtMail.Text = dt1.Rows[0]["Email"].ToString();
                                TxtFax.Text = dt1.Rows[0]["Fax"].ToString();
                                TxtGst.Text = dt1.Rows[0]["Gst"].ToString();
                                TxtNoOfUsers.Text = dt1.Rows[0]["NoOfUsers"].ToString();
                                for (int i = 0; i < dt1.Rows.Count; i++)
                                {
                                    FlxClientMaster.Rows.Add();
                                    FlxClientMaster[i + 1, 1] = dt1.Rows[i]["ClientCode"].ToString();
                                    FlxClientMaster[i + 1, 2] = dt1.Rows[i]["ClientName"].ToString();
                                }
                            }
                        }



                        else if (FlxClientMaster.ColSel == 4)
                        {
                            SW.SetFunctionalrights("Admin", "Client Master");
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.ClientMaster(Convert.ToString(FlxClientMaster[Selectedrow, 1]), "", "Delete");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                FlxClientMaster.Col = 1;

                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }

                            }
                        }
                 FillGrid();
                 FlxClientMaster.Col = 1;
             }
        }
    }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                FillGrid();
                
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Admin", "Client Master");
                FlxClientMaster.Rows.Count = 1;
                FlxClientMaster.Rows.Count = 2;
                BtnSubmit.Text = "&Submit";

            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtClientCode_Validated(object sender, EventArgs e)
        {
        }

        private void TxtClientName_Validated(object sender, EventArgs e)
        {
            
        }
 
 }
    }
