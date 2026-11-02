using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class EnquiryPendingAlert : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();


        public EnquiryPendingAlert()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            this.Hide();
        }

        private void CaliEntryAlert_Load(object sender, EventArgs e)
        {
            Fillgrid();
        }

        private void CaliEntryAlert_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CaliEntryAlert_FormClosing(object sender, FormClosingEventArgs e)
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
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SetFunctionalrights("Marketing", "Enquiry Pending Alert");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void Fillgrid()
        {
            String EmployeeCode = "";
            String EmployeeName = "";

            GrdCaliEntryAlert.Rows.Count = 1;
            DataSet DS = new DataSet();
            if (SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SWOT" || SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SWOT1" || SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "ADMIN")
            {
                EmployeeName = SWOT_MFG.MdlAuto.StrUserName;
            }
            else
            {
                EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);

                EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_employeemaster", "EmployeeCode", EmployeeCode);
            }
            DS = BL.SelectRiskAlert("SelectAltert", EmployeeName, "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdCaliEntryAlert.Rows.Add();
                    GrdCaliEntryAlert[i + 1, 1] = DS.Tables[0].Rows[i]["EnquiryNo"].ToString();
                    GrdCaliEntryAlert[i + 1, 2] = DS.Tables[0].Rows[i]["EnquiryDate"].ToString();
                    GrdCaliEntryAlert[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                    GrdCaliEntryAlert[i + 1, 4] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                    GrdCaliEntryAlert[i + 1, 5] = DS.Tables[0].Rows[i]["DueDate"].ToString();
                    //GrdCaliEntryAlert[i + 1, 6] = DS.Tables[0].Rows[i]["Quantity"].ToString();
                   
                }
                SW.SWRowHeaderNocomp(GrdCaliEntryAlert);
               // GrdCaliEntryAlert.Cols[5].Style = Color.Blue;
            }
        }
    }

}
