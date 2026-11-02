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
    public partial class GateInwardExpiryDaysAlert : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();


        public GateInwardExpiryDaysAlert()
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
                SW.SetFunctionalrights("Quality", "Instrument");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
    //    private void Fillgrid()
    //    {
    //        //GrdCaliEntryAlert.Rows.Count = 1;
    //        DataSet DS = new DataSet();
    //        DS = BL.SelectGateInwardExpiryDaysAlert("Fill", "");
    //        int row = DS.Tables[0].Rows.Count;
    //        if (row > 0)
    //        {
    //            for (int i = 0; i < row; i++)
    //            {
    //                GrdCaliEntryAlert.Rows.Add();
    //                GrdCaliEntryAlert[i + 1, 1] = DS.Tables[0].Rows[i]["Type"].ToString();
    //                GrdCaliEntryAlert[i + 1, 2] = DS.Tables[0].Rows[i]["GrnNo"].ToString();
    //                GrdCaliEntryAlert[i + 1, 3] = DS.Tables[0].Rows[i]["GrnDate"].ToString();
    //                GrdCaliEntryAlert[i + 1, 4] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
    //                GrdCaliEntryAlert[i + 1, 5] = DS.Tables[0].Rows[i]["ExpiryDays"].ToString();
    //                GrdCaliEntryAlert[i + 1, 6] = DS.Tables[0].Rows[i]["ExpiryDate"].ToString();

    //            }
    //            SW.SWRowHeaderNocomp(GrdCaliEntryAlert);
    //            // GrdCaliEntryAlert.Cols[5].Style = Color.Blue;

    //            GrdCaliEntryAlert.Cols[6].StyleNew.BackColor = Color.Red;
    //        }
    //    }
   
    ////private void Fillgrid()
    ////{
    ////GrdCaliEntryAlert.Rows.Count = 1;  // Reset the grid row count
    ////DataSet DS = new DataSet();
    ////DS = BL.SelectGateInwardExpiryDaysAlert("Fill", "");  // Fetch data from the dataset
    ////int row = DS.Tables[0].Rows.Count;

    ////if (row > 0)
    ////{
    ////    for (int i = 0; i < row; i++)
    ////    {
    ////        GrdCaliEntryAlert.Rows.Add();
    ////        GrdCaliEntryAlert[i + 1, 1] = DS.Tables[0].Rows[i]["Type"].ToString();
    ////        GrdCaliEntryAlert[i + 1, 2] = DS.Tables[0].Rows[i]["GrnNo"].ToString();
    ////        GrdCaliEntryAlert[i + 1, 3] = DS.Tables[0].Rows[i]["GrnDate"].ToString();
    ////        GrdCaliEntryAlert[i + 1, 4] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
    ////        GrdCaliEntryAlert[i + 1, 5] = DS.Tables[0].Rows[i]["ExpiryDays"].ToString();
    ////        GrdCaliEntryAlert[i + 1, 6] = DS.Tables[0].Rows[i]["ExpiryDate"].ToString();

    ////        // Parse the ExpiryDate from the dataset
    ////        DateTime expiryDate;
    ////        if (DateTime.TryParse(DS.Tables[0].Rows[i]["ExpiryDate"].ToString(), out expiryDate))
    ////        {
    ////            // Compare ExpiryDate with today's date
    ////            if (expiryDate < DateTime.Now)  // If ExpiryDate is in the past
    ////            {
    ////                // Set background color to red
    ////                GrdCaliEntryAlert.Rows[i + 1].StyleNew.BackColor = Color.Red;
    ////            }
    ////            else
    ////            {
    ////                // Set background color to green if ExpiryDate is today or in the future
    ////                GrdCaliEntryAlert.Rows[i + 1].StyleNew.BackColor = Color.Green;
    ////            }
    ////        }
    ////    }

    ////    SW.SWRowHeaderNocomp(GrdCaliEntryAlert);  // Apply other styling
    ////}


    ////    }
        private void Fillgrid()
        {
            DataSet DS = new DataSet();
            DS = BL.SelectGateInwardExpiryDaysAlert("Fill", "");
            int row = DS.Tables[0].Rows.Count;

            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdCaliEntryAlert.Rows.Add();
                   // GrdCaliEntryAlert[i + 1, 1] = DS.Tables[0].Rows[i]["Type"].ToString();
                    GrdCaliEntryAlert[i + 1, 1] = DS.Tables[0].Rows[i]["GrnNo"].ToString();
                    GrdCaliEntryAlert[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy"); // Format GrnDate
                    GrdCaliEntryAlert[i + 1, 3] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdCaliEntryAlert[i + 1, 4] = DS.Tables[0].Rows[i]["ItemName"].ToString();
                    GrdCaliEntryAlert[i + 1, 5] = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();
                    GrdCaliEntryAlert[i + 1, 6] = DS.Tables[0].Rows[i]["PendingQty"].ToString();
                    GrdCaliEntryAlert[i + 1, 7] = DS.Tables[0].Rows[i]["Uom"].ToString();
                    GrdCaliEntryAlert[i + 1, 8] = Convert.ToDateTime(DS.Tables[0].Rows[i]["ExpiryDate"]).ToString("dd/MM/yyyy"); // Format ExpiryDate
                    GrdCaliEntryAlert[i + 1, 9] = DS.Tables[0].Rows[i]["Duedays"].ToString();

                    //// Calculate expiry date based on GrnDate and ExpiryDays
                    //DateTime grnDate = Convert.ToDateTime(DS.Tables[0].Rows[i]["GrnDate"]);
                    //int expiryDays = Convert.ToInt32(DS.Tables[0].Rows[i]["ExpiryDays"]);
                    //DateTime expiryDate = grnDate.AddDays(expiryDays);

                    //GrdCaliEntryAlert[i + 1, 7] = expiryDate.ToString("dd/MM/yyyy"); // Format ExpiryDate

                    //// Check if expiry date is before today
                    //if (expiryDate < DateTime.Today)
                    //{
                    //    GrdCaliEntryAlert.Cols[7].StyleNew.BackColor = Color.Red; // Set background to red
                    //}
                    //else
                    //{
                    //    GrdCaliEntryAlert.Cols[7].StyleNew.BackColor = Color.White; // Set to white if not expired
                    //}
                }
                SW.SWRowHeaderNocomp(GrdCaliEntryAlert);
            }
        }

    }

}
