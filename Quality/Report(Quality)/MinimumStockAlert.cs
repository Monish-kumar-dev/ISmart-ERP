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
    public partial class MinimumStockAlert : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();


        public MinimumStockAlert()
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
        private void Fillgrid()
        {
            GrdCaliEntryAlert.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectMinimumStkAlert("Fill", "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdCaliEntryAlert.Rows.Add();
                    GrdCaliEntryAlert[i + 1, 1] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdCaliEntryAlert[i + 1, 2] = DS.Tables[0].Rows[i]["ItemName"].ToString();
                    GrdCaliEntryAlert[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerpartNo"].ToString();
                    GrdCaliEntryAlert[i + 1, 4] = DS.Tables[0].Rows[i]["MinStockQty"].ToString();
                    GrdCaliEntryAlert[i + 1, 5] = DS.Tables[0].Rows[i]["ReLevelQty"].ToString();
                    GrdCaliEntryAlert[i + 1, 6] = DS.Tables[0].Rows[i]["Quantity"].ToString();
                   
                }
                SW.SWRowHeaderNocomp(GrdCaliEntryAlert);
               // GrdCaliEntryAlert.Cols[5].Style = Color.Blue;

                GrdCaliEntryAlert.Cols[5].StyleNew.BackColor = Color.Red;
            }
        }
    }

}
