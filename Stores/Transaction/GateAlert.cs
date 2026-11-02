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
    public partial class GateAlert : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();


        public GateAlert()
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
           
            Fillgrid1();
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
        private void Fillgrid1()
        {
            //C1.Win.C1FlexGrid.CellStyle cc = this.GridInspecPending.Styles.Add("ColumnColor");
            //cc.BackColor = Color.LightGreen;

            C1.Win.C1FlexGrid.CellStyle cc = this.GridInspecPending.Styles.Add("ColumnColor");
            C1.Win.C1FlexGrid.CellStyle CustomStyle = GridInspecPending.Styles.Add("CustomStyle");
            CustomStyle.ForeColor = Color.Red;

            GridInspecPending.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectInwardAlert("Fill", "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GridInspecPending.Rows.Add();
                    GridInspecPending[i + 1, 1] = DS.Tables[0].Rows[i]["InwardNo"].ToString();
                    GridInspecPending[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["InwardDate"]).ToString("dd/MM/yyyy");
                    GridInspecPending[i + 1, 3] = DS.Tables[0].Rows[i]["VendorCode"].ToString();
                    GridInspecPending[i + 1, 4] = DS.Tables[0].Rows[i]["VendorName"].ToString();
                    GridInspecPending[i + 1, 5] = DS.Tables[0].Rows[i]["Pendingdays"].ToString();
                  
                }
                SW.SWRowHeaderNocomp(GridInspecPending);
            }
        }
        private void Fillgrid()
        {
            //C1.Win.C1FlexGrid.CellStyle cc = this.GrdCaliEntryAlert.Styles.Add("ColumnColor");
            //cc.BackColor = Color.LightGreen;
            //GrdCaliEntryAlert.Rows.Count = 1;

            //C1.Win.C1FlexGrid.CellStyle CustomStyle = GrdCaliEntryAlert.Styles.Add("CustomStyle");
            //CustomStyle.ForeColor = Color.Red;
             
            
            
            //DataSet DS = new DataSet();
            //DS = BL.SelectCaliEntryAlert("Fill", "", "");
            //int row = DS.Tables[0].Rows.Count;
            //if (row > 0)
            //{
            //    for (int i = 0; i < row; i++)
            //    {
            //        GrdCaliEntryAlert.Rows.Add();
            //        GrdCaliEntryAlert[i + 1, 1] = DS.Tables[0].Rows[i]["Type"].ToString();
            //        GrdCaliEntryAlert[i + 1, 2] = DS.Tables[0].Rows[i]["Code"].ToString();
            //        GrdCaliEntryAlert[i + 1, 3] = DS.Tables[0].Rows[i]["Name"].ToString();
            //        GrdCaliEntryAlert[i + 1, 4] = Convert.ToDateTime( DS.Tables[0].Rows[i]["DueDate"]).ToString("dd/MM/yyyy");
            //        GrdCaliEntryAlert[i + 1, 5] = DS.Tables[0].Rows[i]["DiffDate"].ToString();

            //        if (Convert.ToDouble(DS.Tables[0].Rows[i]["DiffDate"].ToString()) < 0)
            //        {
            //            GrdCaliEntryAlert.Rows[i + 1].StyleNew.BackColor = Color.SteelBlue;
            //            GrdCaliEntryAlert.Rows[i + 1].StyleNew.ForeColor = Color.WhiteSmoke;
            //        }
               
            //    }
            //    SW.SWRowHeaderNocomp(GrdCaliEntryAlert);
            //}
        }
    }

}
