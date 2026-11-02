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
    public partial class SubConDCValidityDateExpiredDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        public SubConDCValidityDateExpiredDetails()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void SubConDCValidityDateExpiredDetails_Load(object sender, EventArgs e)
        {
            Fillgrid();
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            this.Hide();
        }

        private void SubConDCValidityDateExpiredDetails_KeyPress(object sender, KeyPressEventArgs e)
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

        private void SubConDCValidityDateExpiredDetails_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Task", "TaskEntry");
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
            FlxTaskEntryAlert.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectTaskEntryAlert("Fill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxTaskEntryAlert.Rows.Add();
                    FlxTaskEntryAlert[i + 1, 2] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    FlxTaskEntryAlert[i + 1, 3] = DS.Tables[0].Rows[i]["AssignDate"].ToString();
                    FlxTaskEntryAlert[i + 1, 4] = DS.Tables[0].Rows[i]["TargetDate"].ToString();
                    FlxTaskEntryAlert[i + 1, 5] = DS.Tables[0].Rows[i]["FinishedDate"].ToString();
                    FlxTaskEntryAlert[i + 1, 6] = DS.Tables[0].Rows[i]["WorkPriority"].ToString();
                    FlxTaskEntryAlert[i + 1, 7] = DS.Tables[0].Rows[i]["WorkStatus"].ToString();
                    FlxTaskEntryAlert[i + 1, 8] = DS.Tables[0].Rows[i]["DueDays"].ToString();
                    FlxTaskEntryAlert[i + 1, 9] = DS.Tables[0].Rows[i]["Remarks"].ToString();
                    FlxTaskEntryAlert[i + 1, 10] = DS.Tables[0].Rows[i]["EmpCode"].ToString();
                    FlxTaskEntryAlert[i + 1, 11] = DS.Tables[0].Rows[i]["Department"].ToString();
                   
                    FlxTaskEntryAlert[i + 1, 12] = DS.Tables[0].Rows[i]["CheckClose"].ToString();                

                }
                SW.SWRowHeaderNocomp(FlxTaskEntryAlert);
            }
        }

        private void FlxTaskEntryAlert_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlxTaskEntryAlert.Row;
            if (selectedRow >= 1)
            {
                //String Type = "";
                if (e.KeyCode == Keys.Enter)
                {
                    //Type = Convert.ToString(FlxTaskEntryAlert[selectedRow, 7]);

                    String EntryNo = Convert.ToString(FlxTaskEntryAlert[selectedRow, 2]);


                    TaskEntry TaskEntry = new TaskEntry(EntryNo);
                    TaskEntry.Dock = DockStyle.None;
                    TaskEntry.Location = new Point(1, 0);
                    TaskEntry.StartPosition = FormStartPosition.CenterParent;
                    TaskEntry.Show();
                    TaskEntry.call();
                    TaskEntry.BringToFront();
                    //DisplaySCPODetails();
                    //this.Close();

                }
            }
        }




    }
}
