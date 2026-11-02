using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmGSTPopUp : Form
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

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();  

        public FrmGSTPopUp()
        {
            InitializeComponent();
        }

        private void FrmGSTPopUp_Load(object sender, EventArgs e)
        {
            this.CenterToScreen();
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "State":
                    SW.SWComSearch("select distinct StateCode,StateName from Tbl_State ", "State", "StateCode", "StateName", this, "", "State Code", "State Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "TState":
                    SW.SWComSearch("select distinct StateCode,StateName from Tbl_State where StateName <>'" + txtfstate.Text + "'", "TState", "StateCode", "StateName", this, "", "State Code", "State Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }

        private void cmbtax_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbtax.Text == "Same State")
            {
                LblState.Visible = true;
                txtfstate.Visible = true;
                txtfstate.Text = "";
            }
            else
            {
                LblState.Visible = false;
                txtfstate.Text = "";
            }
            if (cmbtax.Text == "Other State" || cmbtax.Text == "Union Territory")
            {
                Lblfstate.Visible = true;
                txtfstate.Visible = true;
                lbltstate.Visible = true;
                txttstate.Visible = true;
                txtfstate.Text = "";
                txttstate.Text = "";
            }
            else
            {
                lbltstate.Visible = false;
                txttstate.Visible = false;
                Lblfstate.Visible = false;
                LblState.Visible = true;
                txtfstate.Visible = true;
                txtfstate.Text = "";
                txttstate.Text = "";
            }
            
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "State":
                    if (cmbtax.Text == "Same State")
                    {
                        txtfstate.Text = FrmView.ListSubVar;
                    }
                    else
                    {
                        txtfstate.Text = FrmView.ListSubVar;
                    }
                    break;
                case "TState":
                    txttstate.Text = FrmView.ListSubVar;
                    break;
            }
        }

        private void txtstate_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("State");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Popup");
            FrmV.ShowDialog(this);
        }

        private void txttstate_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("TState");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Popup");
            FrmV.ShowDialog(this);
        }

        private void txtfstate_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("State");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Popup");
            FrmV.ShowDialog(this);

        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
          
           
            
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            if (cmbtax.Text == "Same State")
            {
                MdlAuto.LState = txtfstate.Text;
                MdlAuto.VState = txtfstate.Text;
            }
            else
            {
                MdlAuto.LState = txtfstate.Text;
                MdlAuto.VState = txttstate.Text;
            }
            SW.SWCntrlsClear(this);
            this.Close();
        }

        private void pictureBox2_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Do you Want to Close?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                this.Close();
            }
        }

        private void txtfstate_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("State");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Popup");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void txtfstate_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("State");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Popup");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void txttstate_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("TState");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Popup");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void txttstate_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("TState");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Popup");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        private void txtfstate_Enter(object sender, EventArgs e)
        {
            Lblhelpstate.Visible = true;
        }

        private void txtfstate_Leave(object sender, EventArgs e)
        {
            Lblhelpstate.Visible = false;
        }

        private void txttstate_Enter(object sender, EventArgs e)
        {
            Lbltohelp.Visible = true;
        }

        private void txttstate_Leave(object sender, EventArgs e)
        {
            Lbltohelp.Visible = false;
        }
      

    }
}
