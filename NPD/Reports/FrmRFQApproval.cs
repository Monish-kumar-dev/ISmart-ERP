using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmRFQApproval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;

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

        public FrmRFQApproval()
        {
            InitializeComponent();
        }

        private void FrmRFQApproval_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWFormColor(this);
            SW.SetFunctionalrights("NPD", "RFQ Approval");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            LoadRFQ();
        }

        private void LoadRFQ()
        {
            try
            {
                DataTable dt = new DataTable();

                dt = BL.SelReqQuot("", "LoadDetails", "", "");

                if (dt.Rows.Count > 0)
                {
                    GrdRfqAp.DataSource = dt;
                    SW.SWRowHeaderNocomp(GrdRfqAp);
                }
                else
                {
                    GrdRfqAp.DataSource = null;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                LoadRFQ();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRfqAp_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdRfqAp.MouseRow > 0)
                {
                    int selectedRow = GrdRfqAp.Row;
                    if (selectedRow >= 1)
                    {
                        if (GrdRfqAp.ColSel == 5)
                        {
                            String ReqNo = Convert.ToString(GrdRfqAp[selectedRow, 1]);
                            String ReqDate = Convert.ToString(GrdRfqAp[selectedRow, 2]);

                            FrmReqForQuot ReqForQuot = new FrmReqForQuot(ReqNo);
                            ReqForQuot.Dock = DockStyle.None;
                            ReqForQuot.WindowState = FormWindowState.Maximized;
                            ReqForQuot.Show();
                            ReqForQuot.call();
                            ReqForQuot.BringToFront();
                            LoadRFQ();
                            this.Close();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}