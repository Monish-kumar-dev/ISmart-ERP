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
    public partial class FrmActualPrograms : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        DataTable dtnew = new DataTable();
        public FrmActualPrograms(DataTable dt)
        {
            dtnew = dt.Copy();
            InitializeComponent();
        }

        private void FrmActualPrograms_Load(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            FlxActual.DataSource = null;
            FlxActual.DataSource = dtnew;
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            this.Close();
        }
    }
}
