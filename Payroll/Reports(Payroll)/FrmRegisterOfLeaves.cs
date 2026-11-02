using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmRegisterOfLeaves : Form
    {
        public FrmRegisterOfLeaves()
        {
            InitializeComponent();
        }

        private void FrmRegisterOfLeaves_Load(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
           // c1FlexGrid1.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Rows[0].Height = 50;


        }
    }
}
