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
    public partial class Form1 : Form
    {
        Blayer BL = new Blayer();
        BusinessRule BR = new BusinessRule();
        SWOTCommon SW = new SWOTCommon();

        public Form1()
        {
            InitializeComponent();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            txtEncript.Text = BR.EncryptData("SWOTMAYA", txtWord.Text);
        }

        private void BtnDecrypt_Click(object sender, EventArgs e)
        {
            txtEncript.Text = BR.DecryptData("SWOTMAYA", txtWord.Text);
        }
    }
}
