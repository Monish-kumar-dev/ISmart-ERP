using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;

namespace SWOT_MFG
{
    static class Program
    {
        /// <summary>
        /// The main entry point for the application.
        /// </summary>
        [STAThread]
        static void Main()
        {
        //RetyrnToCheck:
        //    if (System.Net.NetworkInformation.NetworkInterface.GetIsNetworkAvailable())
        //    {
            
               Application.EnableVisualStyles();
               Application.SetCompatibleTextRenderingDefault(false);
               ErpAppearance.Install();
               Application.Run(new FrmLoginNew());
               // Application.Run(new FrmProductCost());

            //}
            //else
            //{
            //    goto RetyrnToCheck;
            //}
        }
    }
}
