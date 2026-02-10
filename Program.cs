using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;

using F_LOGIS_CODE.CommonA;

namespace OMS
{
    static class Program
    {
        /// <summary>
        /// The main entry point for the application.
        /// </summary>
        [STAThread]
        static void Main(string[] sArg_1)
        {
            //=====
            if (sArg_1.Length == 0)
            {
                //=====
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new frmMain());
            }
            else
            {
                //=====
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);

                if (sArg_1[0].Length > 8)
                {
                    //=====
                    Common.comVarTEL_Call_No = sArg_1[0].ToString();
                    Application.Run(new Form.frmTelCall());
                }
            }

        }
    }
}
