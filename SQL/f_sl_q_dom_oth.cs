using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

using System.Data;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_sl_q_dom_oth
    {
        public static SqlDataReader get_Quo_S_OT(int iFlag)
        {
            //=====
            string sqlText = null;

            switch(iFlag)
            {
                case 0:
                    sqlText = "SELECT * FROM F_SL_Q_DOM_OTH";
                    break;
                case 1:
                    sqlText = "SELECT * FROM F_SL_Q_DOM_OTH WHERE DISP_CHK = 'Y'";
                    break;
                default:
                    sqlText = "SELECT * FROM F_SL_Q_DOM_OTH";
                    break;
            }

            
            
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            
            return dr;
        }

    }
}
