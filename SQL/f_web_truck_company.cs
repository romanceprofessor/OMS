using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_web_truck_company
    {
        public static SqlDataReader get_Web_Truck_Company()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_WEB_TRUCK_COMPANY WHERE COMPANY_ID <> 'FORMAN' ORDER BY COMPANY_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
