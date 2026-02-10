using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Data.SqlClient;
using System.Data;
using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_co_performance

    {
        public static SqlDataReader Get_USER(string sYear,string sDept,string sMonth, string sDept2)
        {
            string subsql;
            if (sDept == "")
            {
                subsql = "";
            }
            else if (sDept == "30")
            {
                subsql = "AND u.dept_id ='" + sDept + "' AND SUBSTRING(p.per_date, 5, 2) = '" + sMonth + "'AND u.dept_id2 ='" + sDept2 + "'";
            }
            else{
                subsql = "AND u.dept_id ='" + sDept + "' AND SUBSTRING(p.per_date, 5, 2) = '" + sMonth + "' ";
            }
            string sqlText = null;
            sqlText = "SELECT " +
                "u.user_id AS pm_code, " +
                "u.user_Kname AS pm_name, " +
                "d.dept_name AS pm_team, " +
                "COUNT(CASE WHEN SUBSTRING(p.per_date, 5, 2) = '01' THEN 1 END) AS month_1,  " +
                "COUNT(CASE WHEN SUBSTRING(p.per_date, 5, 2) = '02' THEN 1 END) AS month_2, " +
                "COUNT(CASE WHEN SUBSTRING(p.per_date, 5, 2) = '03' THEN 1 END) AS month_3, " +
                "COUNT(CASE WHEN SUBSTRING(p.per_date, 5, 2) = '04' THEN 1 END) AS month_4, " +
                "COUNT(CASE WHEN SUBSTRING(p.per_date, 5, 2) = '05' THEN 1 END) AS month_5, " +
                "COUNT(CASE WHEN SUBSTRING(p.per_date, 5, 2) = '06' THEN 1 END) AS month_6, " +
                "COUNT(CASE WHEN SUBSTRING(p.per_date, 5, 2) = '07' THEN 1 END) AS month_7, " +
                "COUNT(CASE WHEN SUBSTRING(p.per_date, 5, 2) = '08' THEN 1 END) AS month_8, " +
                "COUNT(CASE WHEN SUBSTRING(p.per_date, 5, 2) = '09' THEN 1 END) AS month_9, " +
                "COUNT(CASE WHEN SUBSTRING(p.per_date, 5, 2) = '10' THEN 1 END) AS month_10, " +
                "COUNT(CASE WHEN SUBSTRING(p.per_date, 5, 2) = '11' THEN 1 END) AS month_11, " +
                "COUNT(CASE WHEN SUBSTRING(p.per_date, 5, 2) = '12' THEN 1 END) AS month_12, " +
                "COUNT(CASE WHEN SUBSTRING(p.per_date, 1, 4) = '"+sYear +"' THEN 1 END) AS pm_tt," +
                "n.position_name AS psname "+
            "FROM " +
                "f_co_user u " +
            "INNER JOIN " +
                "v_per_sum p ON u.user_Kname = p.cs_name AND SUBSTRING(p.per_date, 1, 4) = '" + sYear + "'  " +  // 연도만 필터링
            "LEFT JOIN " +
                "f_co_dept d ON u.dept_id = d.dept_id " +
            "LEFT JOIN " +
                "f_co_position n ON u.position_id = n.position_id " +
            "WHERE " +
                // "u.stop_user = 'N' AND" +
                " u.dept_id NOT IN('99','56','01','71','60', '61') " + // 조회 되지 말아야될 부서 
                "AND u.user_id NOT IN('9005','9001','9004','SA','SMS','SWJ1') " +  // 조회되지 말아야할 계정 (특수상황)
                subsql+
            "GROUP BY " +
                "u.user_id, u.user_Kname, d.dept_name,u.position_id, n.position_name "+
            "ORDER BY " +
                "u.position_id ASC";


            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            return dr;

        }


    }
}
