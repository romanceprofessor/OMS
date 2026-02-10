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
    class f_co_member
    {
        public static SqlDataReader Get_Member(string num)
        {
            string sqlText = null;
            sqlText = "SELECT " +

                " u.user_Kname AS gg_Member, " +
                " d.dept_name AS gg_Team, " +
                " u.user_id AS gg_ID ," +
                " u.email AS gg_Email " +
                " FROM " +
                     "f_co_user u " +
                " LEFT JOIN " +
                     "f_co_dept d ON u.dept_id = d.dept_id " +
                " LEFT JOIN " +
                     "f_co_position n ON u.position_id = n.position_id " +
                " WHERE " +
                // "u.stop_user = 'N' AND" +
                     " u.dept_id NOT IN('99','71','61') " + // 조회 되지 말아야될 부서 
                     "AND u.user_id NOT IN('9005','9001','9004','SA','SWJ1','AIR')  " +  // 조회되지 말아야할 계정 (특수상황)
                     "AND u.stop_user = 'N'" +
                " ORDER BY " +
                " CASE WHEN d.dept_name = '임원' THEN 0 ELSE 10 END, " +
                " CASE WHEN d.dept_name = '영업팀' THEN 1 ELSE 10 END, " +
                " CASE WHEN d.dept_name = '관리팀' THEN 2 ELSE 10 END, " +
                " CASE WHEN d.dept_name = '해외영업팀' THEN 3 ELSE 10 END, " +
                " CASE WHEN d.dept_name = '해운수출팀' THEN 4 ELSE 10 END, " +
                " CASE WHEN d.dept_name = '해운수입팀' THEN 5 ELSE 10 END, " +
                " CASE WHEN d.dept_name = '항공팀' THEN 6 ELSE 10 END, " +
                " CASE WHEN d.dept_name = '전산팀' THEN 7 ELSE 10 END, " +
                " CASE WHEN d.dept_name = '통관팀' THEN 8 ELSE 10 END, " +
                " CASE WHEN d.dept_name = '대리점' THEN 9 ELSE 10 END, " +
                "d.dept_name  ASC," +
                " u.position_id ASC";


            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            return dr;

        }

        public static SqlDataReader Get_Gonggi(string sStartDate, string sEndDate, string sdeft)
        {

            string sqlText = null;
            sqlText = "select top 100 * FROM f_co_noti WHERE (sDate >= '" + sStartDate + "' and sDate <= '" + sEndDate + "') and sType='G' and sDelete !='1' and soffcnt LiKE '%" + sdeft + "%' order by sDate desc";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
        public static SqlDataReader Get_Gonggi(string sCode)
        {

            string sqlText = null;
            sqlText = "select top 100 * FROM f_co_noti WHERE sNotiCode = '" + sCode + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
        public static SqlDataReader Get_USER(string sCode)
        {

            string sqlText = null;
            sqlText = "select soffcnt FROM f_co_noti WHERE sNotiCode = '" + sCode + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
