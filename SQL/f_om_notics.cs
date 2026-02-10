
using F_LOGIS_CODE.CommonA;
using System;
using System.Data;
using System.Data.SqlClient;

namespace OMS.SQL
{
    class f_om_notics
    {
        public static string get_Notics(string sArg_Type, string sArg_Content)
        {
            //=====
            string sqlText, sReturn_Result;

            //=====
            sqlText = "SELECT * FROM F_OM_NOTICS WHERE S_TYPE = " + "'" + sArg_Type + "'" + " AND " + "S_CONTENT = " + "'" + sArg_Content + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            if (dr.HasRows)
                sReturn_Result = "EXIST";
            else
                sReturn_Result = "NOT";

            return sReturn_Result;
        }


        public static SqlDataReader get_Notics_Group(string sArg_Type, string sArg_YN, string sArg_Date)
        {
            //=====
            string sqlText;
            string sBasic_Date;

            //=====
            sBasic_Date = sArg_Date.Substring(2);

            //=====
            if (sArg_YN == "N")
                sqlText = "SELECT R_ID, COUNT(*) FROM F_OM_NOTICS WHERE S_TYPE = " + "'" + sArg_Type + "'" + " AND " + "NOTICS_CHECK <> 'Y' AND SUBSTRING(S_CONTENT, 4, 4) = " + "'" + sBasic_Date + "'" + " GROUP BY R_ID ";
            else
                sqlText = "SELECT R_ID, COUNT(*) FROM F_OM_NOTICS WHERE S_TYPE = " + "'" + sArg_Type + "'" + " AND " + "NOTICS_CHECK = 'Y' AND SUBSTRING(S_CONTENT, 4, 4) = " + "'" + sBasic_Date + "'" + " GROUP BY R_ID ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }


        public static string save_Notics(string sArg_Type, string sArg_Content, string sArg_S_ID, string sArg_R_ID, string sArg_Remark, string sArg_Check)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_NOTICS ( S_TYPE, S_CONTENT, S_ID, R_ID, NOTICS_CHECK, REMARK ) VALUES ( " +
                        "'" + sArg_Type + "'" + " , " +
                        "'" + sArg_Content + "'" + " , " +
                        "'" + sArg_S_ID + "'" + " , " +
                        "'" + sArg_R_ID + "'" + " , " +
                        "'" + sArg_Check + "'" + " , " +
                        "'" + sArg_Remark + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string delete_Notics(string sArg_Type, string sArg_Content)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "DELETE FROM F_OM_NOTICS WHERE " +
                        "S_TYPE    = " + "'" + sArg_Type + "'" + " AND " +
                        "S_CONTENT = " + "'" + sArg_Content + "'"; 

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }


        public static SqlDataReader get_CleanPost()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT TOP 1 * FROM f_co_cleanpost ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }



        public static string update_CleanPost(string sArg_month ,
                                              string sArg_day1, string sArg_day2, string sArg_day3, string sArg_day4, string sArg_day5, string sArg_day6, 
                                              string sArg_day7, string sArg_day8, string sArg_day9, string sArg_day10, string sArg_day11, string sArg_day12, 
                                              string sArg_day13, string sArg_day14, string sArg_day15, string sArg_day16, string sArg_day17, string sArg_day18, 
                                              string sArg_day19, string sArg_day20, string sArg_day21, string sArg_day22, string sArg_day23, string sArg_day24, string sArg_day25,
                                              string sArg_clean1,  string sArg_clean2,  string sArg_clean3,  string sArg_clean4,  string sArg_clean5,  string sArg_clean6, 
                                              string sArg_clean7,  string sArg_clean8,  string sArg_clean9,  string sArg_clean10, string sArg_clean11, string sArg_clean12, 
                                              string sArg_clean13, string sArg_clean14, string sArg_clean15, string sArg_clean16, string sArg_clean17, string sArg_clean18, 
                                              string sArg_clean19, string sArg_clean20, string sArg_clean21, string sArg_clean22, string sArg_clean23, string sArg_clean24, string sArg_clean25,
                                              string sArg_post1,  string sArg_post2,  string sArg_post3,  string sArg_post4,  string sArg_post5,  string sArg_post6, 
                                              string sArg_post7,  string sArg_post8,  string sArg_post9,  string sArg_post10, string sArg_post11, string sArg_post12, 
                                              string sArg_post13, string sArg_post14, string sArg_post15, string sArg_post16, string sArg_post17, string sArg_post18, 
                                              string sArg_post19, string sArg_post20, string sArg_post21, string sArg_post22, string sArg_post23, string sArg_post24, string sArg_post25
                                                )
        {
            string sqlText;

            //=====   
            sqlText = "UPDATE  f_co_cleanpost SET " +
                        "sMonth = " + "'" + sArg_month + "' , " +
                        "sDay1   = " + "'" + sArg_day1 + "' ," +
                        "sDay2   = " + "'" + sArg_day2 + "' ," +
                        "sDay3   = " + "'" + sArg_day3 + "' ," +
                        "sDay4   = " + "'" + sArg_day4 + "' ," +
                        "sDay5   = " + "'" + sArg_day5 + "' ," +
                        "sDay6   = " + "'" + sArg_day6 + "' ," +
                        "sDay7   = " + "'" + sArg_day7 + "' ," +
                        "sDay8   = " + "'" + sArg_day8 + "' ," +
                        "sDay9   = " + "'" + sArg_day9 + "' ," +
                        "sDay10  = " + "'" + sArg_day10 + "', " +
                        "sDay11  = " + "'" + sArg_day11 + "', " +
                        "sDay12  = " + "'" + sArg_day12 + "', " +
                        "sDay13  = " + "'" + sArg_day13 + "', " +
                        "sDay14  = " + "'" + sArg_day14 + "', " +
                        "sDay15  = " + "'" + sArg_day15 + "', " +
                        "sDay16  = " + "'" + sArg_day16 + "', " +
                        "sDay17  = " + "'" + sArg_day17 + "', " +
                        "sDay18  = " + "'" + sArg_day18 + "', " +
                        "sDay19  = " + "'" + sArg_day19 + "', " +
                        "sDay20  = " + "'" + sArg_day20 + "', " +
                        "sDay21  = " + "'" + sArg_day21 + "', " +
                        "sDay22  = " + "'" + sArg_day22 + "', " +
                        "sDay23  = " + "'" + sArg_day23 + "', " +
                        "sDay24  = " + "'" + sArg_day24 + "', " +
                        "sDay25  = " + "'" + sArg_day25 + "', " +
                        "sClean1   = " + "'" + sArg_clean1 + "' ," +
                        "sClean2   = " + "'" + sArg_clean2 + "' ," +
                        "sClean3   = " + "'" + sArg_clean3 + "' ," +
                        "sClean4   = " + "'" + sArg_clean4 + "' ," +
                        "sClean5   = " + "'" + sArg_clean5 + "' ," +
                        "sClean6   = " + "'" + sArg_clean6 + "' ," +
                        "sClean7   = " + "'" + sArg_clean7 + "' ," +
                        "sClean8   = " + "'" + sArg_clean8 + "' ," +
                        "sClean9   = " + "'" + sArg_clean9 + "' ," +
                        "sClean10  = " + "'" + sArg_clean10 + "' ," +
                        "sClean11  = " + "'" + sArg_clean11 + "' ," +
                        "sClean12  = " + "'" + sArg_clean12 + "' ," +
                        "sClean13  = " + "'" + sArg_clean13 + "' ," +
                        "sClean14  = " + "'" + sArg_clean14 + "' ," +
                        "sClean15  = " + "'" + sArg_clean15 + "' ," +
                        "sClean16  = " + "'" + sArg_clean16 + "' ," +
                        "sClean17  = " + "'" + sArg_clean17 + "' ," +
                        "sClean18  = " + "'" + sArg_clean18 + "' ," +
                        "sClean19  = " + "'" + sArg_clean19 + "' ," +
                        "sClean20  = " + "'" + sArg_clean20 + "' ," +
                        "sClean21  = " + "'" + sArg_clean21 + "' ," +
                        "sClean22  = " + "'" + sArg_clean22 + "' ," +
                        "sClean23  = " + "'" + sArg_clean23 + "' ," +
                        "sClean24  = " + "'" + sArg_clean24 + "' ," +
                        "sClean25  = " + "'" + sArg_clean25 + "' ," +
                        "sPost1   = " + "'" + sArg_post1 + "' ," +
                        "sPost2   = " + "'" + sArg_post2 + "' ," +
                        "sPost3   = " + "'" + sArg_post3 + "' ," +
                        "sPost4   = " + "'" + sArg_post4 + "' ," +
                        "sPost5   = " + "'" + sArg_post5 + "' ," +
                        "sPost6   = " + "'" + sArg_post6 + "' ," +
                        "sPost7   = " + "'" + sArg_post7 + "' ," +
                        "sPost8   = " + "'" + sArg_post8 + "' ," +
                        "sPost9   = " + "'" + sArg_post9 + "' ," +
                        "sPost10  = " + "'" + sArg_post10 + "' ," +
                        "sPost11  = " + "'" + sArg_post11 + "' ," +
                        "sPost12  = " + "'" + sArg_post12 + "' ," +
                        "sPost13  = " + "'" + sArg_post13 + "' ," +
                        "sPost14  = " + "'" + sArg_post14 + "' ," +
                        "sPost15  = " + "'" + sArg_post15 + "' ," +
                        "sPost16  = " + "'" + sArg_post16 + "' ," +
                        "sPost17  = " + "'" + sArg_post17 + "' ," +
                        "sPost18  = " + "'" + sArg_post18 + "' ," +
                        "sPost19  = " + "'" + sArg_post19 + "' ," +
                        "sPost20  = " + "'" + sArg_post20 + "' ," +
                        "sPost21  = " + "'" + sArg_post21 + "' ," +
                        "sPost22  = " + "'" + sArg_post22 + "' ," +
                        "sPost23  = " + "'" + sArg_post23 + "' ," +
                        "sPost24  = " + "'" + sArg_post24 + "' ," +
                        "sPost25  = " + "'" + sArg_post25 + "' ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }


        public static string save_FORMAN_Notics(string sArg_Type, string sArg_ID, string sArg_Writer, string sArg_Priority, string sArg_Subject, string sArg_Note, string sArg_FileName, string sArg_RanDate ,string sdeft)
        {
           
             string sqlText;
            // 날짜와 랜덤 값을 조합하여 키 생성
             string uniqueKey = sArg_Type + "_" + sArg_RanDate;
            
            //=====   
             sqlText = "INSERT INTO F_CO_NOTI ( sNotiCode, sDate, sType, sSubject, sNote, sPriority, sFileName, sWriter, sUserID ,sDelete,soffcnt) VALUES ( " +
                        "'" + uniqueKey.Replace("'","").Trim() + "'" + " , " +
                        "CONVERT(VARCHAR, GETDATE(), 120)" + " , " +
                        "'" + sArg_Type.Replace("'", "").Trim() + "'" + " , " +
                        "'" + sArg_Subject.Replace("'", "").Trim() + "'" + " , " +
                        "'" + sArg_Note.Replace("'", "").Trim() + "'" + " , " +
                        "'" + sArg_Priority.Replace("'", "").Trim() + "'" + "  , " +
                        "'" + sArg_FileName.Replace("'", "").Trim() + "'" + " ,  " +
                        "'" + sArg_Writer.Replace("'", "").Trim() + "'" + " ,  " +
                        "'" + sArg_ID.Replace("'", "").Trim() + "'" + " ,  " +
                        "''," +
                        "'" + sdeft.Replace("'", "").Trim() + "'"  +
                        "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return uniqueKey;

        }

        public static string save_FORMAN_Post(string sArg_Type, string sArg_ID, string sArg_Writer,  string sArg_Note,  string sArg_RanDate)
        {

            string sqlText;
            // 날짜와 랜덤 값을 조합하여 키 생성
            string uniqueKey = sArg_Type + "_" + sArg_RanDate;

            //=====   
            sqlText = "INSERT INTO F_CO_NOTI ( sNotiCode, sDate, sType, sSubject, sNote, sPriority, sFileName, sWriter, sUserID, sDelete ) VALUES ( " +
                       "'" + uniqueKey.Replace("'", "").Trim() + "'" + " , " +
                       "CONVERT(VARCHAR, GETDATE(), 120)" + " , " +
                       "'" + sArg_Type.Replace("'", "").Trim() + "'" + " , " +
                       "'" + "" + "'" + " , " +
                       "'" + sArg_Note.Replace("'", "").Trim() + "'" + " , " +
                       "'" + "" + "'" + "  , " +
                       "'" + "" + "'" + " ,  " +
                       "'" + sArg_Writer.Replace("'", "").Trim() + "'" + " ,  " +
                       "'" + sArg_ID.Replace("'", "").Trim() + "'" + " ,  " +
                       "''" + "  " +
                       " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return uniqueKey;

        }

        public static string save_FORMAN_Rest(string sArg_Type, string sArg_Writer, string sArg_ID, string sType, string sCnt, string sTime, string sStartDate, string sEndDate, string sNote, string sSign, string sArg_RanDate)
        {
            string sqlText;
            // 날짜와 랜덤 값을 조합하여 키 생성
            string uniqueKey = sArg_Type + "_" + sArg_RanDate;

            //=====   
            sqlText = "INSERT INTO F_CO_NOTI ( sNotiCode, sDate, sStartDate, sEndDate, sType, sOffCnt, sOffTime, sSubject, sNote, sPriority, sFileName, sWriter, sUserID, sDelete ) VALUES ( " +
                       "'" + uniqueKey.Replace("'", "").Trim() + "'" + " , " +
                       "CONVERT(VARCHAR, GETDATE(), 120)" + " , " +
                       "'" + sStartDate.Replace("'", "").Trim() + "'" + " , " +
                       "'" + sEndDate.Replace("'", "").Trim() + "'" + " , " +
                       "'" + sArg_Type.Replace("'", "").Trim() + "'" + " , " +
                       "'" + sCnt.Replace("'", "").Trim() + "'" + " , " +
                       "'" + sTime.Replace("'", "").Trim() + "'" + " , " +
                       "'" + sNote.Replace("'", "").Trim() + "'" + " , " +
                       "'" + "" + "'" + " , " +
                       "'" + sType.Replace("'", "").Trim() + "'" + " ,  " +
                       "'" + sSign.Replace("'", "").Trim() + "'" + " ,  " +
                       "'" + sArg_Writer.Replace("'", "").Trim() + "'" + " ,  " +
                       "'" + sArg_ID.Replace("'", "").Trim() + "'" + "  , " +
                       "''" + "   " +
                       " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);
            return "SAVE";
        }
        public static SqlDataReader check_FORMAN_Rest(string sUserID, string sStartDate, string sEndDate)
        {
            string sqlText;

            sqlText = "SELECT * " +
                      "FROM f_co_noti " +
                      "WHERE sUserID = '" + sUserID.Replace("'", "").Trim() + "' " +
                      "AND sStartDate <= '" + sEndDate.Replace("'", "").Trim() + "' " +
                      "AND sEndDate   >= '" + sStartDate.Replace("'", "").Trim() + "' " +
                      "AND sDelete != 1";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
        public static string delete_FORMAN_Notics(string sArg_Code)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "UPDATE  f_co_noti SET "
                + "sDelete  = " + "'1' "
                + "WHERE sNotiCode = '" + sArg_Code + "' ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }



        public static SqlDataReader get_GONGGI_Code( string sCode )
        {
            string sqlText;

            sqlText = "SELECT top 1 * FROM f_co_noti WHERE sNotiCode = " + "'" + sCode + "' ";
           
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }



        public static string update_FORMAN_Sign(string sCode, string sSign)
        {
            string sqlText;

            //=====   
            sqlText = "UPDATE  f_co_noti SET "
                    + "sCEOsign  = " + "'" + sSign + "' "
                    + "WHERE sNotiCode = '" + sCode + "' ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }
        public static SqlDataReader select_d_rest(string sname)
        {
            string sqlText;

            sqlText = "SELECT top 1 *   FROM f_co_user u JOIN f_co_dept d ON u.dept_id = d.dept_id WHERE u.user_kname = " + "'" + sname + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
        public static SqlDataReader select_p_rest(string sname)
        {
            string sqlText;

            sqlText = "SELECT top 1 *   FROM f_co_user u JOIN f_co_position p ON u.position_id = p.position_id WHERE u.user_kname = " + "'" + sname + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
