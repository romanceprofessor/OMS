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
    public class f_sl_cop
    {
        public static SqlDataReader get_Cop_Card(string sArg_Date1, string sArg_Date2, string sArg_SalesMan,
                                                 string sArg_Category, string sArg_Division, string sArg_Card_Number)
        {
            //=====
            string sqlText = null;
            sqlText = "SELECT * FROM F_SL_COP_CARD WHERE " +
                                    " ISS_DATE   BETWEEN '" + sArg_Date1 + "'" + " AND " + "'" + sArg_Date2 + "'" + " AND " +
                                    " W_ID          LIKE  " + "'%" + sArg_SalesMan + "%'" + " AND " +
                                    " CARD_DIVISION LIKE  " + "'%" + sArg_Division + "%'" + " AND " +
                                    " CARD_NUMBER   LIKE  " + "'%" + sArg_Card_Number + "%'" + " AND ";

            if (sArg_Category == "주유")
            {
                sqlText = sqlText + " CARD_CATEGORY LIKE  " + "'%" + sArg_Category + "%'";
            }
            else
            {
                sqlText = sqlText + " CARD_CATEGORY NOT IN(" + "'주유'" + ")";
            }

            sqlText = sqlText + " ORDER BY ISS_DATE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cop_Card_NOT_IN_User(string sArg_Date1, string sArg_Date2, string sArg_SalesMan,
                                                 string sArg_Category, string sArg_Division, string sArg_Card_Number, string sArg_K_Name)
        {
            //=====
            string sqlText = null;
            sqlText = "SELECT * FROM F_SL_COP_CARD WHERE " +
                                    " ISS_DATE   BETWEEN '" + sArg_Date1 + "'" + " AND " + "'" + sArg_Date2 + "'" + " AND " +
                                    " W_ID          LIKE  " + "'%" + sArg_SalesMan + "%'" + " AND " +
                                    " CARD_DIVISION LIKE  " + "'%" + sArg_Division + "%'" + " AND " +
                                    " CARD_NUMBER   LIKE  " + "'%" + sArg_Card_Number + "%'" + " AND ";

            if (sArg_Category == "주유")
            {
                sqlText = sqlText + " CARD_CATEGORY LIKE  " + "'%" + sArg_Category + "%'";
            }
            else
            {
                sqlText = sqlText + " CARD_CATEGORY NOT IN(" + "'주유'" + ")";
            }

            sqlText = sqlText + " AND CARD_DIVISION NOT IN(" + "'" + sArg_K_Name + "'" + ")";
            sqlText = sqlText + " ORDER BY ISS_DATE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cop_Card(string sArg_Date1, string sArg_Date2)
        {
            //=====
            DataTable dt_1 = new DataTable();
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CARD WHERE ISS_DATE BETWEEN " + sArg_Date1 + " AND " + sArg_Date2 + " AND W_ID " + " = " + "'" + Common.comVarUserID + "'" + " ORDER BY ISS_DATE DESC, SEQ DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string get_Max_Seq()
        {
            //=====
            string sqlText = null;
            string seq = "";

            sqlText = "SELECT MAX(CONVERT (FLOAT, SEQ)) AS MAX_SEQ FROM F_SL_COP_CARD";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            if (dr.HasRows)
            {
                dr.Read();
                seq = dr["MAX_SEQ"].ToString().Trim();
            }
            dr.Close();

            

            return seq;
        }

        
        public static string save_Cop_Card(string sArg_Seq,      string sArg_Date,     string sArg_Cust_Id, string sArg_Cop_Name, 
                                           string sArg_Cop_Pic,  string sArg_Cop_Use,  string sArg_Amount, 
                                           string sArg_Category, string sArg_Division, string sCard_Number, string sArg_Use_Reason)
        {
            //=====
            string sqlText = null;
            
            sqlText = "INSERT INTO F_SL_COP_CARD " +
                     "(SEQ, ISS_DATE, CARD_CATEGORY, CARD_DIVISION, CARD_NUMBER, CUST_ID, COP_NAME, COP_PIC, COP_USE, AMOUNT, USE_REASON, W_ID, W_NAME, W_DT ) " +
                     " VALUES ( " +
                     "'" + sArg_Seq + "'" + " , " +
                     "'" + sArg_Date + "'" + " , " +
                     "'" + sArg_Category + "'" + " , " +
                     "'" + sArg_Division + "'" + " , " +
                     "'" + sCard_Number + "'" + " , " +
                     "'" + sArg_Cust_Id + "'" + " , " +
                     "'" + sArg_Cop_Name + "'" + " , " +
                     "'" + sArg_Cop_Pic + "'" + " , " +
                     "'" + sArg_Cop_Use + "'" + " , " +
                     "'" + sArg_Amount + "'" + " , " +
                     "'" + sArg_Use_Reason + "'" + " , " +
                     "'" + Common.comVarUserID + "'" + " , " +
                     "'" + Common.comVarUser_K_Name + "'" + " , " +
                     "'" + Common.comVarUserDate + "'" +
                     " ) ";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "Save";
        }

        public static string update_Cop_Card(string sArg_Seq,      string sArg_Date,     string sArg_Cust_Id, string sArg_Cop_Name,
                                             string sArg_Cop_Pic,  string sArg_Cop_Use,  string sArg_Amount,
                                             string sArg_Category, string sArg_Division, string sCard_Number, string sArg_Use_Reason)
        {
            string sqlTxt = "";
            sqlTxt = "UPDATE F_SL_COP_CARD SET " +
                    " ISS_DATE " + " = " + "'" + sArg_Date + "'" + ", " +
                    " CARD_CATEGORY " + " = " + "'" + sArg_Category + "'" + ", " +
                    " CARD_DIVISION " + " = " + "'" + sArg_Division + "'" + ", " +
                    " CARD_NUMBER   " + " = " + "'" + sCard_Number + "'" + ", " +
                    " CUST_ID       " + " = " + "'" + sArg_Cust_Id + "'" + ", " +
                    " COP_NAME      " + " = " + "'" + sArg_Cop_Name + "'" + ", " +
                    " COP_PIC       " + " = " + "'" + sArg_Cop_Pic + "'" + ", " +
                    " COP_USE       " + " = " + "'" + sArg_Cop_Use + "'" + ", " +
                    " AMOUNT        " + " = " + "'" + sArg_Amount + "'" + ", " +
                    " USE_REASON    " + " = " + "'" + sArg_Use_Reason + "'" + ", " +
                    " W_ID          " + " = " + "'" + Common.comVarUserID + "'" + ", " +
                    " W_NAME        " + " = " + "'" + Common.comVarUser_K_Name + "'" + ", " +
                    " W_DT          " + " = " + "'" + Common.comVarUserDate + "'" +
                    " WHERE "    +
                    " SEQ           " + " = " + "'" + sArg_Seq + "'";



            Common.DataReaderExcInsertUpdate(sqlTxt);

            return "SAVE";
        }

        public static string delete_Cop_Card(string sAgr_Seq)
        {

            string sqlText = "";
            sqlText="DELETE FROM F_SL_COP_CARD WHERE SEQ= '" + sAgr_Seq + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "Delete";
        }

    }
}
