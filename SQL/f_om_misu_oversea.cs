using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;
using System.Data;

namespace OMS.SQL
{
    class f_om_misu_oversea
    {
        public static SqlDataReader get_MISU_OVERSEA_Status(string sArg_Ptn_ID, string sArg_Ref_No)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU_OVERSEA_STATUS WHERE PTN_ID = " + "'" + sArg_Ptn_ID + "'" + " AND " +
                                                          " REF_NO  = " + "'" + sArg_Ref_No + "'";                                                         

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string delete_MISU_OVERSEA_Status(string sArg_Ptn_ID, string sArg_Ref_No)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "DELETE FROM F_OM_MISU_OVERSEA_STATUS WHERE PTN_ID = " + "'" + sArg_Ptn_ID + "'" + " AND " +
                                                          " REF_NO  = " + "'" + sArg_Ref_No + "'";            

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string save_MISU_OVERSEA_Status(string sArg_Ptn_ID, string sArg_Ref_No, string sArg_Status)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "INSERT INTO F_OM_MISU_OVERSEA_STATUS ( PTN_ID, REF_NO, STATUS, W_DATE " +
                                " ) VALUES ( " +
                                "'" + sArg_Ptn_ID + "'" + " , " +
                                "'" + sArg_Ref_No + "'" + " , " +
                                "'" + sArg_Status + "'" + " , " +
                                "'" + Common.comVarUserDate + "'" + "  " +                             
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_MISU_OVERSEA_Status(string sArg_Ptn_ID, string sArg_Ref_No, string sArg_Status)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_MISU_OVERSEA_STATUS SET STATUS    = " + "'" + sArg_Status + "'" + "  " +
                                                 " WHERE " +
                                                 " PTN_ID     = " + "'" + sArg_Ptn_ID + "'" + " AND " +
                                                 " REF_NO      = " + "'" + sArg_Ref_No + "'";                                              

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_MISU_OVERSEA(string sArg_Ptn_ID, string sArg_Ref_No, string sArg_Status)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_MISU_OVERSEA SET STATUS    = " + "'" + sArg_Status + "'" + "  " +
                                          " WHERE " +
                                          " PTN_ID   = " + "'" + sArg_Ptn_ID + "'" + " AND " +
                                          " REF_NO    = " + "'" + sArg_Ref_No + "'";
            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static SqlDataReader get_MISU_Oversea_All(string sArg_sDebit_Credit, string sArg_ALL_Display)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_ALL_Display == "Y")
            {
                sqlText = "SELECT * FROM F_OM_MISU_OVERSEA WHERE ";
                sqlText = sqlText + " BALANCE_TYPE = '" + sArg_sDebit_Credit + "' ORDER BY ETD_ETA DESC";
            }
            else
            {
                sqlText = "SELECT * FROM F_OM_MISU_OVERSEA WHERE ";
                sqlText = sqlText + " STATUS <> 'orange'";
                sqlText = sqlText + " AND BALANCE_TYPE = '" + sArg_sDebit_Credit + "' ORDER BY ETD_ETA DESC";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
        public static SqlDataReader get_MISU_Oversea_All(string sArg_sDebit_Credit, string sArg_ETDETA_1, string sArg_ETDETA_2, string sArg_ALL_Display)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_ALL_Display == "Y")
            {
                sqlText = "SELECT * FROM F_OM_MISU_OVERSEA WHERE ";
                sqlText = sqlText + " (ETD_ETA >= '" + sArg_ETDETA_1 + "' AND ETD_ETA <= '" + sArg_ETDETA_2 + "') ";
                sqlText = sqlText + " AND BALANCE_TYPE = '" + sArg_sDebit_Credit + "' ORDER BY ETD_ETA DESC";
            }
            else
            {
                sqlText = "SELECT * FROM F_OM_MISU_OVERSEA WHERE ";
                sqlText = sqlText + " (ETD_ETA >= '" + sArg_ETDETA_1 + "' AND ETD_ETA <= '" + sArg_ETDETA_2 + "') ";
                sqlText = sqlText + " AND STATUS <> 'orange'";
                sqlText = sqlText + " AND BALANCE_TYPE = '" + sArg_sDebit_Credit + "' ORDER BY ETD_ETA DESC";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }     

        public static SqlDataReader get_AA_Partner(string sArg_Date1, string sArg_Date2)
        {
            //=====
            string sqlText = null;
            sqlText = "SELECT * FROM F_AA_PTN_MAIN WHERE ( ETD_ETA   >= " + "'" + sArg_Date1 + "'" + " AND " + " ETD_ETA <= " + "'" + sArg_Date2 + "'" + " ) ORDER BY ETD_ETA";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_SS_Partner(string sArg_Date1, string sArg_Date2)
        {
            //=====
            string sqlText = null;
            sqlText = "SELECT * FROM F_SS_PTN_MAIN WHERE ( ETD_ETA   >= " + "'" + sArg_Date1 + "'" + " AND " + " ETD_ETA <= " + "'" + sArg_Date2 + "'" + " ) ORDER BY ETD_ETA";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_CO_User(string sArg_User_ID)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_CO_USER WHERE USER_ID = " + "'" + sArg_User_ID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }       

        public static SqlDataReader get_De_Wi_Body_No_Seq(string sArg_Ref_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_AC_DE_WI_BODY WHERE REF_NO = " + "'" + sArg_Ref_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string get_AA_PTN_Sub_Summary(string sArg_Dc_Ref_No, string sArg_D_Seq)
        {
            //=====
            double dDebit = 0, dCredit = 0, dBalance = 0, dDebit_Amount = 0, dCredit_Amount = 0, dAmount = 0;
            string sqlText = null, sReturn_String = "";

            //=====
            sqlText = "SELECT GUBUN_DC, SUM(CAST(FORE_DEBIT AS FLOAT)), SUM(CAST(FORE_CREDIT AS FLOAT)), SUM(CAST(AMOUNT AS FLOAT)) FROM F_AA_PTN_SUB WHERE DC_REF_NO = " + "'" + sArg_Dc_Ref_No + "'" + " AND " +
                                                                                                                    " D_SEQ     = " + "'" + sArg_D_Seq + "'" + " GROUP BY GUBUN_DC";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            if (dr.HasRows)
            {
                while (dr.Read())
                {
                    if (dr[0].ToString().Trim() != "" && dr[1].ToString().Trim() != "")
                    {
                        if (dr["gubun_dc"].ToString().Trim() == "D")
                        {
                            dDebit = double.Parse(dr[1].ToString());
                            dDebit_Amount = double.Parse(dr[3].ToString());
                        }

                        if (dr["gubun_dc"].ToString().Trim() == "C")
                        {
                            dCredit = double.Parse(dr[2].ToString());
                            dCredit_Amount = double.Parse(dr[3].ToString());
                        }
                    }
                }

                dBalance = dDebit - dCredit;
                dAmount = dDebit_Amount - dCredit_Amount;

                if (dAmount > 0)
                    sReturn_String = "D/" + dBalance.ToString("N2") + "/" + dAmount.ToString();
                else
                    sReturn_String = "C/" + Math.Abs(dBalance).ToString("N2") + "/" + Math.Abs(dAmount).ToString("N").ToString();
            }
            dr.Close();

            return sReturn_String;
        }

        public static string get_SS_PTN_Sub_Summary(string sArg_Dc_Ref_No, string sArg_D_Seq)
        {
            //=====
            double dDebit = 0, dCredit = 0, dBalance = 0, dDebit_Amount = 0, dCredit_Amount = 0, dAmount = 0;
            string sqlText = null, sReturn_String = "";

            //=====
            sqlText = "SELECT GUBUN_DC, SUM(CAST(FORE_DEBIT AS FLOAT)), SUM(CAST(FORE_CREDIT AS FLOAT)), SUM(CAST(AMOUNT AS FLOAT)) FROM F_SS_PTN_SUB WHERE DC_REF_NO = " + "'" + sArg_Dc_Ref_No + "'" + " AND " +
                                                                                                                    " D_SEQ     = " + "'" + sArg_D_Seq + "'" + " GROUP BY GUBUN_DC";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            if (dr.HasRows)
            {
                while (dr.Read())
                {
                    if (dr[0].ToString().Trim() != "" && dr[1].ToString().Trim() != "")
                    {
                        if (dr["gubun_dc"].ToString().Trim() == "D")
                        {
                            dDebit = double.Parse(dr[1].ToString());
                            dDebit_Amount = double.Parse(dr[3].ToString());
                        }

                        if (dr["gubun_dc"].ToString().Trim() == "C")
                        {
                            dCredit = double.Parse(dr[2].ToString());
                            dCredit_Amount = double.Parse(dr[3].ToString());
                        }
                    }
                }


                dBalance = dDebit - dCredit;
                dAmount = dDebit_Amount - dCredit_Amount;

                if (dAmount > 0)
                    sReturn_String = "D/" + dBalance.ToString("N2") + "/" + dAmount.ToString();
                else
                    sReturn_String = "C/" + Math.Abs(dBalance).ToString("N2") + "/" + Math.Abs(dAmount).ToString("N").ToString();                
               
            }
            dr.Close();

            return sReturn_String;
        }

        public static SqlDataReader get_Slip_Main(string sArg_Ref_No, string sArg_S_Gubun)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_AC_SLIP_MAIN WHERE S_REF_NO = " + "'" + sArg_Ref_No + "'" + " AND " + "S_GB IN ( " + sArg_S_Gubun + ") ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_MISU_Oversea(string sArg_Cust_ID, string sArg_Cust_Name, string sArg_Ref_No, string sArg_ETD_ETA, string sArg_Ref_No_Date, string sArg_Balance_Type, string sArg_Misu_Amount, string sArg_Misu_Contents,
                                       string sArg_Slip_No, string sArg_Status, string sArg_Sales_ID, string sArg_Sales_Name, string sArg_R_Confirm, string sArg_Display, string sArg_Gubun_SA, string sArg_Gubun_IO)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "INSERT INTO F_OM_MISU_OVERSEA (PTN_ID, PTN_NAME,  REF_NO, ETD_ETA, REF_NO_DATE, BALANCE_TYPE, MISU_AMOUNT, MISU_CONTENTS, SLIP_NO, STATUS, SALES_ID, SALES_NAME, R_CONFIRM, DISPLAY, GUBUN_SA, GUBUN_IO " +
                                " ) VALUES ( " +                                   
                                "'" + sArg_Cust_ID + "'" + " , " +
                                "'" + sArg_Cust_Name + "'" + " , " +
                                "'" + sArg_Ref_No + "'" + " , " +
                                "'" + sArg_ETD_ETA + "'" + " , " +              
                                "'" + sArg_Ref_No_Date + "'" + " , " +
                                "'" + sArg_Balance_Type + "'" + " , " +
                                "'" + sArg_Misu_Amount + "'" + " , " +
                                "'" + sArg_Misu_Contents + "'" + " , " +
                                "'" + sArg_Slip_No + "'" + " , " +
                                "'" + sArg_Status + "'" + " , " +
                                "'" + sArg_Sales_ID + "'" + " , " +
                                "'" + sArg_Sales_Name + "'" + " , " +
                                "'" + sArg_R_Confirm + "'" + " ,  " +
                                "'" + sArg_Display + "'" + " ,  " +
                                "'" + sArg_Gubun_SA + "'" + " ,  " +
                                "'" + sArg_Gubun_IO + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string delete_MISU_Oversea(string Arg_Gubun_SA)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "DELETE FROM F_OM_MISU_OVERSEA WHERE GUBUN_SA = '" + Arg_Gubun_SA + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
