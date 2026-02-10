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
    public class f_sl_cop_car_kind
    {
        public static SqlDataReader get_Cop_Car_Kind()
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CAR ORDER BY CAR_REG_NO ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cop_Car_Kind(string sArg_Car_Reg_No)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CAR WHERE CAR_REG_NO " + " = " + "'" + sArg_Car_Reg_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
        public static SqlDataReader get_Cop_Car_Kind_1(string sArg_Car_Reg_No)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CAR WHERE CAR_REG_NO_1 " + " = " + "'" + sArg_Car_Reg_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Car_Id() 
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CAR ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Max_Car_Id() 
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT MAX(CONVERT (FLOAT, CAR_ID)) AS CAR_ID FROM F_SL_COP_CAR ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string get_Car_Type(string sArg_Car_Id)
        {
            //=====
            string sqlText = null;
            string sCar_Type = "";

            sqlText = "SELECT CAR_TYPE FROM F_SL_COP_CAR WHERE CAR_REG_NO_1 = '" + sArg_Car_Id + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            if (dr.HasRows)
            {
                dr.Read();
                sCar_Type = dr["car_type"].ToString().Trim();
            }
            else
            {
                sCar_Type = "";
            }

            return sCar_Type;
        }

        public static string get_Car_Reg_No(string sArg_Car_Reg_No_1)
        {
            //=====
            string sqlText = null;
            string sCar_Reg_No = "";

            sqlText = "SELECT CAR_REG_NO FROM F_SL_COP_CAR WHERE CAR_REG_NO_1 LIKE '%" + sArg_Car_Reg_No_1 + "%'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            if (dr.HasRows)
            {
                dr.Read();
                sCar_Reg_No = dr["car_reg_no"].ToString().Trim();
            }
            else
            {
                sCar_Reg_No = "";
            }

            return sCar_Reg_No;
        }

        public static SqlDataReader get_Car_Reg_No_1() 
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CAR WHERE CAR_SCH = 'Y'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Cop_Car_Kind(string sArg_Car_Id, string sArg_sCar_Type, string sArg_Reg_No, string sArg_Reg_No_1, string sArg_Buy_Date, string sArg_sDest_Nu_Km, string sArg_Remark, string sArg_Sch)
        {
            //=====
            string sqlText = null;

            sqlText = "INSERT INTO F_SL_COP_CAR " +
                     "( CAR_ID, CAR_TYPE, CAR_REG_NO, CAR_REG_NO_1, CAR_BUY_DATE, CAR_dest_NU_KM, CAR_REMARK, CAR_SCH ) " +
                     " VALUES (" +
                     "'" + sArg_Car_Id + "'" + " , " +
                     "'" + sArg_sCar_Type + "'" + " , " +
                     "'" + sArg_Reg_No + "'" + " , " +
                     "'" + sArg_Reg_No_1 + "'" + " , " +
                     "'" + sArg_Buy_Date + "'" + " , " +
                     "'" + sArg_sDest_Nu_Km + "'" + " , " +
                     "'" + sArg_Remark + "'" + " , " +
                     "'" + sArg_Sch + "'" +
                     " )";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "Save";
        }

        public static string update_Cop_Car_Kind(string sArg_Car_Id, string sArg_sCar_Type, string sArg_Reg_No, string sArg_Reg_No_1, string sArg_Buy_Date, string sArg_Remark, string sArg_Sch)
        {
            string sqlTxt = "";
            sqlTxt = "UPDATE F_SL_COP_CAR SET " +
                    " CAR_TYPE " + " = " + "'" + sArg_sCar_Type + "'" + ", " +
                    " CAR_REG_NO " + " = " + "'" + sArg_Reg_No + "'" + ", " +
                    " CAR_REG_NO_1 " + " = " + "'" + sArg_Reg_No_1 + "'" + ", " +
                    " CAR_BUY_DATE " + " = " + "'" + sArg_Buy_Date + "'" + ", " +
                    //" CAR_DEST_NU_KM " + " = " + "'" + sArg_Dest_Nu_Km + "'" + ", " +
                    " CAR_REMARK " + " = " + "'" + sArg_Remark + "'" + ", " +
                    " CAR_SCH " + " = " + "'" + sArg_Sch + "'" +
                    " WHERE "    +
                    " CAR_ID " + " = " + "'" + sArg_Car_Id + "'";



            Common.DataReaderExcInsertUpdate(sqlTxt);

            return "SAVE";
        }

        public static string update_Cop_Car_File(string sArg_Car_Id, string sArg_Reg_No,  string sArg_Car_F_Name)
        {
            string sqlText = "";
            sqlText = "UPDATE F_SL_COP_CAR SET " +
                            " CAR_F_NAME = '" + sArg_Car_F_Name + "'" +
                            " WHERE " +
                            " CAR_REG_NO        = " + "'" + sArg_Reg_No + "'" + " AND " +
                            " CAR_ID = '" + sArg_Car_Id + "'";
            Common.DataReaderExcInsertUpdate(sqlText);
            return "UPDATE";
        } 

        public static string delete_Cop_Car_Kind(string sArg_Car_Id, string sArg_Car_Reg_No)
        {

            string sqlText = "";
            sqlText = "DELETE FROM F_SL_COP_CAR WHERE CAR_ID= '" + sArg_Car_Id + "'" + " AND CAR_REG_NO = '" + sArg_Car_Reg_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "Delete";
        }

    }
}
