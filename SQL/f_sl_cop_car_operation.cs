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
    public class f_sl_cop_car_operation
    {
        public static SqlDataReader get_Cop_Car_Operation()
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


        public static string save_Cop_Car_Kind(string sArg_sCar_Type, string sArg_Reg_No, string sArg_Reg_No_1, string sArg_Buy_Date, string sArg_Dest_Nu_Km, string sArg_Remark)
        {
            //=====
            string sqlText = null;

            sqlText = "INSERT INTO F_SL_COP_CAR " +
                     "( CAR_ID, CAR_TYPE, CAR_REG_NO, CAR_REG_NO_1, CAR_BUY_DATE, CAR_DEST_NU_KM, CAR_REMARK ) " +
                     " SELECT " +
                     "MAX(CAR_ID)+1" + " , " +
                     "'" + sArg_sCar_Type + "'" + " , " +
                     "'" + sArg_Reg_No + "'" + " , " +
                     "'" + sArg_Reg_No_1 + "'" + " , " +
                     "'" + sArg_Buy_Date + "'" + " , " +
                     "'" + sArg_Dest_Nu_Km + "'" + " , " +
                     "'" + sArg_Remark + "'" + 
                     " FROM F_SL_COP_CAR ";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "Save";
        }

        public static string update_Cop_Car_Kind(string sArg_Car_Id, string sArg_sCar_Type, string sArg_Reg_No, string sArg_Reg_No_1, string sArg_Buy_Date, string sArg_Dest_Nu_Km, string sArg_Remark)
        {
            string sqlTxt = "";
            sqlTxt = "UPDATE F_SL_COP_CAR SET " +
                    " CAR_TYPE " + " = " + "'" + sArg_sCar_Type + "'" + ", " +
                    " CAR_REG_NO " + " = " + "'" + sArg_Reg_No + "'" + ", " +
                    " CAR_REG_NO_1 " + " = " + "'" + sArg_Reg_No_1 + "'" + ", " +
                    " CAR_BUY_DATE " + " = " + "'" + sArg_Buy_Date + "'" + ", " +
                    " CAR_DEST_NU_KM " + " = " + "'" + sArg_Dest_Nu_Km + "'" + ", " +
                    " CAR_REMARK " + " = " + "'" + sArg_Remark + "'" +
                    " WHERE "    +
                    " CAR_ID " + " = " + "'" + sArg_Car_Id + "'";



            Common.DataReaderExcInsertUpdate(sqlTxt);

            return "SAVE";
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
