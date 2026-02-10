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
    public class f_sl_quo_work_request
    {
        public static SqlDataReader get_Quo_Work_Request()
        {
            //=====
            string sqlText = "";

            sqlText = "SELECT * FROM F_SL_QUO_WORK_REQUEST";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Quo_Work_Request(string sArg_Quo_No)
        {
            //=====
            string sqlText = "";

            sqlText = "SELECT * FROM F_SL_QUO_WORK_REQUEST WHERE QUO_NO = " + "'" + sArg_Quo_No.Trim() + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Quo_Work_Request(Form.frmRate_Quotation_2 _frm, string sArg_Quo_No)
        {
            //=====
            string sqlText = "";
            string sCustoms_CHK = "", sTruck_CHK = "", sInsu_CHK = "", sDOC_CHK = "", sPacking_CHK = "", sCFS_CHK = "";
            string sMAIL_0_CHK = "", sMAIL_1_CHK = "", sMAIL_2_CHK = "", sMAIL_3_CHK = "", sMAIL_4_CHK = "";

            if (_frm.chk_Customs.Checked == true) sCustoms_CHK = "Y";
            if (_frm.chk_Truck_Arrange.Checked == true) sTruck_CHK = "Y";
            if (_frm.chk_Insurance.Checked == true) sInsu_CHK = "Y";
            if (_frm.chk_Doc_Create.Checked == true) sDOC_CHK = "Y";
            if (_frm.chk_Packing.Checked == true) sPacking_CHK = "Y";
            if (_frm.chk_cfs.Checked == true) sCFS_CHK = "Y";
            if (_frm.chk_M_Booking.Checked == true) sMAIL_0_CHK = "Y";
            if (_frm.chk_M_Pre_Alert.Checked == true) sMAIL_1_CHK = "Y";
            if (_frm.chk_M_Arrival_Notics.Checked == true) sMAIL_2_CHK = "Y";
            if (_frm.chk_M_DO.Checked == true) sMAIL_3_CHK = "Y";
            if (_frm.chk_M_SSR_Report.Checked == true) sMAIL_4_CHK = "Y";


            sqlText = "INSERT INTO F_SL_QUO_WORK_REQUEST ( QUO_NO,  CUST_ID,       CUSTOMS_CHK,  CUSTOMS,   CUSTOMS_COMP, TRUCK_CHK, " +
                                                         " TRUCK,       TRUCK_COMP,    INSU_CHK,     INSU,      INSU_COMP,    DOC_CHK, " +
                                                         " PACKING_CHK, PACKING_COMP,  CFS_CHK,      CFS_COMP,  MAIL_0_CHK,   MAIL_1_CHK, " +
                                                         " MAIL_2_CHK,  MAIL_3_CHK,    MAIL_4_CHK ) " +
                                                         " VALUES ( " +
                                                         "'" + sArg_Quo_No.Trim() + "'" + " , " +
                                                         "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                                                         "'" + sCustoms_CHK + "'" + " , " +
                                                         "'" + _frm.pop_Customs.Text.Trim() + "'" + " , " +
                                                         "'" + _frm.txt_Customs_Name.Text.Trim() + "'" + " , " +
                                                         "'" + sTruck_CHK + "'" + " , " +
                                                         "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                                                         "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +
                                                         "'" + sInsu_CHK + "'" + " , " +
                                                         "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +
                                                         "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +
                                                         "'" + sDOC_CHK + "'" + " , " +
                                                         "'" + sPacking_CHK + "'" + " , " +
                                                         "'" + _frm.txt_Packing_Comp.Text.Trim() + "'" + " , " +
                                                         "'" + sCFS_CHK + "'" + " , " +
                                                         "'" + _frm.txt_CFS_Comp.Text.Trim() + "'" + " , " +
                                                         "'" + sMAIL_0_CHK + "'" + " , " +
                                                         "'" + sMAIL_1_CHK + "'" + " , " +
                                                         "'" + sMAIL_2_CHK + "'" + " , " +
                                                         "'" + sMAIL_3_CHK + "'" + " , " +
                                                         "'" + sMAIL_4_CHK + "'" +
                                                         " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_Quo_Work_Request(Form.frmRate_Quotation_2 _frm)
        {
            //=====
            string sqlText = "";
            string sCustoms_CHK = "", sTruck_CHK = "", sInsu_CHK = "", sDOC_CHK = "", sPacking_CHK = "", sCFS_CHK = "";
            string sMAIL_0_CHK = "", sMAIL_1_CHK = "", sMAIL_2_CHK = "", sMAIL_3_CHK = "", sMAIL_4_CHK = "";

            if (_frm.chk_Customs.Checked == true) sCustoms_CHK = "Y";
            if (_frm.chk_Truck_Arrange.Checked == true) sTruck_CHK = "Y";
            if (_frm.chk_Insurance.Checked == true) sInsu_CHK = "Y";
            if (_frm.chk_Doc_Create.Checked == true) sDOC_CHK = "Y";
            if (_frm.chk_Packing.Checked == true) sPacking_CHK = "Y";
            if (_frm.chk_cfs.Checked == true) sCFS_CHK = "Y";
            if (_frm.chk_M_Booking.Checked == true) sMAIL_0_CHK = "Y";
            if (_frm.chk_M_Pre_Alert.Checked == true) sMAIL_1_CHK = "Y";
            if (_frm.chk_M_Arrival_Notics.Checked == true) sMAIL_2_CHK = "Y";
            if (_frm.chk_M_DO.Checked == true) sMAIL_3_CHK = "Y";
            if (_frm.chk_M_SSR_Report.Checked == true) sMAIL_4_CHK = "Y";

            sqlText = "UPDATE F_SL_QUO_WORK_REQUEST SET " +
                                                    " CUST_ID = " + "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                                                    " CUSTOMS_CHK = " + "'" + sCustoms_CHK + "'" + " , " +
                                                    " CUSTOMS = " + "'" + _frm.pop_Customs.Text.Trim() + "'" + " , " +
                                                    " CUSTOMS_COMP = " + "'" + _frm.txt_Customs_Name.Text.Trim() + "'" + " , " +
                                                    " TRUCK_CHK = " + "'" + sTruck_CHK + "'" + " , " +
                                                    " TRUCK = " + "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                                                    " TRUCK_COMP = " + "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +
                                                    " INSU_CHK = " + "'" + sInsu_CHK + "'" + " , " +
                                                    " INSU = " + "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +
                                                    " INSU_COMP = " + "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +
                                                    " DOC_CHK = " + "'" + sDOC_CHK + "'" + " , " +
                                                    " PACKING_CHK = " + "'" + sPacking_CHK + "'" + " , " +
                                                    " PACKING_COMP = " + "'" + _frm.txt_Packing_Comp.Text.Trim() + "'" + " , " +
                                                    " CFS_CHK = " + "'" + sCFS_CHK + "'" + " , " +
                                                    " CFS_COMP = " + "'" + _frm.txt_CFS_Comp.Text.Trim() + "'" + " , " +
                                                    " MAIL_0_CHK = " + "'" + sMAIL_0_CHK + "'" + " , " +
                                                    " MAIL_1_CHK = " + "'" + sMAIL_1_CHK + "'" + " , " +
                                                    " MAIL_2_CHK = " + "'" + sMAIL_2_CHK + "'" + " , " +
                                                    " MAIL_3_CHK = " + "'" + sMAIL_3_CHK + "'" + " , " +
                                                    " MAIL_4_CHK = " + "'" + sMAIL_4_CHK + "'" +
                                                    " WHERE QUO_NO = " + "'" + _frm.txt_Quotation_No.Text.Trim() + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_Quo_Work_Request(string sArg_Quo_No)
        {
            //=====
            string sqlText = "";

            sqlText = "DELETE FROM F_SL_QUO_WORK_REQUEST WHERE QUO_NO = " + "'" + sArg_Quo_No.Trim() + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }



    }
}
