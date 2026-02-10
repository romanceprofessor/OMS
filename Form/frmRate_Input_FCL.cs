using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

using DevExpress.XtraEditors;

using OMS.SQL;
using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmRate_Input_FCL : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_1 = new DataTable();
        DataTable dt_2 = new DataTable();
        DataTable dt_3 = new DataTable();
        DataTable dt_4 = new DataTable();

        DataTable _tbl_T_1 = new DataTable();

        public frmRate_Input_FCL()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            grd_List_T_1.DataSource = CreateTable_T_1();
        }

        private DataTable CreateTable_T_1()
        {
            //=====
            _tbl_T_1.Columns.Add("rate_no", typeof(string));
            _tbl_T_1.Columns.Add("seq", typeof(string));
            _tbl_T_1.Columns.Add("liner_code", typeof(string));
            _tbl_T_1.Columns.Add("liner_name", typeof(string));
            _tbl_T_1.Columns.Add("l_sales_id", typeof(string));
            _tbl_T_1.Columns.Add("l_sales_name", typeof(string));
            _tbl_T_1.Columns.Add("pol_code", typeof(string));
            _tbl_T_1.Columns.Add("pol_name", typeof(string));
            _tbl_T_1.Columns.Add("ts_1_code", typeof(string));
            _tbl_T_1.Columns.Add("ts_2_code", typeof(string));
            _tbl_T_1.Columns.Add("pod_code", typeof(string));
            _tbl_T_1.Columns.Add("pod_name", typeof(string));
            _tbl_T_1.Columns.Add("c20", typeof(string));
            _tbl_T_1.Columns.Add("c40", typeof(string));
            _tbl_T_1.Columns.Add("c40h", typeof(string));

            return _tbl_T_1;
        }

        private void pop_POL_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POL SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void form_Clear()
        {
            //=====
            pop_POL_ID.Focus();

            pop_Liner.Text = ""; txt_Liner_Name.Text = ""; pop_SalesMan_ID.Text = ""; txt_SalesMan_Name.Text = "";
            pop_POL_ID.Text = ""; txt_POL_Name.Text = ""; pop_POD_ID.Text = ""; txt_POD_Name.Text = ""; 
            pop_TS_1_ID.Text = ""; txt_TS_1_Name.Text = ""; pop_TS_2_ID.Text = ""; txt_TS_2_Name.Text = "";
            txt_Cnt_20FT.Text = ""; txt_Cnt_40FT.Text = ""; txt_Cnt_40HC.Text = "";
            mem_Remarks.Text = ""; DT_Exp_Start.Text = ""; DT_Exp_End.Text = ""; txt_SC_Num.Text = "";
            rad_Liner.Checked = false; rad_PTN.Checked = false; rad_Console.Checked = false;
            pop_PTN_ID.Text = ""; txt_PTN_Name.Text = ""; pop_Console_ID.Text = ""; txt_Console_Name.Text = "";
            txt_WriteBy.Text = ""; txt_WriteDate.Text = "";
            rad_DRY.Checked = true;

            Common.grid_Clear(grd_List_T_1, _tbl_T_1);
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle, iRowHandle_1;
            string sRate_No, sSeq, sLiner_Code, sLiner_Name, sSales_ID, sSales_Name, sPOL_Code, sPOL_Name, sTS_1_Code, sTS_1_Name, sTS_2_Code, sTS_2_Name;
            string sPOD_Code, sPOD_Name, sC20, sC40, sC40H;
            
            //=====
            if (txt_Rate_Number.Text.Trim() == "")
            {
                XtraMessageBox.Show("선사 Rate No. 를 입력 하십시요...!\0\0\0\0\0", "[ Information ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            //=====
            SqlDataReader dr_1 = null;

            //====
            form_Clear();
            Application.DoEvents();

            //=====
            dr_1 = f_om_rate.get_Rate_FCL(txt_Rate_Number.Text.Trim());
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sRate_No = dr_1["RATE_NUMBER"].ToString().Trim();
                    sSeq = dr_1["SEQ"].ToString().Trim();
                    sLiner_Code = dr_1["LINER_ID"].ToString().Trim();
                    sLiner_Name = dr_1["LINER_NAME"].ToString().Trim();
                    sSales_ID = dr_1["L_SALES_ID"].ToString().Trim();
                    sSales_Name = dr_1["L_SALESMAN"].ToString().Trim();
                    sPOL_Code = dr_1["POL_ID"].ToString().Trim();
                    sPOL_Name = dr_1["POL_NAME"].ToString().Trim();
                    sTS_1_Code = dr_1["TS_1_CODE"].ToString().Trim();
                    sTS_1_Name = dr_1["TS_1_NAME"].ToString().Trim();
                    sTS_2_Code = dr_1["TS_2_CODE"].ToString().Trim();
                    sTS_2_Name = dr_1["TS_2_NAME"].ToString().Trim();
                    sPOD_Code = dr_1["POD_ID"].ToString().Trim();
                    sPOD_Name = dr_1["POD_NAME"].ToString().Trim();
                    sC20 = dr_1["CNTR_20FT"].ToString().Trim();
                    sC40 = dr_1["CNTR_40FT"].ToString().Trim();
                    sC40H = dr_1["CNTR_40HC"].ToString().Trim();
                   
                    //=====
                    grd_List_T_1_View.AddNewRow();
                    iRowHandle = grd_List_T_1_View.GetRowHandle(grd_List_T_1_View.DataRowCount);

                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "rate_no", sRate_No);
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "seq", sSeq);
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "liner_code", sLiner_Code);
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "liner_name", sLiner_Name);
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "l_sales_id", sSales_ID);
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "l_sales_name", sSales_Name);
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "pol_code", sPOL_Code);
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "pol_name", sPOL_Name);
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "ts_1_code", sTS_1_Code);
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "ts_2_code", sTS_2_Code);
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "pod_code", sPOD_Code);
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "pod_name", sPOD_Name);
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "c20", Common.convert_Number_Format(sC20));
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "c40", Common.convert_Number_Format(sC40));
                    grd_List_T_1_View.SetRowCellValue(iRowHandle, "c40h", Common.convert_Number_Format(sC40H));
                }
            }
            else
            {
                XtraMessageBox.Show("선사 Rate Data 가 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            dr_1.Close();

            if (txt_Seq.Text.Trim() == "" || txt_Seq.Text.Trim() == "001")
            {
                grd_List_T_1_View.RefreshData();
                grd_List_T_1_View.FocusedRowHandle = 0;
            }
            else
            {
                grd_List_T_1_View.RefreshData();

                //===== Seq 차수 확인하기
                for (int i = 0; i <= grd_List_T_1_View.DataRowCount - 1; i++)
                {
                    //=====
                    iRowHandle_1 = grd_List_T_1_View.GetRowHandle(i);
                    sSeq = grd_List_T_1_View.GetRowCellValue(iRowHandle_1, "seq").ToString();

                    if (txt_Seq.Text.Trim() == sSeq)
                    {
                        grd_List_T_1_View.FocusedRowHandle = i;
                        break;
                    }
                }
            }

            //=====
            grd_List_T_1_View_Click(null, null);



           






            //return;

            ////=====
            //string sArg_Rate_Number = null;
            //Boolean bResult;

            ////=====
            //sArg_Rate_Number = txt_Rate_Number.Text.Trim();

            //if (sArg_Rate_Number.Trim() != "")
            //{
            //    bResult = Rate_Search_FCL(sArg_Rate_Number);
            //    if (bResult == false)
            //    {
            //        XtraMessageBox.Show("선사 Rate Data 가 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            //    }
            //}
            //else
            //{
            //    XtraMessageBox.Show("선사 Rate Number 를 입력 하십시요...!\0\0\0\0\0", "[ Information ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            //    txt_Rate_Number.Focus();
            //}
        }

        //public Boolean Rate_Search_FCL(string sArg_Rate_Number)
        //{
        //    //=====
        //    string sDT_Exp_Start = "", sDT_Exp_End = "";
        //    string sContainer_Type = "", sWrittenBy = "", sWriteDate = "";

        //    //=====
        //    dt_1 = f_om_rate.search_Rate_FCL(sArg_Rate_Number);
        //    if (dt_1.Rows.Count > 0)
        //    {
        //        pop_POL_ID.Text = dt_1.Rows[0]["POL_ID"].ToString().Trim();
        //        txt_POL_Name.Text = dt_1.Rows[0]["POL_NAME"].ToString().Trim();
        //        pop_POD_ID.Text = dt_1.Rows[0]["POD_ID"].ToString().Trim();
        //        txt_POD_Name.Text = dt_1.Rows[0]["POD_NAME"].ToString().Trim();
        //        pop_Liner.Text = dt_1.Rows[0]["LINER_ID"].ToString().Trim();
        //        txt_Liner_Name.Text = dt_1.Rows[0]["LINER_NAME"].ToString().Trim();
        //        pop_SalesMan_ID.Text = dt_1.Rows[0]["L_SALES_ID"].ToString().Trim();
        //        txt_SalesMan_Name.Text = dt_1.Rows[0]["L_SALESMAN"].ToString().Trim();
        //        txt_Cnt_20FT.Text = dt_1.Rows[0]["CNTR_20FT"].ToString().Trim();
        //        txt_Cnt_40FT.Text = dt_1.Rows[0]["CNTR_40FT"].ToString().Trim();
        //        txt_Cnt_40HC.Text = dt_1.Rows[0]["CNTR_40HC"].ToString().Trim();
        //        sContainer_Type = dt_1.Rows[0]["CNTR_TYPE"].ToString().Trim();
        //        mem_Remarks.Text = dt_1.Rows[0]["REMARKS"].ToString().Trim();
        //        sDT_Exp_Start = dt_1.Rows[0]["EXP_START_DT"].ToString().Trim();
        //        sDT_Exp_End = dt_1.Rows[0]["EXP_END_DT"].ToString().Trim();
        //        txt_SC_Num.Text = dt_1.Rows[0]["SC_NUMBER"].ToString().Trim();

        //        if (dt_1.Rows[0]["RATE_KIND"].ToString().Trim() == "D") rad_Liner.Checked = true;
        //        if (dt_1.Rows[0]["RATE_KIND"].ToString().Trim() == "P") rad_PTN.Checked = true;

        //        pop_PTN_ID.Text = dt_1.Rows[0]["PARTNER_ID"].ToString().Trim();
        //        txt_PTN_Name.Text = dt_1.Rows[0]["PARTNER_NAME"].ToString().Trim();

        //        sWrittenBy = dt_1.Rows[0]["W_ID"].ToString().Trim();
        //        sWriteDate = dt_1.Rows[0]["INPUT_DATE"].ToString().Trim();

        //        //=====
        //        switch (sContainer_Type)
        //        {
        //            case "R":
        //                rad_DRY.Checked = true;
        //                break;
        //            case "G":
        //                rad_RF.Checked = true;
        //                break;
        //        }

        //        //=====
        //        if (sDT_Exp_Start.Trim() == "") DT_Exp_Start.EditValue = "";
        //        else DT_Exp_Start.EditValue = DateTime.ParseExact(sDT_Exp_Start, "yyyyMMdd", null);

        //        if (sDT_Exp_End.Trim() == "") DT_Exp_End.EditValue = "";
        //        else DT_Exp_End.DateTime = DateTime.ParseExact(sDT_Exp_End, "yyyyMMdd", null);

        //        //=====
        //        if (txt_Cnt_20FT.Text.Trim() != "") txt_Cnt_20FT.Text = string.Format("{0:#,###}", Convert.ToDouble(txt_Cnt_20FT.Text));
        //        if (txt_Cnt_40FT.Text != "") txt_Cnt_40FT.Text = string.Format("{0:#,###}", Convert.ToDouble(txt_Cnt_40FT.Text));
        //        if (txt_Cnt_40HC.Text != "") txt_Cnt_40HC.Text = string.Format("{0:#,###}", Convert.ToDouble(txt_Cnt_40HC.Text));

        //        if (sWrittenBy != "") txt_WriteBy.Text = f_co_user.Get_USER_K_Name(sWrittenBy);
        //        if (sWriteDate != "") txt_WriteDate.Text = Common.convert_8_DateTime(sWriteDate);

        //        dt_1.Dispose();
        //        return true;
        //    }
        //    else
        //    {
        //        dt_1.Dispose();
        //        return false;
        //    }
        //}

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = null;
            string sRate_Number = "", sSeq = "";
            string sExp_Start = "", sExp_End = "";
            string sCnt_20FT = "", sCnt_40FT = "", sCnt_40HC = "";
            string sRad_NTR_TYPE = "", sRate_Kind = "";

            //====
            SqlDataReader dr_1;

            //=====
            sRate_Number = txt_Rate_Number.Text.Trim();
            sSeq = txt_Seq.Text.Trim();

            //=====
            sExp_Start = DT_Exp_Start.Text.Replace("-", "").Replace("_", "");
            sExp_End = DT_Exp_End.Text.Replace("-", "").Replace("_", "");

            //=====
            if (pop_Liner.Text.Trim() == "" || pop_SalesMan_ID.Text.Trim() == "" || pop_POL_ID.Text.Trim() == "" || pop_POD_ID.Text.Trim() == "" || sExp_Start == "" || sExp_End == "")
            {
                XtraMessageBox.Show("저장 조건이 충분하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (rad_Liner.Checked == false && rad_PTN.Checked == false && rad_Console.Checked == false)
            {
                XtraMessageBox.Show("Rate 획득 방법을 선택하여 주십시요...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (rad_PTN.Checked == true && pop_PTN_ID.Text.Trim() == "")
            {
                XtraMessageBox.Show("Rate 획득 Partner Code 를 입력하여 주십시요...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (rad_Console.Checked == true && pop_Console_ID.Text.Trim() == "")
            {
                XtraMessageBox.Show("Rate 획득 Console Code 를 입력하여 주십시요...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (rad_Liner.Checked == true && (pop_PTN_ID.Text.Trim() != "" || pop_Console_ID.Text != ""))
            {
                XtraMessageBox.Show("입력 오류 입니다(Partner ID)...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                pop_PTN_ID.Text = "";
                txt_PTN_Name.Text = "";
                return;
            }

            //=====
            sCnt_20FT = txt_Cnt_20FT.Text.Replace(",", "");
            sCnt_40FT = txt_Cnt_40FT.Text.Replace(",", "");
            sCnt_40HC = txt_Cnt_40HC.Text.Replace(",", "");

            //=====
            if (rad_DRY.Checked == true) sRad_NTR_TYPE = "R";
            else if (rad_RF.Checked == true) sRad_NTR_TYPE = "G";

            if (rad_Liner.Checked == true) sRate_Kind = "D";
            if (rad_PTN.Checked == true) sRate_Kind = "P";
            if (rad_Console.Checked == true) sRate_Kind = "C";

            //=====
            if (sRate_Number == "" && sSeq == "")
            {
                //===== save
                DialogResult sYesNo = XtraMessageBox.Show("저장 하시겠습니까...?\0\0\0\0\0", "[ 신규 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                sRate_Number = f_co_set_no.getSetNo_1("RATE");

                sResult = f_om_rate.save_Rate_FCL(sRate_Number, "001",
                                                  pop_POL_ID.Text.Trim().Replace("'", "`"),      txt_POL_Name.Text.Trim().Replace("'", "`"),
                                                  pop_TS_1_ID.Text.Trim().Replace("'", "`"), txt_TS_1_Name.Text.Trim().Replace("'", "`"),
                                                  pop_TS_2_ID.Text.Trim().Replace("'", "`"), txt_TS_2_Name.Text.Trim().Replace("'", "`"),
                                                  pop_POD_ID.Text.Trim().Replace("'", "`"),      txt_POD_Name.Text.Trim().Replace("'", "`"), 
                                                  pop_Liner.Text.Trim().Replace("'", "`"),       txt_Liner_Name.Text.Trim().Replace("'", "`"), 
                                                  pop_SalesMan_ID.Text.Trim().Replace("'", "`"), txt_SalesMan_Name.Text.Trim().Replace("'", "`"), 
                                                  sCnt_20FT,  sCnt_40FT,                         sCnt_40HC, sRad_NTR_TYPE,  sExp_Start,  sExp_End, 
                                                  txt_SC_Num.Text.Trim(),                        sRate_Kind, pop_PTN_ID.Text.Trim(), txt_PTN_Name.Text.Trim(), 
                                                  pop_Console_ID.Text.Trim(),                    txt_Console_Name.Text.Trim(),
                                                  mem_Remarks.Text.Trim().Replace("'", "`"),     Common.comVarUserDate);

                txt_Rate_Number.Text = sRate_Number;
                txt_Seq.Text = "001";

                //=====
                cmd_Search_Click(null, null);

                Application.DoEvents();

                XtraMessageBox.Show("Save Completed...!\0\0\0\0\0", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                //===== update
                dr_1 = f_om_rate.get_Rate_FCL(sRate_Number, sSeq);
                if (dr_1.HasRows)
                {
                    //===== Update
                    DialogResult sYesNo = XtraMessageBox.Show("수정 하시겠습니까...?\0\0\0\0\0", "[ 수정 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                        return;

                    //===== 일단은 Delete
                    sResult = f_om_rate.delete_FCL_Rate(txt_Rate_Number.Text.Trim(), sSeq);

                    //===== 다시 저장 Save
                    sResult = f_om_rate.save_Rate_FCL(sRate_Number, sSeq,
                                                      pop_POL_ID.Text.Trim().Replace("'", "`"), txt_POL_Name.Text.Trim().Replace("'", "`"),
                                                      pop_TS_1_ID.Text.Trim().Replace("'", "`"), txt_TS_1_Name.Text.Trim().Replace("'", "`"),
                                                      pop_TS_2_ID.Text.Trim().Replace("'", "`"), txt_TS_2_Name.Text.Trim().Replace("'", "`"),
                                                      pop_POD_ID.Text.Trim().Replace("'", "`"), txt_POD_Name.Text.Trim().Replace("'", "`"),
                                                      pop_Liner.Text.Trim().Replace("'", "`"), txt_Liner_Name.Text.Trim().Replace("'", "`"),
                                                      pop_SalesMan_ID.Text.Trim().Replace("'", "`"), txt_SalesMan_Name.Text.Trim().Replace("'", "`"),
                                                      sCnt_20FT, sCnt_40FT, sCnt_40HC, sRad_NTR_TYPE, sExp_Start, sExp_End,
                                                      txt_SC_Num.Text.Trim(), sRate_Kind, pop_PTN_ID.Text.Trim(), txt_PTN_Name.Text.Trim(),
                                                      pop_Console_ID.Text.Trim(), txt_Console_Name.Text.Trim(),
                                                      mem_Remarks.Text.Trim().Replace("'", "`"), Common.comVarUserDate);

                    //=====
                    cmd_Search_Click(null, null);

                    Application.DoEvents();

                    XtraMessageBox.Show("Up-Date Completed...!\0\0\0\0\0", "[ 수정 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    XtraMessageBox.Show("Liner Rate Data 가 존재하지 않거나, 수정 조건이 맞지 않습니다...?\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);

                    //===== Form Clear
                    form_Clear();
                }
                dr_1.Close();



                //if (f_om_rate.check_Data(sRate_Number, "FCL") == "Y")
                //{
                //    //===== Update
                //    DialogResult sYesNo = XtraMessageBox.Show("수정 하시겠습니까...?\0\0\0\0\0", "[ 수정 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                //    if (sYesNo.ToString() == "Cancel")
                //        return;

                //    //===== 일단은 Delete
                //    sResult = f_om_rate.delete_Rate(txt_Rate_Number.Text.Trim(), "FCL");

                //    //===== 다시 저장 Save
                //    sResult = f_om_rate.save_Rate_FCL(sRate_Number,
                //                                      pop_POL_ID.Text.Trim().Replace("'", "`"),       txt_POL_Name.Text.Trim().Replace("'", "`"),
                //                                      pop_POD_ID.Text.Trim().Replace("'", "`"),       txt_POD_Name.Text.Trim().Replace("'", "`"),
                //                                      pop_Liner.Text.Trim().Replace("'", "`"),        txt_Liner_Name.Text.Trim().Replace("'", "`"),
                //                                      pop_SalesMan_ID.Text.Trim().Replace("'", "`"),  txt_SalesMan_Name.Text.Trim().Replace("'", "`"),
                //                                      sCnt_20FT, sCnt_40FT, sCnt_40HC, sRad_NTR_TYPE, sExp_Start, sExp_End,
                //                                      txt_SC_Num.Text.Trim(),                         sRate_Kind, pop_PTN_ID.Text.Trim(), txt_PTN_Name.Text.Trim(), 
                //                                      mem_Remarks.Text.Trim().Replace("'", "`"),      Common.comVarUserDate);

                //    txt_Rate_Number.Text = sRate_Number;

                //    //=====
                //    Rate_Search_FCL(sRate_Number);

                //    Application.DoEvents();

                //    XtraMessageBox.Show("Up-Date Completed...!\0\0\0\0\0", "[ Up-Date ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                //}
                //else
                //{
                //    //===== 
                //    XtraMessageBox.Show("Liner Rate Data 가 존재하지 않습니다...?\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);

                //    //===== Form Clear
                //    form_Clear();

                //    txt_Rate_Number.Text = "";
                //}
            }

        }

        private void pop_Liner_Enter(object sender, EventArgs e)
        {
            pop_Liner.Properties.PopupControl = pop_Help1;
        }
        private void pop_Liner_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_customer.get_Customer("", "LINER");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Liner_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Liner.Text == "")
            {
                txt_Liner_Name.Text = "";
                return;
            }
            else
            {
                pop_SalesMan_ID.Focus();
            }

            dt_1 = f_co_customer.get_Customer(pop_Liner.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Liner_Name.Text = dt_1.Rows[0]["cust_ename"].ToString().Trim();

                dt_2 = f_co_cust_1.get_CUST_1(pop_Liner.Text.Trim());
                if (dt_2.Rows.Count > 0)
                {
                    pop_SalesMan_ID.Text = dt_2.Rows[0]["seq"].ToString().Trim();
                    txt_SalesMan_Name.Text = dt_2.Rows[0]["pic_name"].ToString().Trim();
                }
                else
                {
                    pop_SalesMan_ID.Text = "";
                    txt_SalesMan_Name.Text = "";
                }
            }
            else
            {
                XtraMessageBox.Show("Liner Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Liner_Name.Text = "";
                pop_Liner.Text = "";
                //pop_Liner.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_POL_ID_Enter(object sender, EventArgs e)
        {
            pop_POL_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_POL_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POL_ID.Text == "")
            {
                txt_POL_Name.Text = "";
                return;
            }


            dt_1 = f_co_sea_port.get_SEA_Port(pop_POL_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_POL_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("POL Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_POL_Name.Text = "";
                pop_POL_ID.Text = "";
                //pop_POL_ID.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_POL_ID_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_POL_ID.Text == "")
                {
                    txt_POL_Name.Text = "";
                    return;
                }


                dt_1 = f_co_sea_port.get_SEA_Port(pop_POL_ID.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POL_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //pop_POD.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_POL_Name.Text = "";
                    pop_POL_ID.Text = "";
                    //pop_POL_ID.Focus();
                }
                dt_1.Dispose();
            }
        }

        private void grd_Help1_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sCode = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_Help1_View.FocusedRowHandle;
            if (rowHandle >= 0)
                sCode = grd_Help1_View.GetRowCellValue(rowHandle, col_CODE1).ToString().Trim();

            //=====
            switch (lbl_Title.Text.Trim())
            {
                case "[ POL SEA PORT CODE ]": { pop_POL_ID.Text = sCode; break; }
                case "[ POD SEA PORT CODE ]": { pop_POD_ID.Text = sCode; break; }
                case "[ T/S 1 SEA PORT CODE ]": { pop_TS_1_ID.Text = sCode; break; }
                case "[ T/S 2 SEA PORT CODE ]": { pop_TS_2_ID.Text = sCode; break; }
                case "[ CUSTOMER CODE ]": { pop_Liner.Text = sCode; break; }
                case "[ PARTNER CODE ]": { pop_PTN_ID.Text = sCode; break; }
                case "[ LINER SALESMAN CODE ]": { pop_SalesMan_ID.Text = sCode; break; }
                case "[ CONSOLE CODE ]": { pop_Console_ID.Text = sCode; break; }

                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Help1.OwnerEdit.ClosePopup();
            
            //=====
            dt_1.Dispose();
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ POL SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ T/S 1 SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ T/S 2 SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CUSTOMER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ VIA SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CONSOLE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ LINER SALESMAN CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ PARTNER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }

                    default: { break; }
                }
            }

            if (e.KeyCode == Keys.Down)
            {
                grd_Help1_View.Focus();
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_Key, string sArg_Flag)
        {
            switch (sArg_Flag)
            {
                case "TWO":
                    //=====
                    DataRow[] dr_Imsi_1 = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_2 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_1.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_1.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "THREE":
                    //=====
                    DataRow[] dr_Imsi_2 = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_3 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_2.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_2.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;
            }
        }

        private void pop_SalesMan_ID_Enter(object sender, EventArgs e)
        {
            pop_SalesMan_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_SalesMan_ID_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_SalesMan_ID.Text == "")
                {
                    txt_SalesMan_Name.Text = "";
                    return;
                }

                dt_1 = f_co_cust_1.get_Liner_SalesMan(pop_Liner.Text.Trim(), pop_SalesMan_ID.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_SalesMan_Name.Text = dt_1.Rows[0]["PIC_NAME"].ToString();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_SalesMan_Name.Text = "";
                    pop_SalesMan_ID.Text = "";
                }
                dt_1.Dispose();
            }
        }

        private void pop_SalesMan_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_cust_1.get_Liner_SalesMan(pop_Liner.Text.Trim());
            grd_Help1_View.Columns[0].FieldName = "seq";
            grd_Help1_View.Columns[1].FieldName = "pic_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ LINER SALESMAN CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_SalesMan_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_SalesMan_ID.Text == "")
            {
                txt_SalesMan_Name.Text = "";
                return;
            }

            dt_1 = f_co_cust_1.get_Liner_SalesMan(pop_Liner.Text.Trim(), pop_SalesMan_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_SalesMan_Name.Text = dt_1.Rows[0]["PIC_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("SalesMan Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_SalesMan_Name.Text = "";
                pop_SalesMan_ID.Text = "";
            }
            dt_1.Dispose();
        }

        private void pop_POD_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POD_ID.Properties.PopupControl = pop_Help1;
        }
        private void pop_POD_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POD SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_POD_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POD_ID.Text == "")
            {
                txt_POD_Name.Text = "";
                return;
            }

            //=====
            dt_1 = f_co_sea_port.get_SEA_Port(pop_POD_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_POD_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("POD Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_POD_Name.Text = "";
                pop_POD_ID.Text = "";
            }
            dt_1.Dispose();
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "", sCHK;

            //=====
            SqlDataReader dr_1;

            //=====
            if (chk_Deleted_OPT.Checked == true)
            {
                if (txt_Rate_Number.Text.Trim() != "")
                {
                    //=====
                    dr_1 = f_om_rate.get_Rate_FCL(txt_Rate_Number.Text.Trim());
                    if (dr_1.HasRows)
                        sCHK = "삭제가능";
                    else
                        sCHK = "";

                    dr_1.Close();

                    //=====
                    if (sCHK == "삭제가능")
                    {
                        DialogResult sYesNo = XtraMessageBox.Show("동일 Rate No. 모두 삭제 하시겠습니까...?\0\0\0\0\0", "[ 삭제 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                        if (sYesNo.ToString() == "Cancel")
                            return;

                        sResult = f_om_rate.delete_FCL_Rate(txt_Rate_Number.Text.Trim());

                        sResult = f_om_rate_remark.delete_Rate_Remark(txt_Rate_Number.Text.Trim());

                        txt_Rate_Number.Text = "";
                        txt_Seq.Text = "";

                        form_Clear();
                    }
                    else
                    {
                        XtraMessageBox.Show("Rate Data 가 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                else
                {
                    XtraMessageBox.Show("선사 Rate No. 를 입력 하십시요...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                //=====
                if (txt_Rate_Number.Text.Trim() != "" && txt_Seq.Text.Trim() != "")
                {
                    //=====
                    dr_1 = f_om_rate.get_Rate_FCL(txt_Rate_Number.Text.Trim(), txt_Seq.Text.Trim());
                    if (dr_1.HasRows)
                        sCHK = "삭제가능";
                    else
                        sCHK = "";

                    dr_1.Close();

                    //=====
                    if (sCHK == "삭제가능")
                    {
                        DialogResult sYesNo = XtraMessageBox.Show("삭제 하시겠습니까...?\0\0\0\0\0", "[ 삭제 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                        if (sYesNo.ToString() == "Cancel")
                            return;

                        sResult = f_om_rate.delete_FCL_Rate(txt_Rate_Number.Text.Trim(), txt_Seq.Text.Trim());

                        txt_Rate_Number.Text = "";
                        txt_Seq.Text = "";

                        form_Clear();
                    }
                    else
                    {
                        XtraMessageBox.Show("Rate Data 가 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                else
                {
                    XtraMessageBox.Show("선사 Rate No. 를 입력 하십시요...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void pop_PTN_ID_Enter(object sender, EventArgs e)
        {
            //======
            pop_PTN_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_PTN_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_PTN_ID.Text == "")
            {
                txt_PTN_Name.Text = "";
                return;
            }
            else
            {
                mem_Remarks.Focus();
            }

            dt_1 = f_co_customer.get_Customer(pop_PTN_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_PTN_Name.Text = dt_1.Rows[0]["cust_ename"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Partner Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_PTN_Name.Text = "";
                pop_PTN_ID.Text = "";
                //pop_Liner.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_PTN_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("", "CUSTOMER_MASTER_HOUSE");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ PARTNER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            Keys key = keyData;

            switch (key)
            {
                case Keys.F3:
                    if ((keyData) != 0)
                    {
                        cmd_Save_Click(null, null);
                        return true;
                    }
                    break;
            }

            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void txt_Cnt_20FT_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_Cnt_40FT_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_Cnt_40HC_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void form_Clear_1()
        {
            //=====
            pop_Liner.Text = ""; txt_Liner_Name.Text = ""; pop_SalesMan_ID.Text = ""; txt_SalesMan_Name.Text = "";
            pop_POL_ID.Text = ""; txt_POL_Name.Text = ""; pop_POD_ID.Text = ""; txt_POD_Name.Text = "";
            pop_TS_1_ID.Text = ""; txt_TS_1_Name.Text = ""; pop_TS_2_ID.Text = ""; txt_TS_2_Name.Text = "";
            txt_Cnt_20FT.Text = ""; txt_Cnt_40FT.Text = ""; txt_Cnt_40HC.Text = "";
            mem_Remarks.Text = ""; DT_Exp_Start.Text = ""; DT_Exp_End.Text = ""; txt_SC_Num.Text = "";
            rad_Liner.Checked = false; rad_PTN.Checked = false; rad_Console.Checked = false;
            pop_PTN_ID.Text = ""; txt_PTN_Name.Text = ""; pop_Console_ID.Text = ""; txt_Console_Name.Text = "";
            txt_WriteBy.Text = ""; txt_WriteDate.Text = "";
            rad_DRY.Checked = true;
        }

        private void cmd_Upload_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            frmRate_Input_FCL_Upload _frm = new frmRate_Input_FCL_Upload();
            _frm.MdiParent = this.MdiParent;
            _frm.Show();
            Application.DoEvents();

            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void grd_List_T_1_View_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sField_Name, sRate_No, sSeq;

            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            form_Clear_1();
            Application.DoEvents();

            //=====
            iRowHandle = grd_List_T_1_View.FocusedRowHandle;
            sField_Name = grd_List_T_1_View.FocusedColumn.FieldName;

            if (iRowHandle >= 0)
            {
                //=====
                sRate_No = grd_List_T_1_View.GetRowCellValue(iRowHandle, "rate_no").ToString();
                sSeq = grd_List_T_1_View.GetRowCellValue(iRowHandle, "seq").ToString();

                //=====
                dr_1 = f_om_rate.get_Rate_FCL(sRate_No, sSeq);
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        //=====
                        txt_Seq.Text = dr_1["SEQ"].ToString().Trim();
                        pop_Liner.Text = dr_1["LINER_ID"].ToString().Trim();
                        txt_Liner_Name.Text = dr_1["LINER_NAME"].ToString().Trim();
                        pop_SalesMan_ID.Text = dr_1["L_SALES_ID"].ToString().Trim();
                        txt_SalesMan_Name.Text = dr_1["L_SALESMAN"].ToString().Trim();
                        pop_POL_ID.Text = dr_1["POL_ID"].ToString().Trim();
                        txt_POL_Name.Text = dr_1["POL_NAME"].ToString().Trim();
                        pop_TS_1_ID.Text = dr_1["TS_1_CODE"].ToString().Trim();
                        txt_TS_1_Name.Text = dr_1["TS_1_NAME"].ToString().Trim();
                        pop_TS_2_ID.Text = dr_1["TS_2_CODE"].ToString().Trim();
                        txt_TS_2_Name.Text = dr_1["TS_2_NAME"].ToString().Trim();
                        pop_POD_ID.Text = dr_1["POD_ID"].ToString().Trim();
                        txt_POD_Name.Text = dr_1["POD_NAME"].ToString().Trim();
                        txt_Cnt_20FT.Text = Common.convert_Number_Format(dr_1["CNTR_20FT"].ToString().Trim());
                        txt_Cnt_40FT.Text = Common.convert_Number_Format(dr_1["CNTR_40FT"].ToString().Trim());
                        txt_Cnt_40HC.Text = Common.convert_Number_Format(dr_1["CNTR_40HC"].ToString().Trim());

                        switch (dr_1["CNTR_TYPE"].ToString().Trim())
                        {
                            case "R": { rad_DRY.Checked = true; break; }
                            case "G": { rad_RF.Checked = true; break; }
                            default: { rad_DRY.Checked = false; rad_RF.Checked = false; break; }
                        }

                        switch (dr_1["RATE_KIND"].ToString().Trim())
                        {
                            case "D": 
                                { 
                                    rad_Liner.Checked = true; 
                                    break; 
                                }
                            case "P": 
                                { 
                                    rad_PTN.Checked = true;
                                    pop_PTN_ID.Text = dr_1["PARTNER_ID"].ToString().Trim();
                                    txt_PTN_Name.Text = dr_1["PARTNER_NAME"].ToString().Trim();
                                    break; 
                                }
                            case "C": 
                                { 
                                    rad_Console.Checked = true;
                                    pop_Console_ID.Text = dr_1["CONSOLE_ID"].ToString().Trim();
                                    txt_Console_Name.Text = dr_1["CONSOLE_NAME"].ToString().Trim();
                                    break; 
                                }
                            default: 
                                { 
                                    rad_Liner.Checked = false; rad_PTN.Checked = false; rad_Console.Checked = false; 
                                    break; 
                                }
                        }

                        DT_Exp_Start.Text = dr_1["EXP_START_DT"].ToString().Trim();
                        DT_Exp_End.Text = dr_1["EXP_END_DT"].ToString().Trim();

                        txt_SC_Num.Text = dr_1["SC_NUMBER"].ToString().Trim();

                        mem_Remarks.Text = dr_1["REMARKS"].ToString().Trim();
                        if (dr_1["REMARKS"].ToString().Trim() == "")
                        {
                            dr_2 = f_om_rate_remark.get_Rate_Remark(sRate_No);
                            if (dr_2.HasRows)
                            {
                                dr_2.Read();

                                mem_Remarks.Text = dr_2["REMARKS"].ToString().Trim();
                            }
                            dr_2.Close();
                        }

                        txt_WriteBy.Text = dr_1["W_ID"].ToString().Trim();
                        txt_WriteDate.Text = Common.convert_8_DateTime(dr_1["W_DT"].ToString().Trim());
                    }
                }
                dr_1.Close();
            }

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void pop_Console_ID_Enter(object sender, EventArgs e)
        {
            //======
            pop_Console_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Console_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Console_ID.Text == "")
            {
                txt_Console_Name.Text = "";
                return;
            }
            else
            {
                mem_Remarks.Focus();
            }

            dt_1 = f_co_customer.get_Customer(pop_Console_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Console_Name.Text = dt_1.Rows[0]["cust_ename"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Console Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_Console_Name.Text = "";
                pop_Console_ID.Text = "";
                //pop_Liner.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_Console_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("", "CUSTOMER_MASTER_HOUSE");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CONSOLE CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_TS_1_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_TS_1_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_TS_2_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_TS_2_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_TS_1_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_TS_1_ID.Text == "")
            {
                txt_TS_1_Name.Text = "";
                return;
            }

            //=====
            dt_1 = f_co_sea_port.get_SEA_Port(pop_TS_1_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_TS_1_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("T/S Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_TS_1_Name.Text = "";
                pop_TS_1_ID.Text = "";
            }
            dt_1.Dispose();
        }

        private void pop_TS_2_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_TS_2_ID.Text == "")
            {
                txt_TS_2_Name.Text = "";
                return;
            }

            //=====
            dt_1 = f_co_sea_port.get_SEA_Port(pop_TS_2_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_TS_2_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("T/S Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_TS_2_Name.Text = "";
                pop_TS_2_ID.Text = "";
            }
            dt_1.Dispose();
        }

        private void pop_TS_1_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ T/S 1 SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_TS_2_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ T/S 2 SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Console_ID_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                txt_SC_Num.Focus();
        }

        private void pop_PTN_ID_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                txt_SC_Num.Focus();
        }

        private void cmd_Rate_Search_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            if (txt_Rate_Number.Text.Trim() != "")
            {
                frmRate_Search_1 _frm = new frmRate_Search_1();
                _frm.MdiParent = this.MdiParent;
                _frm.Show();

                _frm.txt_Rate_No.Text = txt_Rate_Number.Text.Trim();
                _frm.cmd_Search_Click(null, null);

                Application.DoEvents();
            }
            else
            {
                frmRate_Search_1 _frm = new frmRate_Search_1();
                _frm.MdiParent = this.MdiParent;
                _frm.Show();
            }

            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        


    }
}