using System;
using System.Data;
using System.Data.Sql;
using System.Windows.Forms;
using System.Drawing;

using DevExpress.XtraEditors;
using DevExpress.XtraSplashScreen;

using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.SQL;
using OMS.SQL;

namespace OMS.Form
{
    public partial class frmRate_Input_FCL_Upload : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl_1 = new DataTable();
        DataTable _tbl_T_1 = new DataTable();

        public frmRate_Input_FCL_Upload()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            grd_List_1.DataSource = CreateTable_1();
            grd_List_T_1.DataSource = CreateTable_T_1();
        }

        private DataTable CreateTable_1()
        {
            //=====
            _tbl_1.Columns.Add("pod", typeof(string));
            _tbl_1.Columns.Add("liner", typeof(string));
            _tbl_1.Columns.Add("ts", typeof(string));
            _tbl_1.Columns.Add("c20", typeof(string));
            _tbl_1.Columns.Add("c40", typeof(string));
            _tbl_1.Columns.Add("c40h", typeof(string));

            return _tbl_1;
        }

        private DataTable CreateTable_T_1()
        {
            //=====
            _tbl_T_1.Columns.Add("pod_code", typeof(string));
            _tbl_T_1.Columns.Add("pod_name", typeof(string));
            _tbl_T_1.Columns.Add("liner_code", typeof(string));
            _tbl_T_1.Columns.Add("liner_name", typeof(string));
            _tbl_T_1.Columns.Add("ts_1", typeof(string));
            _tbl_T_1.Columns.Add("ts_2", typeof(string));
            _tbl_T_1.Columns.Add("pol_code", typeof(string));
            _tbl_T_1.Columns.Add("pol_name", typeof(string));
            _tbl_T_1.Columns.Add("c20", typeof(string));
            _tbl_T_1.Columns.Add("c40", typeof(string));
            _tbl_T_1.Columns.Add("c40h", typeof(string));
            _tbl_T_1.Columns.Add("save_check", typeof(string));

            return _tbl_T_1;
        }

        private void pop_SalesMan_ID_Properties_Popup(object sender, EventArgs e)
        {

        }

        private void grd_List_1_View_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.Control && e.KeyCode == Keys.V)
            {
                cmd_Paste_1_Click(null, null);
            }
        }

        private void grd_List_1_MouseHover(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;

            //=====
            if (grd_List_1_View.RowCount == 0)
            {
                Common.grid_Clear(grd_List_1, _tbl_1); Application.DoEvents();

                grd_List_1_View.AddNewRow();
                iRowHandle = grd_List_1_View.GetRowHandle(grd_List_1_View.DataRowCount);
                grd_List_1_View.SetRowCellValue(iRowHandle, "liner", "클릭 하세요.");
                grd_List_1_View.SetRowCellValue(iRowHandle, "ts", "다음 ->");
                grd_List_1_View.SetRowCellValue(iRowHandle, "c20", "Ctrl + V");
            }
        }

        private void cmd_Data_Transfer_1_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle, iPos;
            string sTemp, sTemp_1, sTS, sTS_1, sTS_2, sPOD, sPOD_Code, sPOD_Name, sLiner_Code, sLiner_Name, s20, s40, s40H;

            //=====
            DialogResult sYesNo = XtraMessageBox.Show(" [ 람세스 물류 ] 운임을 포맨 운임 형식으로 변환 하시겠습니까...?\0\0\0\0\0", "[ 변환 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            Common.grid_Clear(grd_List_T_1, _tbl_T_1);

            grd_List_T_1_View.ClearColumnsFilter();
            grd_List_T_1_View.ClearGrouping();
            grd_List_T_1_View.ClearSorting();

            Application.DoEvents();

            //=====
            txt_Rate_No.Text = "";
            txt_SalesMan_ID_T_1.Text = pop_SalesMan_ID_1.Text.Trim();
            txt_SalesMan_Name_T_1.Text = txt_SalesMan_Name_1.Text.Trim();
            txt_Exp_Start_T_1.Text = dtm_Exp_Start_1.Text.Trim();
            txt_Exp_End_T_1.Text = dtm_Exp_End_1.Text.Trim();

            mem_Remarks_T_1.Text = mem_Remarks_1.Text.Trim();

            //=====
            sPOD = ""; sTS = "";

            for (int i = 0; i <= grd_List_1_View.RowCount - 1; i++)
            {
                //=====
                iRowHandle = grd_List_1_View.GetRowHandle(i);

                //===== 선사 Code 변환
                sTemp = grd_List_1_View.GetRowCellValue(iRowHandle, "liner").ToString().Trim();
                sTemp_1 = fun_Get_Liner_Info(sTemp);
                if (sTemp_1.Length > 3)
                {
                    iPos = sTemp_1.IndexOf("/");
                    sLiner_Code = sTemp_1.Substring(0, iPos).Trim();
                    sLiner_Name = sTemp_1.Substring(iPos + 1).Trim();
                }
                else
                {
                    sLiner_Code = "";
                    sLiner_Name = "";
                }

                //===== TS Port 변환
                sTemp = grd_List_1_View.GetRowCellValue(iRowHandle, "ts").ToString().Trim();
                if (sTemp != "") sTS = sTemp;
                iPos = sTS.IndexOf('/');
                if (iPos > 0)
                {
                    sTS_1 = sTS.Substring(0, iPos);
                    sTS_2 = sTS.Substring(iPos + 1);
                }
                else
                {
                    sTS_1 = sTS;
                    sTS_2 = "";
                }
                if (sTS_1 != "") sTS_1 = fun_Get_TS_Port_Info(sTS_1);
                if (sTS_2 != "") sTS_2 = fun_Get_TS_Port_Info(sTS_2);

                //===== POD Code 변환
                sTemp = grd_List_1_View.GetRowCellValue(iRowHandle, "pod").ToString().Trim(); 
                if (sTemp != "") sPOD = sTemp;
                sTemp_1 = fun_Get_POD_Info(sPOD);
                if (sTemp_1.Length > 3)
                {
                    iPos = sTemp_1.IndexOf("/");
                    sPOD_Code = sTemp_1.Substring(0, iPos).Trim();
                    sPOD_Name = sTemp_1.Substring(iPos + 1).Trim();
                }
                else
                {
                    sPOD_Code = "";
                    sPOD_Name = "";
                }

                //=====
                s20 = grd_List_1_View.GetRowCellValue(iRowHandle, "c20").ToString().Trim().Replace("$", "");
                s40 = grd_List_1_View.GetRowCellValue(iRowHandle, "c40").ToString().Trim().Replace("$", "");
                s40H = grd_List_1_View.GetRowCellValue(iRowHandle, "c40h").ToString().Trim().Replace("$", "");

                //=====
                if (s20 != "" || s40 != "" || s40H != "")
                    fun_Display_T_Grid(sLiner_Code, sLiner_Name, "KRPUS", "BUSAN, KOREA", sTS_1, sTS_2, sPOD_Code, sPOD_Name, s20, s40, s40H);
            }

            //===== 컬럼 숨기기
            grd_List_T_1_View.Columns["pod_code"].VisibleIndex = -1; 
            grd_List_T_1_View.Columns["liner_code"].VisibleIndex = -1;
            grd_List_T_1_View.Columns["pol_code"].VisibleIndex = -1;
            grd_List_T_1_View.Columns["pol_name"].VisibleIndex = -1;

            //===== 컬럼 늘리기
            grd_List_T_1_View.Columns["pod_name"].Width = 150;
            grd_List_T_1_View.Columns["liner_name"].Width = 150;

            //=====
            grd_List_T_1_View.Columns["pod_name"].GroupIndex = 1;
            grd_List_T_1_View.ExpandAllGroups();

            //=====
            grd_List_T_1_View.RefreshData();
            grd_List_T_1.RefreshDataSource();
            grd_List_T_1_View.FocusedRowHandle = 0;
        }

        private string fun_Get_Liner_Info(string sArg_Liner)
        {
            //=====
            string sLiner_Code = "", sLiner_Name = "";

            //=====
            switch (sArg_Liner)
            {
                case "OOCL": { sLiner_Code = "OOLU"; sLiner_Name = "ORIENT OVERSEAS CONTAINER LINE LTD"; break; }
                case "ONE": { sLiner_Code = "ONEY"; sLiner_Name = "OCEAN NETWORK EXPRESS KOREA CO.,LTD"; break; }
                case "COSCO": { sLiner_Code = "COSU1"; sLiner_Name = "COSKOR SHIPPING CO.,LTLD"; break; }
                case "SM": { sLiner_Code = "SMLM1"; sLiner_Name = "SM LINE"; break; }
                case "APL": { sLiner_Code = "APLU"; sLiner_Name = "APL KOREA"; break; }
                case "MAERSK": { sLiner_Code = "MAEU"; sLiner_Name = "MAERSK LINE"; break; }
                case "CMA": { sLiner_Code = "SUH010"; sLiner_Name = "CMA CGM KOREA CO., LTD"; break; }
                case "EVERGREEN": { sLiner_Code = "EISU"; sLiner_Name = "EVER GREEN KOREA CORP"; break; }
                case "ZIM": { sLiner_Code = "ZIMU"; sLiner_Name = "WOOSUNG SHIPPING CO., LTD."; break; }

                default: { sLiner_Code = ""; sLiner_Name = ""; break; }
            }

            //=====
            return sLiner_Code + " / " + sLiner_Name;
        }

        private string fun_Get_TS_Port_Info(string sArg_TS_Port)
        {
            //=====
            string sTS_Port = "";

            //=====
            switch (sArg_TS_Port)
            {
                case "NYC": { sTS_Port = "USNYC"; break; }
                case "ORF": { sTS_Port = "USORF"; break; }
                case "PRR": { sTS_Port = "CAPRR"; break; }
                case "VAN": { sTS_Port = "CAVAN"; break; }

                default: { sTS_Port = "Error"; break; }
            }

            //=====
            return sTS_Port;
        }

        private string fun_Get_POD_Info(string sArg_POD)
        {
            //=====
            string sPOD_Code = "", sPOD_Name = "";

            //=====
            switch (sArg_POD)
            {
                case "OAKLAND, CA": { sPOD_Code = "USOAK"; sPOD_Name = "OAKLAND"; break; }
                case "LOS ANGELES": { sPOD_Code = "USLAX"; sPOD_Name = "LOS ANGELES"; break; }
                case "LONG BEACH, CA": { sPOD_Code = "USLGB"; sPOD_Name = "LONG BEACH, CA, US"; break; }
                case "SEATTLE, WA": { sPOD_Code = "USSEA"; sPOD_Name = "SEATTLE"; break; }
                case "TACOMA, WA": { sPOD_Code = "USTIW"; sPOD_Name = "TACOMA"; break; }
                case "NEW YORK, NY": { sPOD_Code = "USNYC"; sPOD_Name = "NEW YORK"; break; }
                case "NORFOLK, VA": { sPOD_Code = "USORF"; sPOD_Name = "NORFOLK"; break; }
                case "BALTIMORE, MD": { sPOD_Code = "USBAL"; sPOD_Name = "BALTIMORE"; break; }
                case "BOSTON, MA": { sPOD_Code = "USBOS"; sPOD_Name = "BOSTON"; break; }
                case "SAVANNAH, GA": { sPOD_Code = "USSAV"; sPOD_Name = "SAVANNAH"; break; }
                case "CHARLESTON, SC": { sPOD_Code = "USCHS"; sPOD_Name = "CHARLESTON"; break; }
                case "MOBILE, AL": { sPOD_Code = "USMOB"; sPOD_Name = "MOBILE"; break; }
                case "HOUSTON, TX": { sPOD_Code = "USHOU"; sPOD_Name = "HOUSTON"; break; }
                case "JACKSONVILLE, FL": { sPOD_Code = "USJAX"; sPOD_Name = "JACKSONVILLE"; break; }
                case "TAMPA, FL": { sPOD_Code = "USTPA"; sPOD_Name = "TAMPA"; break; }
                case "MIAMI, FL": { sPOD_Code = "USMIA"; sPOD_Name = "MIAMI"; break; }
                case "NEW ORLEANS, LA": { sPOD_Code = "USMSY"; sPOD_Name = "NEW ORLEANS INTERNATIONAL"; break; }
                case "VANCOUVER, BC": { sPOD_Code = "USBCC"; sPOD_Name = "VANCOUVER"; break; }
                case "DETROIT, MI": { sPOD_Code = "USDET"; sPOD_Name = "DETROIT CITY"; break; }
                case "MONTREAL, QC": { sPOD_Code = "CAMTR"; sPOD_Name = "MONTREAL"; break; }
                case "TORONTO, ON": { sPOD_Code = "CATOR"; sPOD_Name = "TORONTO"; break; }

                default: { sPOD_Code = ""; sPOD_Name = ""; break; }
            }

            //=====
            return sPOD_Code + " / " + sPOD_Name;
        }

        private void fun_Display_T_Grid(string Arg_Liner_Code, string Arg_Liner_Name, string sPOL_Code, string sPOL_Name, string sArg_TS_1, string sArg_TS_2,
                                        string sPOD_Code, string sPOD_Name, string sArg_20, string sArg_40, string sArg_40H)
        {
            //=====
            int iRowHandle;

            //=====
            grd_List_T_1_View.AddNewRow();
            iRowHandle = grd_List_T_1_View.GetRowHandle(grd_List_T_1_View.DataRowCount);

            grd_List_T_1_View.SetRowCellValue(iRowHandle, "liner_code", Arg_Liner_Code);
            grd_List_T_1_View.SetRowCellValue(iRowHandle, "liner_name", Arg_Liner_Name);
            grd_List_T_1_View.SetRowCellValue(iRowHandle, "pol_code", sPOL_Code);
            grd_List_T_1_View.SetRowCellValue(iRowHandle, "pol_name", sPOL_Name);

            grd_List_T_1_View.SetRowCellValue(iRowHandle, "ts_1", sArg_TS_1);
            grd_List_T_1_View.SetRowCellValue(iRowHandle, "ts_2", sArg_TS_2);

            grd_List_T_1_View.SetRowCellValue(iRowHandle, "pod_code", sPOD_Code);
            grd_List_T_1_View.SetRowCellValue(iRowHandle, "pod_name", sPOD_Name);
            grd_List_T_1_View.SetRowCellValue(iRowHandle, "c20", sArg_20);
            grd_List_T_1_View.SetRowCellValue(iRowHandle, "c40", sArg_40);
            grd_List_T_1_View.SetRowCellValue(iRowHandle, "c40h", sArg_40H);

            if (Arg_Liner_Code == "" || sPOD_Code == "" || sArg_TS_1 == "Error" || sArg_TS_2 == "Error")
                grd_List_T_1_View.SetRowCellValue(iRowHandle, "save_check", "Not Save");
            else
                grd_List_T_1_View.SetRowCellValue(iRowHandle, "save_check", "Save 가능");

            //=====
            grd_List_T_1_View.RefreshData();
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void pic_Data_Transfer_1_EditValueChanged(object sender, EventArgs e)
        {
            //=====
            cmd_Data_Transfer_1_Click(null, null);
        }

        private void cmd_Paste_1_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle, i;
            string sText;

            //=====
            Common.grid_Clear(grd_List_1, _tbl_1); Application.DoEvents();

            //=====
            sText = Clipboard.GetText();
            string[] sFull_Text = sText.Split('\n');

            foreach (string sLine in sFull_Text)
            {
                string[] sWord_Full = sLine.Split('\t');

                grd_List_1_View.AddNewRow();
                iRowHandle = grd_List_1_View.GetRowHandle(grd_List_1_View.DataRowCount);

                i = 1;
                foreach (string sWord in sWord_Full)
                {
                    if (i == 1) grd_List_1_View.SetRowCellValue(iRowHandle, "pod", sWord);
                    if (i == 2) grd_List_1_View.SetRowCellValue(iRowHandle, "liner", sWord);
                    if (i == 3) grd_List_1_View.SetRowCellValue(iRowHandle, "ts", sWord);
                    if (i == 4) grd_List_1_View.SetRowCellValue(iRowHandle, "c20", sWord);
                    if (i == 5) grd_List_1_View.SetRowCellValue(iRowHandle, "c40", sWord);
                    if (i == 6) grd_List_1_View.SetRowCellValue(iRowHandle, "c40h", sWord);

                    i++;

                    if (i == 7) break;
                }
            }

            grd_List_1_View.RefreshData();
            Application.DoEvents();
        }

        private void grd_List_T_1_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            string sCHK;

            //=====
            sCHK = grd_List_T_1_View.GetRowCellDisplayText(e.RowHandle, "save_check");
            
            if (sCHK == "Not Save")
            {
                e.Appearance.ForeColor = Color.Red;
            }
        }

        private void cmd_Save_1_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle, iRowHandle_1, iSeq_Count;
            string sCHK = "", sRate_No, sSeq, sResult;
            string sPOL_Code, sPOL_Name, sTS_1_Code, sTS_1_Name, sTS_2_Code, sTS_2_Name, sPOD_Code, sPOD_Name, sLiner_Code, sLiner_Name, sSales_ID, sSales_Name;
            string sC20, sC40, sC40H, sStart_Date, sEnd_Date, sSC_No, sConsol_ID, sConsole_Name, sRemarks;

            //=====
            if (txt_Exp_Start_T_1.Text.Trim() == "" || txt_Exp_End_T_1.Text.Trim() == "")
            {
                XtraMessageBox.Show("Expire Date 가 존재하지 않습니다. 저장을 할 수 없습니다...!\0\0\0\0\0", "[ 저장 못함 ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            //=====
            for (int i = 0; i <= grd_List_T_1_View.RowCount - 1; i++)
            {
                //=====
                iRowHandle = grd_List_T_1_View.GetRowHandle(i);

                if (iRowHandle >= 0)
                {
                    sCHK = grd_List_T_1_View.GetRowCellValue(iRowHandle, "save_check").ToString().Trim();
                    if (sCHK == "Not Save")
                        break;
                }
            }

            if (sCHK == "Not Save")
            {
                XtraMessageBox.Show("Rate 표에 문제가 있습니다. 저장을 할 수 없습니다...!\0\0\0\0\0", "[ 저장 못함 ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            //=====
            DialogResult sYesNo = XtraMessageBox.Show(" Rate 표를 저장 하시겠습니까...?\0\0\0\0\0", "[ 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            SplashScreenManager.ShowForm(this, typeof(F_LOGIS_CODE.WaitForm1), true, true, false); Application.DoEvents();
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            sRate_No = f_co_set_no.getSetNo_1("RATE");

            //=====
            for (int i = 0; i <= grd_List_T_1_View.DataRowCount - 1; i++)
            {
                //=====
                iRowHandle_1 = grd_List_T_1_View.GetRowHandle(i);

                iSeq_Count = i + 1;
                sSeq = iSeq_Count.ToString("000");

                sPOL_Code = grd_List_T_1_View.GetRowCellValue(iRowHandle_1, "pol_code").ToString();
                sPOL_Name = grd_List_T_1_View.GetRowCellValue(iRowHandle_1, "pol_name").ToString();
                sTS_1_Code = grd_List_T_1_View.GetRowCellValue(iRowHandle_1, "ts_1").ToString();
                sTS_1_Name = Common.get_Table_Field_Name_String("F_CO_SEA_PORT", "PORT_ID", sTS_1_Code, "PORT_NAME");
                sTS_2_Code = grd_List_T_1_View.GetRowCellValue(iRowHandle_1, "ts_2").ToString();
                sTS_2_Name = Common.get_Table_Field_Name_String("F_CO_SEA_PORT", "PORT_ID", sTS_2_Code, "PORT_NAME");
                sPOD_Code = grd_List_T_1_View.GetRowCellValue(iRowHandle_1, "pod_code").ToString();
                sPOD_Name = grd_List_T_1_View.GetRowCellValue(iRowHandle_1, "pod_name").ToString();
                sLiner_Code = grd_List_T_1_View.GetRowCellValue(iRowHandle_1, "liner_code").ToString();
                sLiner_Name = grd_List_T_1_View.GetRowCellValue(iRowHandle_1, "liner_name").ToString();
                sSales_ID = txt_SalesMan_ID_T_1.Text.Trim();
                sSales_Name = txt_SalesMan_Name_T_1.Text.Trim();
                sC20 = grd_List_T_1_View.GetRowCellValue(iRowHandle_1, "c20").ToString().Replace(",", "");
                sC40 = grd_List_T_1_View.GetRowCellValue(iRowHandle_1, "c40").ToString().Replace(",", "");
                sC40H = grd_List_T_1_View.GetRowCellValue(iRowHandle_1, "c40h").ToString().Replace(",", "");
                sStart_Date = txt_Exp_Start_T_1.Text.Trim().Replace("-", "");
                sEnd_Date = txt_Exp_End_T_1.Text.Trim().Replace("-", "");
                sSC_No = "";
                sConsol_ID = "RAM003";
                sConsole_Name = "RAMSES LOGISTICS CO.,LTD.";

                sResult = f_om_rate.save_Rate_FCL(sRate_No, sSeq,
                                                  sPOL_Code, sPOL_Name, sTS_1_Code, sTS_1_Name, sTS_2_Code, sTS_2_Name, sPOD_Code, sPOD_Name, sLiner_Code, sLiner_Name,
                                                  sSales_ID, sSales_Name, sC20, sC40, sC40H, "R", sStart_Date, sEnd_Date, sSC_No, "C", "", "", sConsol_ID, sConsole_Name, 
                                                  "", Common.comVarUserDate);
            }

            //===== Remark 저장
            sRemarks = mem_Remarks_T_1.Text.Trim();
            sResult = f_om_rate_remark.save_Rate_Remark(sRate_No, sRemarks);

            //=====
            Application.DoEvents();

            txt_Rate_No.Text = sRate_No;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
            SplashScreenManager.CloseForm(false);

            //=====
            XtraMessageBox.Show("저장 되었습니다...!\0\0\0\0\0", "[ 저장 ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        private void cmd_Search_1_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            if (txt_Rate_No.Text.Trim() != "")
            {
                frmRate_Search_1 _frm = new frmRate_Search_1();
                _frm.MdiParent = this.MdiParent;
                _frm.Show();

                _frm.txt_Rate_No.Text = txt_Rate_No.Text.Trim();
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