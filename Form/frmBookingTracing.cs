using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using System.Data.SqlClient;

using DevExpress.XtraEditors;
using DevExpress.XtraSplashScreen;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;

using OMS.SQL;


namespace OMS.Form
{
    public partial class frmBookingTracing : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl = new DataTable();
        DataTable dt_1 = new DataTable();
        SqlDataReader dr_1;

        public frmBookingTracing()
        {
            //=====
            InitializeComponent();

            //==== 초기화
            grd_List.DataSource = CreateTable(); 
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("B_REF_NO", typeof(string));
            _tbl.Columns.Add("POL", typeof(string));
            _tbl.Columns.Add("ETD_DATE", typeof(string));
            _tbl.Columns.Add("CARRIER_NAME", typeof(string));
            _tbl.Columns.Add("CARRIER_CODE", typeof(string));
            _tbl.Columns.Add("ETD_WAIT", typeof(Image));
            _tbl.Columns.Add("C1", typeof(Image));
            _tbl.Columns.Add("C2", typeof(Image));
            _tbl.Columns.Add("C3", typeof(Image));
            _tbl.Columns.Add("C4", typeof(Image));
            _tbl.Columns.Add("C5", typeof(Image));
            _tbl.Columns.Add("C6", typeof(Image));
            _tbl.Columns.Add("C7", typeof(Image));
            _tbl.Columns.Add("C8", typeof(Image));
            _tbl.Columns.Add("C9", typeof(Image));
            _tbl.Columns.Add("C10", typeof(Image));
            _tbl.Columns.Add("ETA_ARR", typeof(Image));
            _tbl.Columns.Add("ETA_DATE", typeof(string));
            _tbl.Columns.Add("POD", typeof(string));
            _tbl.Columns.Add("SHIP_METHOD", typeof(string));
            
            return _tbl;
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            int iMove_Day;
            int iResult;

            string sDate1 = null;
            string sDate2 = null;
            string sPort_1_ETD = null;
            string sPort_1_ETA = null;
            string sPort_1_ETA_S = null;
            string sSearch_Flag = null;
            string sShip_Method = null;
            
            //=====
            sDate1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            //=====
            if (sDate1 == "" && sDate2 == "")
            {
                XtraMessageBox.Show("Search Booking Date not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            //=====
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();
            GridClear();

            //=====
            if (sDate1 != "" && sDate1 != "") sSearch_Flag = "BOOKING";
            if (sDate1 != "" && sDate1 != "" && pop_Cust_ID.Text != "") sSearch_Flag = "CUSTOMER";
            
            //=====
            if (sSearch_Flag == "BOOKING") dr_1 = f_om_booking.get_Booking(sDate1, sDate2);
            if (sSearch_Flag == "CUSTOMER") dr_1 = f_om_booking.get_Booking_1(sDate1, sDate2, pop_Cust_ID.Text, sSearch_Flag);
            
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sPort_1_ETD = dr_1["PORT_1_ETD"].ToString();
                    sPort_1_ETD = sPort_1_ETD.Substring(0, 4) + "-" + sPort_1_ETD.Substring(4, 2) + "-" + sPort_1_ETD.Substring(6, 2);

                    sPort_1_ETA_S = dr_1["PORT_1_ETA"].ToString();
                    sPort_1_ETA = sPort_1_ETA_S.Substring(0, 4) + "-" + sPort_1_ETA_S.Substring(4, 2) + "-" + sPort_1_ETA_S.Substring(6, 2);

                    sShip_Method = dr_1["SHIP_METHOD"].ToString().Trim();

                    if (rad_ALL.Checked == true)
                    {
                        //=====
                        grd_List_View.AddNewRow();
                        iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);

                        grd_List_View.SetRowCellValue(iRowHandle, "B_REF_NO", dr_1["B_REF_NO"].ToString().Trim());

                        grd_List_View.SetRowCellValue(iRowHandle, "POL", dr_1["POL_CODE"].ToString().Trim());
                        grd_List_View.SetRowCellValue(iRowHandle, "ETD_DATE", sPort_1_ETD);
                        grd_List_View.SetRowCellValue(iRowHandle, "CARRIER_NAME", dr_1["CARRIER_NAME"].ToString().Trim());
                        grd_List_View.SetRowCellValue(iRowHandle, "CARRIER_CODE", dr_1["CARRIER_CODE"].ToString().Trim());

                        iMove_Day = iget_Move_Day(dr_1["PORT_1_ETD"].ToString(), dr_1["PORT_1_ETA"].ToString());
                        if (sShip_Method == "S")
                        {
                            //grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.SEA_32);

                            switch (iMove_Day)
                            {
                                case 0: { grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.seaport_S); ; break; }
                                case 1:
                                case 2:
                                case 3:
                                case 4:
                                case 5:
                                case 6:
                                case 7:
                                case 8:
                                case 9:
                                case 10: { grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.SEA_32); break; }
                                default: { grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.seaport_E); break; }
                            }
                        }
                        else
                        {
                            //grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.AIR_1);

                            switch (iMove_Day)
                            {
                                case 0: { grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.airport_S); ; break; }
                                case 1:
                                case 2:
                                case 3:
                                case 4:
                                case 5:
                                case 6:
                                case 7:
                                case 8:
                                case 9:
                                case 10: { grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.AIR_1); break; }
                                default: { grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.airport_E); break; }
                            }
                        }

                        grd_List_View.SetRowCellValue(iRowHandle, "ETA_DATE", sPort_1_ETA);
                        grd_List_View.SetRowCellValue(iRowHandle, "POD", dr_1["POD_CODE"].ToString().Trim());
                        grd_List_View.SetRowCellValue(iRowHandle, "SHIP_METHOD", sShip_Method);
                    }
                    else
                    {
                        //=====
                        iResult = Compare_Date(DateTime.Now.ToString("yyyyMMdd"), sPort_1_ETA_S);

                        if (iResult <= 0)
                        {
                            grd_List_View.AddNewRow();
                            iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);

                            grd_List_View.SetRowCellValue(iRowHandle, "B_REF_NO", dr_1["B_REF_NO"].ToString().Trim());

                            grd_List_View.SetRowCellValue(iRowHandle, "POL", dr_1["POL_CODE"].ToString().Trim());
                            grd_List_View.SetRowCellValue(iRowHandle, "ETD_DATE", sPort_1_ETD);
                            grd_List_View.SetRowCellValue(iRowHandle, "CARRIER_NAME", dr_1["CARRIER_NAME"].ToString().Trim());
                            grd_List_View.SetRowCellValue(iRowHandle, "CARRIER_CODE", dr_1["CARRIER_CODE"].ToString().Trim());

                            iMove_Day = iget_Move_Day(dr_1["PORT_1_ETD"].ToString(), dr_1["PORT_1_ETA"].ToString());
                            if (sShip_Method == "S")
                            {
                                //grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.SEA_32);

                                switch (iMove_Day)
                                {
                                    case 0: { grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.seaport_S); ; break; }
                                    case 1:
                                    case 2:
                                    case 3:
                                    case 4:
                                    case 5:
                                    case 6:
                                    case 7:
                                    case 8:
                                    case 9:
                                    case 10: { grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.SEA_32); break; }
                                    default: { grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.seaport_E); break; }
                                }
                            }
                            else
                            {
                                //grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.AIR_1);

                                switch (iMove_Day)
                                {
                                    case 0: { grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.airport_S); ; break; }
                                    case 1:
                                    case 2:
                                    case 3:
                                    case 4:
                                    case 5:
                                    case 6:
                                    case 7:
                                    case 8:
                                    case 9:
                                    case 10: { grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.AIR_1); break; }
                                    default: { grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[5 + iMove_Day], Properties.Resources.airport_E); break; }
                                }
                            }

                            grd_List_View.SetRowCellValue(iRowHandle, "ETA_DATE", sPort_1_ETA);
                            grd_List_View.SetRowCellValue(iRowHandle, "POD", dr_1["POD_CODE"].ToString().Trim());
                            grd_List_View.SetRowCellValue(iRowHandle, "SHIP_METHOD", sShip_Method);
                        }
                    }
                }
            }
            dr_1.Close();

            //=====
            grd_List_View.RefreshData();
            Application.DoEvents();

            SplashScreenManager.CloseForm(false);
        }

        private int Compare_Date(string sArg_B_Date, string sArg_T_Date)
        {
            //=====
            int iResult = 0;

            //=====
            if (sArg_B_Date.Trim() == "") return iResult;
            if (sArg_T_Date.Trim() == "") return iResult;

            DateTime tB_Date = new DateTime(Int32.Parse(sArg_B_Date.Substring(0, 4)), Int32.Parse(sArg_B_Date.Substring(4, 2)), Int32.Parse(sArg_B_Date.Substring(6, 2)));
            DateTime tT_Date = new DateTime(Int32.Parse(sArg_T_Date.Substring(0, 4)), Int32.Parse(sArg_T_Date.Substring(4, 2)), Int32.Parse(sArg_T_Date.Substring(6, 2)));

            iResult = DateTime.Compare(tB_Date, tT_Date);

            return iResult;
        }

        private void GridClear()
        {
            //=====
            _tbl.Clear();
            grd_List.DataSource = null;
            grd_List.DataSource = _tbl;
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private int iget_Move_Day(string sArg_ETD, string sArg_ETA)
        {
            //=====
            DateTime sETD = new DateTime(1985, 11, 26);
            DateTime sETA = new DateTime(1985, 11, 27);
            DateTime sCurr_Time = new DateTime(1985, 11, 27);

            int iMove_Day;
            int iTotal_Time;
            int iBasis_Time;
            int iOP_Time;
            int iDiff_Time;
            int iDiff_Day;

            string data1 = sArg_ETD;
            string data2 = sArg_ETA;

            TimeSpan result;

            //=====
            if (sArg_ETD.Trim() == "" || sArg_ETA.Trim() == "")
            {
                return 0;
            }

            //=====
            sETD = new DateTime(Int32.Parse(data1.Substring(0, 4)), Int32.Parse(data1.Substring(4, 2)), Int32.Parse(data1.Substring(6, 2)));
            sETA = new DateTime(Int32.Parse(data2.Substring(0, 4)), Int32.Parse(data2.Substring(4, 2)), Int32.Parse(data2.Substring(6, 2)));
            sCurr_Time = new DateTime(Int32.Parse(DateTime.Now.ToString("yyyy")), Int32.Parse(DateTime.Now.ToString("MM")), Int32.Parse(DateTime.Now.ToString("dd")));
            result = sETA - sETD;
            iTotal_Time = Int32.Parse(result.TotalHours.ToString());
            iBasis_Time = iTotal_Time / 10;

            result = sCurr_Time - sETD;
            iOP_Time = Int32.Parse(result.TotalHours.ToString());

            if (iBasis_Time > 0)
            {
                iDiff_Time = iTotal_Time - iOP_Time;
                iDiff_Day = iDiff_Time / iBasis_Time;

                if (iOP_Time > 0)
                    iMove_Day = 10 - iDiff_Day;
                else
                    iMove_Day = 0;

                if (sETA <= sCurr_Time)
                    iMove_Day = 11;
            }
            else
            {
                iMove_Day = 11;
            }

            //=====
            return iMove_Day;
        }

        private void grd_List_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sB_REF_No = null;
            string sShip_Method = null;
            string sShip_Type = null;
            string sTemp = null;

            //=====
            int iRowHandle = grd_List_View.FocusedRowHandle;
            if (iRowHandle >= 0)
            {
                //=====
                sB_REF_No = grd_List_View.GetRowCellValue(iRowHandle, "B_REF_NO").ToString();

                if (sB_REF_No != "")
                {
                    //=====
                    frmBookingTracing_Detail _frm = new frmBookingTracing_Detail();

                    //=====
                    dt_1 = f_om_booking.get_Booking(sB_REF_No);

                    sShip_Method = dt_1.Rows[0]["SHIP_METHOD"].ToString().Trim();
                    sShip_Type = dt_1.Rows[0]["SHIP_TYPE"].ToString().Trim();
                    
                    _frm.txt_B_REF_No.Text = dt_1.Rows[0]["B_REF_NO"].ToString().Trim();
                    _frm.txt_MBL_No.Text = dt_1.Rows[0]["MBL_NO"].ToString();
                    _frm.txt_HBL_No.Text = dt_1.Rows[0]["HBL_NO"].ToString();

                    if (sShip_Method == "S")
                    {
                        _frm.pic_Ship_Method.Image = Properties.Resources.SEA_32;
                        _frm.txt_Ship_Method.Text = "OCEAN";
                    }
                    else
                    {
                        _frm.pic_Ship_Method.Image = Properties.Resources.AIR_1;
                        _frm.txt_Ship_Method.Text = "AIR";
                    }
                    
                    if (sShip_Type == "I")
                        _frm.txt_Ship_Type.Text = "INBOUND";
                    else
                        _frm.txt_Ship_Type.Text = "OUTBOUND";

                    _frm.txt_Cust_Name.Text = dt_1.Rows[0]["CUST_NAME"].ToString();
                    _frm.txt_POL_Name.Text = dt_1.Rows[0]["POL_NAME"].ToString();
                    _frm.txt_POD_Name.Text = dt_1.Rows[0]["POD_NAME"].ToString();
                    _frm.txt_FR_Term.Text = dt_1.Rows[0]["FR_TERM"].ToString();
                    _frm.txt_Item_Name.Text = dt_1.Rows[0]["ITEM_NAME"].ToString();

                    if (dt_1.Rows[0]["PKG_QTY"].ToString() != "")
                        _frm.txt_PKG_QTY.Text = string.Format("{0:#,###}", double.Parse(dt_1.Rows[0]["PKG_QTY"].ToString().Trim()));

                    if (dt_1.Rows[0]["G_WT"].ToString() != "")
                        _frm.txt_G_WT.Text = string.Format("{0:#,###.##}", double.Parse(dt_1.Rows[0]["G_WT"].ToString().Trim()));

                    if (dt_1.Rows[0]["DIMENSION"].ToString() != "")
                        _frm.txt_Dimension.Text = string.Format("{0:#,###.##}", double.Parse(dt_1.Rows[0]["DIMENSION"].ToString().Trim()));

                    _frm.txt_CNTR_QTY.Text = dt_1.Rows[0]["CNTR_QTY"].ToString();

                    _frm.txt_Port_1_D_Name.Text = dt_1.Rows[0]["PORT_1_D_NAME"].ToString();
                    _frm.txt_Port_1_A_Name.Text = dt_1.Rows[0]["PORT_1_A_NAME"].ToString();
                    sTemp = dt_1.Rows[0]["PORT_1_ETD"].ToString().Trim();
                    if (sTemp != "") _frm.txt_Port_1_ETD.Text = sTemp.Substring(0, 4) + "-" + sTemp.Substring(4, 2) + "-" + sTemp.Substring(6, 2);
                    sTemp = dt_1.Rows[0]["PORT_1_ETA"].ToString().Trim();
                    if (sTemp != "") _frm.txt_Port_1_ETA.Text = sTemp.Substring(0, 4) + "-" + sTemp.Substring(4, 2) + "-" + sTemp.Substring(6, 2);

                    _frm.txt_Port_2_D_Name.Text = dt_1.Rows[0]["PORT_2_D_NAME"].ToString();
                    _frm.txt_Port_2_A_Name.Text = dt_1.Rows[0]["PORT_2_A_NAME"].ToString();
                    sTemp = dt_1.Rows[0]["PORT_2_ETD"].ToString().Trim();
                    if (sTemp != "") _frm.txt_Port_2_ETD.Text = sTemp.Substring(0, 4) + "-" + sTemp.Substring(4, 2) + "-" + sTemp.Substring(6, 2);
                    sTemp = dt_1.Rows[0]["PORT_2_ETA"].ToString().Trim();
                    if (sTemp != "") _frm.txt_Port_2_ETA.Text = sTemp.Substring(0, 4) + "-" + sTemp.Substring(4, 2) + "-" + sTemp.Substring(6, 2);

                    _frm.txt_Port_3_D_Name.Text = dt_1.Rows[0]["PORT_3_D_NAME"].ToString();
                    _frm.txt_Port_3_A_Name.Text = dt_1.Rows[0]["PORT_3_A_NAME"].ToString();
                    sTemp = dt_1.Rows[0]["PORT_3_ETD"].ToString().Trim();
                    if (sTemp != "") _frm.txt_Port_3_ETD.Text = sTemp.Substring(0, 4) + "-" + sTemp.Substring(4, 2) + "-" + sTemp.Substring(6, 2);
                    sTemp = dt_1.Rows[0]["PORT_3_ETA"].ToString().Trim();
                    if (sTemp != "") _frm.txt_Port_3_ETA.Text = sTemp.Substring(0, 4) + "-" + sTemp.Substring(4, 2) + "-" + sTemp.Substring(6, 2);

                    //=====
                    dt_1.Dispose();

                    _frm.Show();

                    grd_List.Focus();
                }
            }
        }

        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Cust_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "CUSTOMER");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ SHPR/CNEE CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Cust_ID_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_Cust_ID.Text == "")
                {
                    txt_Cust_Name.Text = "";
                    cmd_Search.Focus();
                    return;
                }
                else
                {
                    //=====
                    dt_1 = f_co_customer.get_Customer(pop_Cust_ID.Text.Trim());
                    if (dt_1.Rows.Count > 0)
                    {
                        txt_Cust_Name.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
                        dt_1.Clear();

                        cmd_Search.Focus();
                    }
                    else
                    {
                        XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txt_Cust_Name.Text = "";
                        pop_Cust_ID.Focus();
                    }
                    dt_1.Dispose();
                }
            }
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ SHPR/CNEE CODE ]": { search_Code_Grid_View("CUST_ENAME LIKE", txt_DESC.Text.Trim()); break; }
                    
                    default: { break; }
                }
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text, string sArg_Key)
        {
            //=====
            DataRow[] dr_Imsi = dt_1.Select(sArg_SQL_Text + " '%" + sArg_Key + "%' ");
            if (dr_Imsi.Length > 0)
            {
                DataTable dt_Imsi = dr_Imsi.CopyToDataTable();
                grd_Help1.DataSource = dt_Imsi;
            }
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.ClosePopup();
            
            //=====
            dt_1.Dispose();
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
                sCode = grd_Help1_View.GetRowCellValue(rowHandle, col_CODE1).ToString();

            //=====
            switch (lbl_Title.Text.Trim())
            {
                case "[ SHPR/CNEE CODE ]": { pop_Cust_ID.Text = sCode; break; }
             
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Go_WebSite_Click(object sender, EventArgs e)
        {
            //===== 
            string sCarr_Liner_Code = "";
            string sCarr_Liner_Name = "";

            //=====
            int iRowHandle = grd_List_View.FocusedRowHandle;
            if (iRowHandle >= 0)
                sCarr_Liner_Code = grd_List_View.GetRowCellValue(iRowHandle, "CARRIER_CODE").ToString();

            if (sCarr_Liner_Code != "")
            {
                dt_1 = f_om_web_info.get_Web_Info(sCarr_Liner_Code);
                if (dt_1.Rows.Count > 0)
                    sCarr_Liner_Name = dt_1.Rows[0]["WEB_SITE"].ToString().Trim();
            }

            frmWebSite _frm = new frmWebSite();
            _frm.Size = new System.Drawing.Size(1313, 741);
            _frm.Show();

            Application.DoEvents();

            if (sCarr_Liner_Name != "" && sCarr_Liner_Code != null)
            {
                for (int i = 0; i <= _frm.lst_WebSite.Items.Count; i++)
                {
                    _frm.lst_WebSite.SetSelected(i, true);
                    if (_frm.lst_WebSite.Text == sCarr_Liner_Name) break;
                }
                _frm.cmd_Search_Click(null, null);
            }

        }

        private void frmBookingTracing_Shown(object sender, EventArgs e)
        {
            //=====
            dtm_Date1.Text = Common.convert_8_DateTime(DateTime.Today.ToString("yyyyMM") + "01");
            dtm_Date2.Text = Common.convert_8_DateTime(DateTime.Today.ToString("yyyyMMdd"));
        }

    }
}