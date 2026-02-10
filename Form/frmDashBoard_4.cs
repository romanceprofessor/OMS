using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Text;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using DevExpress.XtraEditors;

using OMS.SQL;
using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;
using DevExpress.XtraSplashScreen;

namespace OMS.Form
{
    public partial class frmDashBoard_4 : DevExpress.XtraEditors.XtraForm
    {
        //=====
        Point PanelMouseDownLocation;     

        //=====       
        DataTable _tbl_Pickup = new DataTable();
        DataTable _tbl_Doc = new DataTable();        
        DataTable _tbl_All = new DataTable();
        DataTable _tbl_Truck_Info = new DataTable();
        DataTable _tbl_Truck_Trans_Info = new DataTable();

        DataTable _tbl_NotClose_Count = new DataTable();
        DataTable dt_POPUP = new DataTable();
                
        public frmDashBoard_4()
        {
            //=====
            InitializeComponent();

            //=====           
            grd_Pickup.DataSource = CreateTable_Pickup();
            grd_Doc.DataSource = CreateTable_Doc();
            grd_Account.DataSource = CreateTable_All();
            grd_Not_Close.DataSource = CreateTable_NotClose_Count();
            grd_Truck.DataSource = CreateTable_Truck_Info();
            grd_Truck_Trans.DataSource = CreateTable_Truck_Trans_Info();
        }    

        private DataTable CreateTable_Pickup()
        {           
            //=====
            _tbl_Pickup.Columns.Add("booking_no", typeof(string));
            _tbl_Pickup.Columns.Add("ship_method", typeof(string));
            _tbl_Pickup.Columns.Add("ship_type", typeof(string));
            _tbl_Pickup.Columns.Add("shpr_name", typeof(string));

            _tbl_Pickup.Columns.Add("truck_name", typeof(string));
            _tbl_Pickup.Columns.Add("mail_order", typeof(string));
            _tbl_Pickup.Columns.Add("pickup_request_date", typeof(string));
            _tbl_Pickup.Columns.Add("pickup_date", typeof(string));
            _tbl_Pickup.Columns.Add("arrival_date", typeof(string));

            _tbl_Pickup.Columns.Add("sales_id", typeof(string));
            _tbl_Pickup.Columns.Add("cs_id", typeof(string));

            return _tbl_Pickup;
        }

        private DataTable CreateTable_Doc()
        {
            //=====
            _tbl_Doc.Columns.Add("booking_no", typeof(string));
            _tbl_Doc.Columns.Add("ship_method", typeof(string));
            _tbl_Doc.Columns.Add("ship_type", typeof(string));
            _tbl_Doc.Columns.Add("shpr_name", typeof(string));
            _tbl_Doc.Columns.Add("hbl_no", typeof(string));
            _tbl_Doc.Columns.Add("doc_date", typeof(string));
            _tbl_Doc.Columns.Add("sr_date", typeof(string));
            _tbl_Doc.Columns.Add("edi_date", typeof(string));
            _tbl_Doc.Columns.Add("fcl_lcl", typeof(string));
            _tbl_Doc.Columns.Add("direct_bl", typeof(string));
            _tbl_Doc.Columns.Add("docu_c_tm", typeof(string));

            _tbl_Doc.Columns.Add("pol", typeof(string));
            _tbl_Doc.Columns.Add("pod", typeof(string));
            _tbl_Doc.Columns.Add("etd", typeof(string));
            _tbl_Doc.Columns.Add("eta", typeof(string));

            _tbl_Doc.Columns.Add("sales_id", typeof(string));
            _tbl_Doc.Columns.Add("cs_id", typeof(string));
            
            return _tbl_Doc;
        }

        private DataTable CreateTable_All()
        {
            //=====
            _tbl_All.Columns.Add("booking_no", typeof(string));
            _tbl_All.Columns.Add("ship_method", typeof(string));
            _tbl_All.Columns.Add("ship_type", typeof(string));
            _tbl_All.Columns.Add("shpr_name", typeof(string));
                     
            _tbl_All.Columns.Add("hbl_no", typeof(string));
            _tbl_All.Columns.Add("etd", typeof(string));
            _tbl_All.Columns.Add("eta", typeof(string));
            _tbl_All.Columns.Add("prealert", typeof(string));
            _tbl_All.Columns.Add("bl_print_date", typeof(string));          
            _tbl_All.Columns.Add("bl_type", typeof(string));                  
            _tbl_All.Columns.Add("shipper_charge", typeof(string));
            _tbl_All.Columns.Add("liner_charge", typeof(string));
            _tbl_All.Columns.Add("dc_charge", typeof(string));
            _tbl_All.Columns.Add("job_close", typeof(string));
            _tbl_All.Columns.Add("oms_close", typeof(Boolean));

            _tbl_All.Columns.Add("sales_id", typeof(string));
            _tbl_All.Columns.Add("cs_id", typeof(string));

            return _tbl_All;
        }

        private DataTable CreateTable_Truck_Info()
        {
            //=====
            _tbl_Truck_Info.Columns.Add("seq", typeof(string));
            _tbl_Truck_Info.Columns.Add("b_ref_no", typeof(string));
            _tbl_Truck_Info.Columns.Add("booking_no", typeof(string));
            _tbl_Truck_Info.Columns.Add("fm_cs_name", typeof(string));
            _tbl_Truck_Info.Columns.Add("truck_pickup_mail_order_tm", typeof(string));
            _tbl_Truck_Info.Columns.Add("pickup_tm", typeof(string));

            _tbl_Truck_Info.Columns.Add("up_place", typeof(string));
            _tbl_Truck_Info.Columns.Add("pickup_place", typeof(string));
            _tbl_Truck_Info.Columns.Add("pickup_pic", typeof(string));
            _tbl_Truck_Info.Columns.Add("pickup_tel", typeof(string));

            _tbl_Truck_Info.Columns.Add("down_name", typeof(string));
            _tbl_Truck_Info.Columns.Add("down_place", typeof(string));
            _tbl_Truck_Info.Columns.Add("down_pic", typeof(string));
            _tbl_Truck_Info.Columns.Add("down_tel", typeof(string));

            _tbl_Truck_Info.Columns.Add("truck_name", typeof(string));
            _tbl_Truck_Info.Columns.Add("truck_pic_name", typeof(string));
            _tbl_Truck_Info.Columns.Add("truck_pickup_actual_tm", typeof(string));
            _tbl_Truck_Info.Columns.Add("truck_arrival_actual_tm", typeof(string));

            return _tbl_Truck_Info;
        }

        private DataTable CreateTable_Truck_Trans_Info()
        {
            //=====
            _tbl_Truck_Trans_Info.Columns.Add("b_ref_no", typeof(string));
            _tbl_Truck_Trans_Info.Columns.Add("seq", typeof(string));
            _tbl_Truck_Trans_Info.Columns.Add("cargo_type", typeof(string));
            _tbl_Truck_Trans_Info.Columns.Add("cntr_type", typeof(string));
            _tbl_Truck_Trans_Info.Columns.Add("t_w", typeof(string));
            _tbl_Truck_Trans_Info.Columns.Add("cntr_no", typeof(string));
            _tbl_Truck_Trans_Info.Columns.Add("seal_no", typeof(string));
            _tbl_Truck_Trans_Info.Columns.Add("truck_no", typeof(string));
            _tbl_Truck_Trans_Info.Columns.Add("trucker_name", typeof(string));
            _tbl_Truck_Trans_Info.Columns.Add("trucker_mobile", typeof(string));
            _tbl_Truck_Trans_Info.Columns.Add("truck_pickup_actual_tm", typeof(string));
            _tbl_Truck_Trans_Info.Columns.Add("truck_arrival_actual_tm", typeof(string));
            _tbl_Truck_Trans_Info.Columns.Add("remark", typeof(string));
            _tbl_Truck_Trans_Info.Columns.Add("delivery_cost", typeof(string));

            return _tbl_Truck_Trans_Info;
        }

        private DataTable CreateTable_NotClose_Count()
        {
            //=====
            _tbl_NotClose_Count.Columns.Add("fm_cs_name", typeof(string));
            _tbl_NotClose_Count.Columns.Add("fm_cs_id", typeof(string));
            _tbl_NotClose_Count.Columns.Add("not_close_count", typeof(string));          
            return _tbl_NotClose_Count;
        }

        private void cmd_Job_Search_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            if (Common.comVarUserDEPT == "영업팀")
            {
                pop_FM_Sales.Text = Common.comVarUserID;
                pop_FM_Sales_Leave(null, null);
            }


            if (pop_FM_Sales.Text.Trim() == "" && pop_FM_CS.Text.Trim() == "")
            {
                XtraMessageBox.Show("Please select at least one of Sales Man and CS ID...! ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            //cmd_Not_Close_Count_Search(null, null);
            cmd_OMS_Search_Click(null, null); Application.DoEvents();           

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Not_Close_Count_Search(object sender, EventArgs e)
        {
            string sCS_Name, sNot_Close_Count;


            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();
            

            //=====
            SqlDataReader dr_1;

            //Common.grid_Clear(grd_Not_Close, _tbl_NotClose_Count);
            _tbl_NotClose_Count.Clear();

            dr_1 = f_om_dashboard.get_Booking_Not_Job_Close();

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    DataRow dt_row = null;
                    dt_row = _tbl_NotClose_Count.NewRow();

                    sCS_Name = dr_1["FM_CS_NAME"].ToString() + " [" + dr_1["FM_CS_ID"].ToString().Trim() + "]";
                    sNot_Close_Count = dr_1["NOT_CLOSE_COUNT"].ToString();

                    dt_row["fm_cs_name"] = sCS_Name;
                    dt_row["fm_cs_id"] = dr_1["FM_CS_ID"].ToString().Trim();
                    dt_row["not_close_count"] = sNot_Close_Count;

                    _tbl_NotClose_Count.Rows.Add(dt_row);
                }
            }
            dr_1.Close();

            grd_Not_Close.DataSource = _tbl_NotClose_Count;
            grd_Not_Close_View.RefreshData();
            grd_Not_Close.RefreshDataSource();


            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();

                

        }

        private void cmd_OMS_Search_Click(object sender, EventArgs e)
        {
            //=====           
            string sBooking_No, sPickup_Date, sCIPL_Date, sEDI_Send, sTruck_Pickup_Actual_TM, sTruck_Arrival_Actual_TM, sTRUCK_PICKUP_MAIL_ORDER_TM, sDocu_Close_TM;           
            string sDate1, sDate2;
            int iCount = 0;

            //===== EDI 전송 여러번 하는경우 한번만 표기 하기 위한 임시 저장 변수
            string sTemp_Booking_No = "";
            string sTemp_Ship_Method = "";
            string sTemp_Ship_Type = "";
            string sTemp_Cust_Name = "";
            string sTemp_HBL_No = "";
            string sTemp_POL_Code = "";
            string sTemp_POD_Codeo = "";
            string sTemp_ETD = "";
            string sTemp_ETA = "";
            string sTemp_FM_Sales_ID = "";
            string sTemp_CS_ID = "";
            string sTemp_DOC_DATE = "";
            string sTemp_DOCU_C_TM = "";
           
          
            //=====
            SqlDataReader dr_1;            
            
            //=====
            Common.grid_Clear(grd_Pickup, _tbl_Pickup);
            Common.grid_Clear(grd_Doc, _tbl_Doc);
            Common.grid_Clear(grd_Account, _tbl_All);                        
            Application.DoEvents();

            sDate1 = dtm_Date_Job_1.Text.Trim().Replace("-", "");
            sDate2 = dtm_Date_Job_2.Text.Trim().Replace("-", "");
                        
            //===== Pickup
            if (rad_All_Search.Checked == true)
                dr_1 = f_om_dashboard.get_Booking_Dashboard_Pickup(pop_FM_CS.Text.Trim(), pop_FM_Sales.Text.Trim());    
            else
                dr_1 = f_om_dashboard.get_Booking_Dashboard_Pickup(pop_FM_CS.Text.Trim(), pop_FM_Sales.Text.Trim(), sDate1, sDate2);   
                               
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sBooking_No = dr_1["B_REF_NO"].ToString();

                    //===== 빠르게 조회
                    DataRow dt_row = null;
                    dt_row = _tbl_Pickup.NewRow();
                    dt_row["booking_no"] = sBooking_No;
                    dt_row["ship_method"] = dr_1["SHIP_METHOD"].ToString().Trim();
                    dt_row["ship_type"] = dr_1["SHIP_TYPE"].ToString().Trim();
                    dt_row["shpr_name"] = dr_1["CUST_NAME"].ToString().Trim();
                    dt_row["sales_id"] = dr_1["FM_SALES_ID"].ToString().Trim();
                    dt_row["cs_id"] = dr_1["FM_CS_ID"].ToString().Trim();


                    dt_row["truck_name"] = dr_1["TRUCK_NAME"].ToString().Trim();
                    if (dr_1["TRUCK_PICKUP_MAIL_ORDER_TM"].ToString().Trim().Length == 12)
                    {
                        sTRUCK_PICKUP_MAIL_ORDER_TM = Common.convert_12_DateTime(dr_1["TRUCK_PICKUP_MAIL_ORDER_TM"].ToString().Trim());
                    }
                    else
                    {
                        sTRUCK_PICKUP_MAIL_ORDER_TM = Common.convert_8_DateTime(dr_1["TRUCK_PICKUP_MAIL_ORDER_TM"].ToString().Trim());
                    }
                    dt_row["mail_order"] = sTRUCK_PICKUP_MAIL_ORDER_TM;

                    if (dr_1["PICKUP_TM"].ToString().Trim().Length == 12)
                    {
                        sPickup_Date = Common.convert_12_DateTime(dr_1["PICKUP_TM"].ToString().Trim());
                    }
                    else
                    {
                        sPickup_Date = Common.convert_8_DateTime(dr_1["PICKUP_TM"].ToString().Trim());
                    }
                    dt_row["pickup_request_date"] = sPickup_Date;

                    if (dr_1["TRUCK_PICKUP_ACTUAL_TM"].ToString().Trim().Length >= 12)
                    {
                        dt_row["pickup_date"] = Common.convert_12_DateTime(dr_1["TRUCK_PICKUP_ACTUAL_TM"].ToString().Trim().Substring(0, 12));
                    }
                    else
                    {
                        dt_row["pickup_date"] = dr_1["TRUCK_PICKUP_ACTUAL_TM"].ToString().Trim();
                    }

                    if (dr_1["TRUCK_ARRIVAL_ACTUAL_TM"].ToString().Trim().Length >= 12)
                    {

                        dt_row["arrival_date"] = Common.convert_12_DateTime(dr_1["TRUCK_ARRIVAL_ACTUAL_TM"].ToString().Trim().Substring(0,12));
                    }
                    else
                    {
                        dt_row["arrival_date"] = dr_1["TRUCK_ARRIVAL_ACTUAL_TM"].ToString().Trim();
                    }
                    iCount++;
                    _tbl_Pickup.Rows.Add(dt_row);                    
                }
            }
            dr_1.Close();

            grd_Pickup.DataSource = _tbl_Pickup;
            grd_Pickup_View.RefreshData();
            grd_Pickup.RefreshDataSource();

            txt_Pickup_Count.Text = iCount.ToString();

            iCount = 0;


            //===== Before Shipment
            if (rad_All_Search.Checked == true)
                dr_1 = f_om_dashboard.get_Booking_Dashboard_Doc(pop_FM_CS.Text.Trim(), pop_FM_Sales.Text.Trim());          
            else
                dr_1 = f_om_dashboard.get_Booking_Dashboard_Doc(pop_FM_CS.Text.Trim(), pop_FM_Sales.Text.Trim(), sDate1, sDate2);          

            
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sBooking_No = dr_1["B_REF_NO"].ToString();

                    //===== 빠르게 조회                   
                    DataRow dt_row = null;
                    dt_row = _tbl_Doc.NewRow();
                    dt_row["booking_no"] = sBooking_No;
                    dt_row["ship_method"] = dr_1["SHIP_METHOD"].ToString().Trim();
                    dt_row["ship_type"] = dr_1["SHIP_TYPE"].ToString().Trim();
                    dt_row["shpr_name"] = dr_1["CUST_NAME"].ToString().Trim();
                    dt_row["hbl_no"] = dr_1["HBL_NO"].ToString().Trim();

                    dt_row["pol"] = dr_1["POL_CODE"].ToString().Trim();
                    dt_row["pod"] = dr_1["POD_CODE"].ToString().Trim();
                    dt_row["etd"] = Common.convert_8_DateTime(dr_1["ETD"].ToString().Trim());
                    dt_row["eta"] = Common.convert_8_DateTime(dr_1["ETA"].ToString().Trim());

                    dt_row["sales_id"] = dr_1["FM_SALES_ID"].ToString().Trim();
                    dt_row["cs_id"] = dr_1["FM_CS_ID"].ToString().Trim();
                                  
                    if (dr_1["CIPL_DATE"].ToString().Trim().Length > 8)
                    {
                        sCIPL_Date = dr_1["CIPL_DATE"].ToString().Trim().Substring(0, 8);
                    }
                    else
                    {
                        sCIPL_Date = dr_1["CIPL_DATE"].ToString().Trim();
                    }

                    dt_row["doc_date"] = Common.convert_8_DateTime(sCIPL_Date);

                    if (dr_1["SR_HOLD"].ToString().Trim() != "Y")
                        if (dr_1["SR_DATE"].ToString() != "Inbound")
                            dt_row["sr_date"] = Common.convert_8_DateTime(dr_1["SR_DATE"].ToString());
                        else
                            dt_row["sr_date"] = dr_1["SR_DATE"].ToString();
                    else
                        dt_row["sr_date"] = "HOLD";

                    if (dr_1["SR_SEND"].ToString().Trim() == "Y")
                        dt_row["sr_date"] = "OK";                   

                    if (dr_1["SHIP_TYPE"].ToString().Trim() == "O")
                    {
                        if (dr_1["O_EDI_SEND"].ToString().Trim().Length > 8)
                        {
                            sEDI_Send = dr_1["O_EDI_SEND"].ToString().Trim().Substring(0, 8);                            
                        }
                        else
                        {
                            sEDI_Send = dr_1["O_EDI_SEND"].ToString().Trim();
                        }
                    }
                    else
                    {
                        if (dr_1["I_EDI_SEND"].ToString().Trim().Length > 8)
                        {
                            sEDI_Send = dr_1["I_EDI_SEND"].ToString().Trim().Substring(0, 8);                          
                        }
                        else
                        {
                            sEDI_Send = dr_1["I_EDI_SEND"].ToString().Trim();
                        }
                    }

                    if (sEDI_Send != "")
                    {                       
                        dt_row["edi_date"] = Common.convert_8_DateTime(sEDI_Send);
                    }
                    else
                    {
                        if (dr_1["DIRECT_BL"].ToString().Trim() == "Y")
                            dt_row["edi_date"] = "DIRECT";
                        else if (dr_1["FCL_LCL"].ToString().Trim() != "F")
                        {
                            if (dr_1["FCL_LCL"].ToString().Trim() == "L")
                                dt_row["edi_date"] = "LCL";
                            else if (dr_1["FCL_LCL"].ToString().Trim() == "C")
                                dt_row["edi_date"] = "CONSOL";
                            else if (dr_1["FCL_LCL"].ToString().Trim() == "B")
                                dt_row["edi_date"] = "BULK";
                            else
                                dt_row["edi_date"] = "";
                        }
                    }

                    if (dr_1["DOCU_C_TM"].ToString().Trim().Length == 12)
                    {
                        sDocu_Close_TM = Common.convert_12_DateTime(dr_1["DOCU_C_TM"].ToString().Trim());
                    }
                    else
                    {
                        sDocu_Close_TM = Common.convert_8_DateTime(dr_1["DOCU_C_TM"].ToString().Trim());
                    }
                    dt_row["docu_c_tm"] = sDocu_Close_TM;


                    if (dr_1["FCL_LCL"].ToString().Trim() == "F")
                        dt_row["fcl_lcl"] = "FCL";
                    else if (dr_1["FCL_LCL"].ToString().Trim() == "L")
                        dt_row["fcl_lcl"] = "LCL";
                    else if (dr_1["FCL_LCL"].ToString().Trim() == "C")
                        dt_row["fcl_lcl"] = "CONSOL";
                    else if (dr_1["FCL_LCL"].ToString().Trim() == "B")
                        dt_row["fcl_lcl"] = "BULK";
                    else
                        dt_row["fcl_lcl"] = "";

                    if (dr_1["DIRECT_BL"].ToString().Trim() == "Y")
                        dt_row["direct_bl"] = "DIRECT";
                    else
                        dt_row["direct_bl"] = "";

                    //===== AIR인 경우 무시
                    if (dr_1["SHIP_METHOD"].ToString().Trim()=="A")
                    {
                        dt_row["sr_date"] = "AIR";
                        dt_row["edi_date"] = "AIR";
                    }

                    //===== 동일한 정보가 없으면 저장 (EDI Send 정보만 다른경우)
                    if(
                        sTemp_Booking_No != sBooking_No ||
                        sTemp_Ship_Method != dr_1["SHIP_METHOD"].ToString().Trim() ||
                        sTemp_Ship_Type != dr_1["SHIP_TYPE"].ToString().Trim() ||
                        sTemp_Cust_Name != dr_1["CUST_NAME"].ToString().Trim() ||
                        sTemp_HBL_No != dr_1["HBL_NO"].ToString().Trim() ||
                        sTemp_POL_Code != dr_1["POL_CODE"].ToString().Trim() ||
                        sTemp_POD_Codeo != dr_1["POD_CODE"].ToString().Trim() ||
                        sTemp_ETD != Common.convert_8_DateTime(dr_1["ETD"].ToString().Trim()) ||
                        sTemp_ETA != Common.convert_8_DateTime(dr_1["ETA"].ToString().Trim()) ||
                        sTemp_FM_Sales_ID != dr_1["FM_SALES_ID"].ToString().Trim() ||
                        sTemp_CS_ID != dr_1["FM_CS_ID"].ToString().Trim() ||
                        sTemp_DOC_DATE != Common.convert_8_DateTime(sCIPL_Date) ||
                        sTemp_DOCU_C_TM != sDocu_Close_TM
                        )
                    {
                    iCount++;
                    _tbl_Doc.Rows.Add(dt_row);
                    }

                    //===== 임시 저장
                    sTemp_Booking_No = sBooking_No;
                    sTemp_Ship_Method = dr_1["SHIP_METHOD"].ToString().Trim();
                    sTemp_Ship_Type = dr_1["SHIP_TYPE"].ToString().Trim();
                    sTemp_Cust_Name = dr_1["CUST_NAME"].ToString().Trim();
                    sTemp_HBL_No = dr_1["HBL_NO"].ToString().Trim(); ;
                    sTemp_POL_Code = dr_1["POL_CODE"].ToString().Trim();
                    sTemp_POD_Codeo = dr_1["POD_CODE"].ToString().Trim();
                    sTemp_ETD = Common.convert_8_DateTime(dr_1["ETD"].ToString().Trim());
                    sTemp_ETA = Common.convert_8_DateTime(dr_1["ETA"].ToString().Trim());
                    sTemp_FM_Sales_ID = dr_1["FM_SALES_ID"].ToString().Trim();
                    sTemp_CS_ID = dr_1["FM_CS_ID"].ToString().Trim();
                    sTemp_DOC_DATE = Common.convert_8_DateTime(sCIPL_Date);
                    sTemp_DOCU_C_TM = sDocu_Close_TM;

                }
            }
            dr_1.Close();

            grd_Doc.DataSource = _tbl_Doc;
            grd_Doc_View.RefreshData();
            grd_Doc.RefreshDataSource();

            txt_Before_Count.Text = iCount.ToString();

            iCount = 0;
                                  
            //===== Account
            if (rad_All_Search.Checked == true)
                dr_1 = f_om_dashboard.get_Booking_Dashboard_Account(pop_FM_CS.Text.Trim(), pop_FM_Sales.Text.Trim());
            else
                dr_1 = f_om_dashboard.get_Booking_Dashboard_Account(pop_FM_CS.Text.Trim(), pop_FM_Sales.Text.Trim(), sDate1, sDate2);   
             
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sBooking_No = dr_1["B_REF_NO"].ToString();

                    //===== 빠르게 조회
                    DataRow dt_row = null;
                    dt_row = _tbl_All.NewRow();
                    dt_row["booking_no"] = sBooking_No;

                    dt_row["ship_method"] = dr_1["SHIP_METHOD"].ToString().Trim();
                    dt_row["ship_type"] = dr_1["SHIP_TYPE"].ToString().Trim();
                    dt_row["shpr_name"] = dr_1["CUST_NAME"].ToString().Trim();
                    dt_row["hbl_no"] = dr_1["HBL_NO"].ToString().Trim();                   
                    dt_row["etd"] = Common.convert_8_DateTime(dr_1["ETD"].ToString());
                    dt_row["eta"] = Common.convert_8_DateTime(dr_1["ETA"].ToString());
                    dt_row["prealert"] = Common.convert_8_DateTime(dr_1["SHIPPING_ADVICE_PRINT_DATE"].ToString()); ;
                    dt_row["bl_print_date"] = Common.convert_4_DateTime(dr_1["BL_PRINT_ISSUE_DATE"].ToString());

                    dt_row["sales_id"] = dr_1["FM_SALES_ID"].ToString().Trim();
                    dt_row["cs_id"] = dr_1["FM_CS_ID"].ToString().Trim();

                    if (dr_1["SHIP_TYPE"].ToString().Trim() == "I" && dr_1["SHIP_METHOD"].ToString().Trim() == "S")
                    {
                        if (dr_1["BL_TYPE_1"].ToString().Trim() == "D")
                            dt_row["bl_type"] = "DIRECT";
                        else if (dr_1["BL_TYPE_1"].ToString().Trim() == "O")
                            dt_row["bl_type"] = "ORIGINAL";
                        else if (dr_1["BL_TYPE_1"].ToString().Trim() == "L")
                            dt_row["bl_type"] = "LG";
                        else if (dr_1["BL_TYPE_1"].ToString().Trim() == "S")
                            dt_row["bl_type"] = "SURRENDER";
                        else
                            dt_row["bl_type"] = "";
                    }
                    else
                        dt_row["bl_type"] = dr_1["BL_TYPE"].ToString().Trim();
                                                           
                    if (dr_1["inv_hbl_no"].ToString().Trim() != "")
                        dt_row["shipper_charge"] = "OK";                        
                    if (dr_1["exp_hbl_no"].ToString().Trim() != "")
                        dt_row["liner_charge"] = "OK";                             
                    if (dr_1["ptn_hbl_no"].ToString().Trim() != "")
                        dt_row["dc_charge"] = "OK";

                    if (dr_1["s_close"].ToString().Trim() == "Y")
                        dt_row["job_close"] = "OK";
                    else
                        dt_row["job_close"] = "";

                    if (dr_1["oms_job_close"].ToString().Trim() == "Y")
                        dt_row["oms_close"] = true;
                    else
                        dt_row["oms_close"] = false;

                    iCount++;
                    _tbl_All.Rows.Add(dt_row);                    
                }
            }
            dr_1.Close();                                

            grd_Account.DataSource = _tbl_All;
            grd_Account_View.RefreshData();
            grd_Account.RefreshDataSource();

            txt_After_Count.Text = iCount.ToString();

            
           
        }

        private void frmDashBoard_4_Load(object sender, EventArgs e)
        {

            if ((Common.comVarUserDEPT == "운영팀" || Common.comVarUserDEPT == "해운수출팀" || Common.comVarUserDEPT == "해운수입팀"))
            {
                labelControl28.Visible = false;
                pop_FM_Sales.Visible = false;
                txt_FM_Sales_Name.Visible = false;

                pop_FM_CS.Text = Common.comVarUserID;
                pop_FM_CS_Leave(null, null);
            }
            else
            {
                labelControl39.Visible = false;
                pop_FM_CS.Visible = false;
                txt_FM_CS_Name.Visible = false;

                pop_FM_Sales.Text = Common.comVarUserID;
                pop_FM_Sales_Leave(null, null);
            }

            if (Common.comVarUserDEPT == "관리팀" || Common.comVarUserDEPT == "전산팀")
            {
                labelControl28.Visible = true;
                pop_FM_Sales.Visible = true;
                txt_FM_Sales_Name.Visible = true;

                labelControl39.Visible = true;
                pop_FM_CS.Visible = true;
                txt_FM_CS_Name.Visible = true;
            }

            //===== CS 업무자별 Close 안된건 수 조회(권한 반영 예정)
            //if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserID == "SBJ" || Common.comVarUserID == "RKM" || Common.comVarUserID == "CEA")
            //{
            //    pnl_Not_Close.Location = new Point(768, 69);
            //    cmd_Not_Close_List_Click(null, null);
            //}

            //===== Job Close 미완료 화면 위치 설정
            pnl_Not_Close.Location = new Point(768, 69);

            //===== Truck Info 위치 설정
            pnl_Truck_Info.Location = new Point(42, 105);
            pop_Truck_CS.Text = Common.comVarUserID;
            pop_Truck_CS_Leave(null, null);
            dtm_Date1.Text = DateTime.Today.AddDays(-7).ToString("yyyy-MM-dd");
            dtm_Date2.Text = DateTime.Today.AddDays(+2).ToString("yyyy-MM-dd");

            //===== 검색 옵션
            rad_Period_Search.Checked = true;
            dtm_Date_Job_1.Text = DateTime.Today.AddDays(-3).ToString("yyyy-MM-dd");
            dtm_Date_Job_2.Text = DateTime.Today.AddDays(0).ToString("yyyy-MM-dd");

            txt_Pickup_Count.Text = "";
            txt_Before_Count.Text = "";
            txt_After_Count.Text = "";

            //===== 
            cmd_OMS_Search_Click(null, null);

            //=====
            cmd_Memo_Search(null, null);

        }

        private void cmd_Memo_Search(object sender, EventArgs e)
        {
            //=====
            string sLocation_X, sLocation_Y, sSize_W, sSize_H, sMemo;


            //=====
            SqlDataReader dr_1;

            dr_1 = f_om_memo.get_Memo_Data();
            if (dr_1.HasRows)
            {
                dr_1.Read();
                sLocation_X = dr_1["location_x"].ToString().Trim();
                sLocation_Y = dr_1["location_y"].ToString().Trim();
                sSize_W = dr_1["size_w"].ToString().Trim();
                sSize_H = dr_1["size_h"].ToString().Trim();

                //pnl_Memo.Location = new Point(int.Parse(sLocation_X), int.Parse(sLocation_Y));
                //pnl_Memo.Size = new Size(int.Parse(sSize_W), int.Parse(sSize_H));

                sMemo = dr_1["memo"].ToString().Trim();
                memo_Data.Text = sMemo;
            }
            dr_1.Close();


        }

        private void pop_FM_CS_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_CS.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_CS_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_CS.Text.Trim() == "") { txt_FM_CS_Name.Text = ""; return; }

            //=====
            dt_POPUP = f_co_user.Get_USER(pop_FM_CS.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_FM_CS_Name.Text = dt_POPUP.Rows[0]["USER_KNAME"].ToString();
                //pop_FR_Code.Focus();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_CS.Text = "";
                txt_FM_CS_Name.Text = "";
                //pop_FM_CS.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_FM_CS_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_user.Get_USER_JobProcess();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ CS PIC USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Help1.OwnerEdit.ClosePopup();
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ CS PIC USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ Sales Man USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ CS PIC USER CODE - Truck Info ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "", txt_DESC.Text.Trim(), "THREE"); break; }

                    default: { break; }
                }
            }

            if (e.KeyCode == Keys.Down)
            {
                grd_Help1_View.Focus();
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_SQL_Text_4,
                                           string sArg_Key, string sArg_Flag)
        {
            switch (sArg_Flag)
            {
                case "TWO":
                    //=====
                    DataRow[] dr_Imsi_1 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_1.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_1.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "THREE":
                    //=====
                    DataRow[] dr_Imsi_2 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_3 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_2.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_2.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "FOUR":
                    //=====
                    DataRow[] dr_Imsi_3 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_3 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_4 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_3.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_3.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;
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
                case "[ CS PIC USER CODE ]": { pop_FM_CS.Text = sCode; break; }
                case "[ Sales Man USER CODE ]": { pop_FM_Sales.Text = sCode; break; }
                case "[ CS PIC USER CODE - Truck Info ]": { pop_Truck_CS.Text = sCode; break; }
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

        private void cmd_Close_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Not_Close.Visible = false;
        }
       
        private void pnl_Not_Close_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_Not_Close_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Not_Close.Left += e.X - PanelMouseDownLocation.X;
                pnl_Not_Close.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void cmd_Not_Close_List_Click(object sender, EventArgs e)
        {
            //===== CS 업무자별 Close 안된건 수 조회(권한 반영 예정)
            if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserID == "SBJ" || Common.comVarUserID == "RKM" || Common.comVarUserID == "CEA")
            {
                pnl_Not_Close.Visible = true;    
                cmd_Not_Close_Count_Search(null, null);              
            }
            else
            {
                XtraMessageBox.Show("You do not have permission...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }
        }

        private void grd_Pickup_View_DoubleClick(object sender, EventArgs e)
        {
            string sField_Name;
            sField_Name = grd_Pickup_View.FocusedColumn.FieldName;                                
            if (sField_Name == "booking_no") 
                Booking_Input_OPen("grd_Pickup");
        }

        private void grd_Doc_View_DoubleClick(object sender, EventArgs e)
        {
            string sField_Name;
            sField_Name = grd_Doc_View.FocusedColumn.FieldName;
            if (sField_Name == "booking_no") 
                Booking_Input_OPen("grd_Doc");
        }

        private void grd_Account_View_DoubleClick(object sender, EventArgs e)
        {
            string sField_Name;
            sField_Name = grd_Account_View.FocusedColumn.FieldName;
            if (sField_Name == "booking_no") 
                Booking_Input_OPen("grd_Account");
        }

        private void Booking_Input_OPen(string Select_Grid)
        {
            //=====
            int iRowHandle = 0;
            string sBooking_No, sShip_Method, sShip_Type;

            //=====
            if (Select_Grid == "grd_Pickup")
                iRowHandle = grd_Pickup_View.FocusedRowHandle;
            else if (Select_Grid == "grd_Doc")
                iRowHandle = grd_Doc_View.FocusedRowHandle;
            else
                iRowHandle = grd_Account_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

                //=====
                if (Select_Grid == "grd_Pickup")
                {
                    sBooking_No = grd_Pickup_View.GetRowCellValue(iRowHandle, "booking_no").ToString().Trim();
                    sShip_Method = grd_Pickup_View.GetRowCellValue(iRowHandle, "ship_method").ToString().Trim();
                    sShip_Type = grd_Pickup_View.GetRowCellValue(iRowHandle, "ship_type").ToString();
                }
                else if (Select_Grid == "grd_Doc")
                {
                    sBooking_No = grd_Doc_View.GetRowCellValue(iRowHandle, "booking_no").ToString().Trim();
                    sShip_Method = grd_Doc_View.GetRowCellValue(iRowHandle, "ship_method").ToString().Trim();
                    sShip_Type = grd_Doc_View.GetRowCellValue(iRowHandle, "ship_type").ToString();
                }
                else
                {
                    sBooking_No = grd_Account_View.GetRowCellValue(iRowHandle, "booking_no").ToString().Trim();
                    sShip_Method = grd_Account_View.GetRowCellValue(iRowHandle, "ship_method").ToString().Trim();
                    sShip_Type = grd_Account_View.GetRowCellValue(iRowHandle, "ship_type").ToString();
                }

                if (sShip_Method == "S" && sShip_Type == "O")
                {
                    //=====
                    if (frmMain._frmBookingInput_SO == null) frmMain._frmBookingInput_SO = new frmBookingInput_SO();
                    if (frmMain._frmBookingInput_SO.IsDisposed == true) frmMain._frmBookingInput_SO = new frmBookingInput_SO();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(frmMain._frmBookingInput_SO.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            frmMain._frmBookingInput_SO = new frmBookingInput_SO();
                            frmMain._frmBookingInput_SO.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput_SO.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput_SO.Show();
                            frmMain._frmBookingInput_SO.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmMain._frmBookingInput_SO.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput_SO.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput_SO.Show();
                            frmMain._frmBookingInput_SO.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        //=====
                        frmBookingInput_SO _frm = new frmBookingInput_SO();
                        _frm.MdiParent = this.MdiParent;
                        _frm.txt_B_REF_No.Text = sBooking_No;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
                    }
                }
                else if (sShip_Method == "S" && sShip_Type == "I")
                {
                    //=====
                    if (frmMain._frmBookingInput_SI == null) frmMain._frmBookingInput_SI = new frmBookingInput_SI();
                    if (frmMain._frmBookingInput_SI.IsDisposed == true) frmMain._frmBookingInput_SI = new frmBookingInput_SI();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(frmMain._frmBookingInput_SI.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            frmMain._frmBookingInput_SI = new frmBookingInput_SI();
                            frmMain._frmBookingInput_SI.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput_SI.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput_SI.Show();
                            frmMain._frmBookingInput_SI.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmMain._frmBookingInput_SI.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput_SI.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput_SI.Show();
                            frmMain._frmBookingInput_SI.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        //=====
                        frmBookingInput_SI _frm = new frmBookingInput_SI();
                        _frm.MdiParent = this.MdiParent;
                        _frm.txt_B_REF_No.Text = sBooking_No;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
                    }
                }
                else if (sShip_Method == "A" && sShip_Type == "O")
                {
                    //=====
                    if (frmMain._frmBookingInput_AO == null) frmMain._frmBookingInput_AO = new frmBookingInput_AO();
                    if (frmMain._frmBookingInput_AO.IsDisposed == true) frmMain._frmBookingInput_AO = new frmBookingInput_AO();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(frmMain._frmBookingInput_AO.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            frmMain._frmBookingInput_AO = new frmBookingInput_AO();
                            frmMain._frmBookingInput_AO.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput_AO.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput_AO.Show();
                            frmMain._frmBookingInput_AO.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            //=====
                            frmMain._frmBookingInput_AO.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput_AO.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput_AO.Show();
                            frmMain._frmBookingInput_AO.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        //=====
                        frmBookingInput_AO _frm = new frmBookingInput_AO();
                        _frm.MdiParent = this.MdiParent;
                        _frm.txt_B_REF_No.Text = sBooking_No;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
                    }
                }
                else if (sShip_Method == "A" && sShip_Type == "I")
                {
                    //=====
                    if (frmMain._frmBookingInput == null) frmMain._frmBookingInput = new frmBookingInput();
                    if (frmMain._frmBookingInput.IsDisposed == true) frmMain._frmBookingInput = new frmBookingInput();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(frmMain._frmBookingInput.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            frmMain._frmBookingInput = new frmBookingInput();
                            frmMain._frmBookingInput.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput.Show();
                            frmMain._frmBookingInput.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            //=====
                            frmMain._frmBookingInput.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput.Show();
                            frmMain._frmBookingInput.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        //=====
                        frmBookingInput _frm = new frmBookingInput();
                        _frm.MdiParent = this.MdiParent;
                        _frm.txt_B_REF_No.Text = sBooking_No;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
                    }
                }

                //=====
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
        }

        private void cmd_OMS_Close_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sBooking_No, sYN, sResult, sJob_Close;
          
            //=====
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to OMS Close ?   ", "[ OMS Close ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //===============================
            //===== grd_Account_View Data 저장
            for (int i = 0; i <= grd_Account_View.DataRowCount - 1; i++)
            {
                //=====
                iRowHandle = grd_Account_View.GetRowHandle(i);                
                sYN = grd_Account_View.GetRowCellValue(iRowHandle, "oms_close").ToString();
                sJob_Close = grd_Account_View.GetRowCellValue(iRowHandle, "job_close").ToString().Trim();
                //=====
                if (sYN == "True") //===== 일마감 없이 OMS Close 가능하도록 변경 if (sYN == "True" && sJob_Close == "OK") 
                {
                    sBooking_No = grd_Account_View.GetRowCellValue(iRowHandle, "booking_no").ToString().Trim();
                    sResult = f_om_dashboard.update_OMS_Job_Close(sBooking_No);
                }                                    
            }
            grd_Account_View.RefreshData();
            grd_Account_View.FocusedRowHandle = -1;

            cmd_Not_Close_Count_Search(null, null);
            cmd_OMS_Search_Click(null, null); Application.DoEvents();    
        }

        private void cmd_Memo_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sLocation_X, sLocation_Y, sSize_W, sSize_H, sMemo, sResult;

            sLocation_X = pnl_Memo.Location.X.ToString();
            sLocation_Y = pnl_Memo.Location.Y.ToString();
            sSize_W = pnl_Memo.Size.Width.ToString();
            sSize_H = pnl_Memo.Size.Height.ToString();

            //=====
            SqlDataReader dr_1;

            sMemo = memo_Data.Text.Replace("'", "`");

            dr_1 = f_om_memo.get_Memo_Data();
            if (dr_1.HasRows)
            {
                sResult = f_om_memo.Update_Memo(sLocation_X, sLocation_Y, sSize_W, sSize_H, sMemo);
            }
            else
            {
                sResult = f_om_memo.Insert_Memo(sLocation_X, sLocation_Y, sSize_W, sSize_H, sMemo);

            }
            dr_1.Close();
        }

        private void pnl_Memo_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_Memo_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Memo.Left += e.X - PanelMouseDownLocation.X;
                pnl_Memo.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void cmd_Truck_Info_List_Click(object sender, EventArgs e)
        {
            pnl_Truck_Info.Visible = true;
            cmd_Truck_Click(null,null);
        }

        private void cmd_Truck_Close_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Truck_Info.Visible = false;
        }

        private void pop_Truck_CS_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Truck_CS.Properties.PopupControl = pop_Help1;
        }

        private void pop_Truck_CS_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Truck_CS.Text.Trim() == "") { txt_Truck_CS_Name.Text = ""; return; }

            //=====
            dt_POPUP = f_co_user.Get_USER(pop_Truck_CS.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Truck_CS_Name.Text = dt_POPUP.Rows[0]["USER_KNAME"].ToString();
                //pop_FR_Code.Focus();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Truck_CS.Text = "";
                txt_Truck_CS_Name.Text = "";
                //pop_FM_CS.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_Truck_CS_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_user.Get_USER_JobProcess();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ CS PIC USER CODE - Truck Info ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void cmd_Truck_Click(object sender, EventArgs e)
        {
            string sDate1, sDate2;
            string sPickup_Date, sPickup_Order_Date, sPickup_Actual_Date, sArrival_Actual_Date;
            int iSeq = 0;
            sDate1 = dtm_Date1.Text.Trim().Replace("-", "");
            sDate2 = dtm_Date2.Text.Trim().Replace("-", "");
            
            //=====
            SqlDataReader dr_1;

            Common.grid_Clear(grd_Truck, _tbl_Truck_Info);
            Common.grid_Clear(grd_Truck_Trans, _tbl_Truck_Trans_Info);
            txt_Truck_Detail_Order_No.Text = "";

            dr_1 = f_om_dashboard.get_Truck_Pickup(pop_Truck_CS.Text.Trim(), sDate1, sDate2);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    DataRow dt_row = null;
                    dt_row = _tbl_Truck_Info.NewRow();
                    iSeq++;
                    dt_row["seq"] = iSeq.ToString();
                    dt_row["b_ref_no"] = dr_1["B_REF_NO"].ToString();
                    dt_row["booking_no"] = dr_1["booking_no"].ToString();
                    dt_row["fm_cs_name"] = dr_1["FM_CS_ID"].ToString();
                    
                    if (dr_1["TRUCK_PICKUP_MAIL_ORDER_TM"].ToString().Trim().Length == 12)
                    {
                        sPickup_Order_Date = Common.convert_12_DateTime(dr_1["TRUCK_PICKUP_MAIL_ORDER_TM"].ToString().Trim());
                    }
                    else
                    {
                        sPickup_Order_Date = Common.convert_8_DateTime(dr_1["TRUCK_PICKUP_MAIL_ORDER_TM"].ToString().Trim());
                    }
                    dt_row["truck_pickup_mail_order_tm"] = sPickup_Order_Date;

                    if (dr_1["PICKUP_TM"].ToString().Trim().Length == 12)
                    {
                        sPickup_Date = Common.convert_12_DateTime(dr_1["PICKUP_TM"].ToString().Trim());
                    }
                    else
                    {
                        sPickup_Date = Common.convert_8_DateTime(dr_1["PICKUP_TM"].ToString().Trim());
                    }
                    dt_row["pickup_tm"] = sPickup_Date;

                    dt_row["up_place"] = dr_1["UP_PLACE"].ToString();
                    dt_row["pickup_place"] = dr_1["PICKUP_PLACE"].ToString();
                    dt_row["pickup_pic"] = dr_1["PICKUP_PIC"].ToString();
                    dt_row["pickup_tel"] = dr_1["PICKUP_TEL"].ToString();

                    dt_row["down_name"] = dr_1["DOWN_PLACE"].ToString();
                    dt_row["down_place"] = dr_1["BRING_PLACE"].ToString();
                    dt_row["down_pic"] = dr_1["BRING_PIC"].ToString();
                    dt_row["down_tel"] = dr_1["BRING_TEL"].ToString();

                    dt_row["truck_name"] = dr_1["TRUCK_NAME"].ToString();
                    dt_row["truck_pic_name"] = dr_1["TRUCK_PIC_NAME"].ToString();                                      

                    if (dr_1["TRUCK_PICKUP_ACTUAL_TM"].ToString().Trim().Length >= 12)
                    {
                        dt_row["truck_pickup_actual_tm"] = Common.convert_12_DateTime(dr_1["TRUCK_PICKUP_ACTUAL_TM"].ToString().Trim().Substring(0, 12));
                    }
                    else
                    {
                        dt_row["truck_pickup_actual_tm"] = dr_1["TRUCK_PICKUP_ACTUAL_TM"].ToString().Trim();
                    }

                    if (dr_1["TRUCK_ARRIVAL_ACTUAL_TM"].ToString().Trim().Length >= 12)
                    {

                        dt_row["truck_arrival_actual_tm"] = Common.convert_12_DateTime(dr_1["TRUCK_ARRIVAL_ACTUAL_TM"].ToString().Trim().Substring(0, 12));
                    }
                    else
                    {
                        dt_row["truck_arrival_actual_tm"] = dr_1["TRUCK_ARRIVAL_ACTUAL_TM"].ToString().Trim();
                    }               

                    _tbl_Truck_Info.Rows.Add(dt_row);
                }
            }
            dr_1.Close();

            grd_Truck.DataSource = _tbl_Truck_Info;
            grd_Truck_View.RefreshData();
            grd_Truck.RefreshDataSource();

        }

        private void pnl_Truck_Info_MouseDown(object sender, MouseEventArgs e)
        {           
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;       
        }

        private void pnl_Truck_Info_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Truck_Info.Left += e.X - PanelMouseDownLocation.X;
                pnl_Truck_Info.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void rad_All_Search_CheckedChanged(object sender, EventArgs e)
        {
            dtm_Date_Job_1.Enabled = false;
            dtm_Date_Job_2.Enabled = false;
            dtm_Date_Job_1.BackColor = Color.FromArgb(224, 224, 224);
            dtm_Date_Job_2.BackColor = Color.FromArgb(224, 224, 224);
        }

        private void rad_Period_Search_CheckedChanged(object sender, EventArgs e)
        {
            dtm_Date_Job_1.Enabled = true;
            dtm_Date_Job_2.Enabled = true;
            dtm_Date_Job_1.BackColor = Color.White;
            dtm_Date_Job_2.BackColor = Color.White;
        }

        private void grd_Truck_View_Click(object sender, EventArgs e)
        {
            int iRowHandle;
            string sB_Ref_No, sTruck_pickup_actual_Date, sTruck_arrival_actual_Date;

            
            //=====
            Cursor.Current = Cursors.WaitCursor; 
            Application.DoEvents();                        

            //=====
            iRowHandle = grd_Truck_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====               
                sB_Ref_No = grd_Truck_View.GetRowCellValue(iRowHandle, "b_ref_no").ToString().Trim();
                txt_Truck_Detail_Order_No.Text = sB_Ref_No;

                //=====
                SqlDataReader dr_1;

                Common.grid_Clear(grd_Truck_Trans, _tbl_Truck_Trans_Info);
                dr_1 = f_web_truck_trans_info.get_Truck_Trans(sB_Ref_No);
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        //=====
                        DataRow dt_row = null;
                        dt_row = _tbl_Truck_Trans_Info.NewRow();
                                               
                        dt_row["b_ref_no"] = dr_1["B_REF_NO"].ToString();

                        dt_row["seq"] = dr_1["SEQ"].ToString();

                        if (dr_1["CARGO_TYPE"].ToString().Trim() == "A")
                            dt_row["cargo_type"] = "AIR";
                        if (dr_1["CARGO_TYPE"].ToString().Trim() == "F")
                            dt_row["cargo_type"] = "FCL";
                        if (dr_1["CARGO_TYPE"].ToString().Trim() == "L")
                            dt_row["cargo_type"] = "LCL";
                        else
                            dt_row["cargo_type"] = "";


                        if (dr_1["CNTR_TYPE"].ToString().Trim() != "NONE")
                            dt_row["cntr_type"] = dr_1["CNTR_TYPE"].ToString();
                        else
                            dt_row["cntr_type"] = "";
                        dt_row["t_w"] = dr_1["T_W"].ToString();
                        dt_row["cntr_no"] = dr_1["CNTR_NO"].ToString();
                        dt_row["seal_no"] = dr_1["SEAL_NO"].ToString();
                        dt_row["truck_no"] = dr_1["TRUCK_NO"].ToString();
                        dt_row["trucker_name"] = dr_1["TRUCKER_NAME"].ToString();
                        dt_row["trucker_mobile"] = dr_1["TRUCKER_MOBILE"].ToString();


                        if (dr_1["TRUCK_PICKUP_ACTUAL_TM"].ToString().Trim().Length >= 12)
                        {
                            sTruck_pickup_actual_Date = Common.convert_12_DateTime(dr_1["TRUCK_PICKUP_ACTUAL_TM"].ToString().Trim().Substring(0,12));
                        }
                        else
                        {
                            sTruck_pickup_actual_Date = Common.convert_8_DateTime(dr_1["TRUCK_PICKUP_ACTUAL_TM"].ToString().Trim());
                        }
                        dt_row["truck_pickup_actual_tm"] = sTruck_pickup_actual_Date;

                        if (dr_1["TRUCK_ARRIVAL_ACTUAL_TM"].ToString().Trim().Length >= 12)
                        {
                            sTruck_arrival_actual_Date = Common.convert_12_DateTime(dr_1["TRUCK_ARRIVAL_ACTUAL_TM"].ToString().Trim().Substring(0, 12));
                        }
                        else
                        {
                            sTruck_arrival_actual_Date = Common.convert_8_DateTime(dr_1["TRUCK_ARRIVAL_ACTUAL_TM"].ToString().Trim());
                        }
                        dt_row["truck_arrival_actual_tm"] = sTruck_arrival_actual_Date;    
                  

                        dt_row["remark"] = dr_1["REMARK"].ToString();

                        if (dr_1["DELIVERY_COST"].ToString() != "" && dr_1["DELIVERY_COST"].ToString() != "-")                          
                            dt_row["delivery_cost"] = Common.convert_Number_Format(dr_1["DELIVERY_COST"].ToString());                        

                        _tbl_Truck_Trans_Info.Rows.Add(dt_row);
                    }
                }
                dr_1.Close();

                grd_Truck_Trans.DataSource = _tbl_Truck_Trans_Info;
                grd_Truck_Trans_View.RefreshData();
                grd_Truck_Trans.RefreshDataSource();
               
            }

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void pop_FM_Sales_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_user.Get_USER_JobProcess_No_CSUser();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ Sales Man USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_FM_Sales_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_Sales.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_Sales_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_Sales.Text.Trim() == "") { txt_FM_Sales_Name.Text = ""; return; }

            //=====
            dt_POPUP = f_co_user.Get_USER(pop_FM_Sales.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_FM_Sales_Name.Text = dt_POPUP.Rows[0]["USER_KNAME"].ToString();
                //pop_FR_Code.Focus();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_Sales.Text = "";
                txt_FM_Sales_Name.Text = "";
                //pop_FM_CS.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void cmd_Truck_Web_Status_Open_Click(object sender, EventArgs e)
        {
            //=====
            frmTruck_Web_Status _frm = new frmTruck_Web_Status();
            _frm.MdiParent = this.MdiParent;
            _frm.Show();
        }

        private void grd_Not_Close_Click(object sender, EventArgs e)
        {
            string sField_Name, sCS_ID;
            int iColumn, iRowHandle;

            sField_Name = grd_Not_Close_View.FocusedColumn.FieldName;

            iRowHandle = grd_Not_Close_View.FocusedRowHandle;

            iColumn = grd_Not_Close_View.FocusedColumn.ColumnHandle;

            if(sField_Name == "not_close_count")
                if (iRowHandle >= 0)
                {
                    //=====
                    if (grd_Not_Close_View.GetRowCellValue(iRowHandle, "not_close_count").ToString() == "0")
                        return;

                    Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

                    sCS_ID = grd_Not_Close_View.GetRowCellValue(iRowHandle, "fm_cs_id").ToString().Trim();

                    //=====

                    //=====
                    if (frmMain._frmNot_Close_Status == null) frmMain._frmNot_Close_Status = new frmNot_Close_Status();
                    if (frmMain._frmNot_Close_Status.IsDisposed == true) frmMain._frmNot_Close_Status = new frmNot_Close_Status();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(frmMain._frmNot_Close_Status.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            frmMain._frmNot_Close_Status = new frmNot_Close_Status();
                            frmMain._frmNot_Close_Status.MdiParent = this.MdiParent;
                            frmMain._frmNot_Close_Status.pop_FM_CS.Text = sCS_ID;
                            frmMain._frmNot_Close_Status.Show();
                            frmMain._frmNot_Close_Status.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            //=====
                            frmMain._frmNot_Close_Status.MdiParent = this.MdiParent;
                            frmMain._frmNot_Close_Status.pop_FM_CS.Text = sCS_ID;
                            frmMain._frmNot_Close_Status.Show();
                            frmMain._frmNot_Close_Status.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        //=====
                        frmNot_Close_Status _frm = new frmNot_Close_Status();
                        _frm.MdiParent = this.MdiParent;
                        _frm.pop_FM_CS.Text = sCS_ID;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
                    }



                    Cursor.Current = Cursors.Default; Application.DoEvents();
                }
        }

        private void cmd_Truck_Statistic_Click(object sender, EventArgs e)
        {
            //=====
            frmTruck_Statistic _frm = new frmTruck_Statistic();
            _frm.MdiParent = this.MdiParent;
            _frm.dtm_Date1.Text = DateTime.Today.AddDays(-30).ToString("yyyy-MM-dd");
            _frm.dtm_Date2.Text = DateTime.Today.AddDays(-1).ToString("yyyy-MM-dd");
            _frm.cmd_Search_Click(null, null);
            _frm.Show();
        }

        


    }
}