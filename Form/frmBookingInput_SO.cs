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
using F_LOGIS_CODE.SQL;
using OMS.SQL;
using DevExpress.XtraSplashScreen;
using F_LOGIS_CODE.CommonA;
using OMS.Report;
using DevExpress.XtraReports.UI;
using DevExpress.XtraGrid.Columns;
using F_LOGIS_CODE.Form;
using System.IO;
using System.Net.Mail;
using Microsoft.WindowsAPICodePack.Dialogs;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using ListViewColumSortDLL;
using System.Net.Sockets;
using System.Threading;



namespace OMS.Form
{
    public partial class frmBookingInput_SO : DevExpress.XtraEditors.XtraForm
    {
        //=====
        string sDocument_Path = @"\\203.242.219.180\Document\";   //=== New Network

        Point PanelMouseDownLocation;

        DataTable dt_POPUP = new DataTable();
        DataTable _tbl = new DataTable();

        SqlDataReader dr_1, dr_2;

        private TcpClient tcpClient;

        private DataTable CreateTable()
        {
            //=====            
            _tbl.Columns.Add("cntr_no", typeof(string));
            _tbl.Columns.Add("seal_no", typeof(string));
            _tbl.Columns.Add("t_w", typeof(string));
            _tbl.Columns.Add("color", typeof(string));           
            return _tbl;
        }

        public frmBookingInput_SO()
        {
            //=====
            InitializeComponent();

            // 초기화
            grd_CNTR.DataSource = CreateTable();
            
        }

        private void frmBookingInput_SO_Load(object sender, EventArgs e)
        {
            //=====
            pop_FM_CS.Text = Common.comVarUserID;
            txt_FM_CS_Name.Text = Common.comVarUser_K_Name;

            if (pop_FM_CS.Text=="DEV")
            {
                btn_push.Visible = true;
            }

            //=====
            string Container_Type = "";
            string Container_Unit = "";

            //=====
            tab_Booking.SelectedTabPage = tab_Main;

            //=====
            rad_FCL.Checked = true;

            cbo_Term.Properties.Items.Add("CFR / PREPAID");
            cbo_Term.Properties.Items.Add("CIF / PREPAID");
            cbo_Term.Properties.Items.Add("CIP / PREPAID");
            cbo_Term.Properties.Items.Add("CPT  / PREPAID");
            cbo_Term.Properties.Items.Add("DAP / PREPAID");
            cbo_Term.Properties.Items.Add("DAT / PREPAID");
            cbo_Term.Properties.Items.Add("DDP / PREPAID");
            cbo_Term.Properties.Items.Add("DDU / PREPAID");
            //cbo_Term.Properties.Items.Add("EXW / PREPAID");
            //cbo_Term.Properties.Items.Add("FAS / PREPAID");
            //cbo_Term.Properties.Items.Add("FCA / PREPAID");
            //cbo_Term.Properties.Items.Add("FOB / PREPAID");
            cbo_Term.Properties.Items.Add("EXW / COLLECT");
            cbo_Term.Properties.Items.Add("FAS / COLLECT");
            cbo_Term.Properties.Items.Add("FCA / COLLECT");
            cbo_Term.Properties.Items.Add("FOB / COLLECT");
            cbo_Term.Text = "CFR / PREPAID";

            cbo_CargoType.Properties.Items.Add("CY/CY");
            cbo_CargoType.Properties.Items.Add("CY/CFS");
            cbo_CargoType.Properties.Items.Add("CY/DOOR");
            cbo_CargoType.Properties.Items.Add("CFS/CY");
            cbo_CargoType.Properties.Items.Add("CFS/CFS");
            cbo_CargoType.Properties.Items.Add("CFS/DOOR");
            cbo_CargoType.Properties.Items.Add("DOOR/CY");
            cbo_CargoType.Properties.Items.Add("DOOR/CFS");
            cbo_CargoType.Properties.Items.Add("DOOR/DOOR");
            cbo_CargoType.Properties.Items.Add("BULK");
            cbo_CargoType.Properties.Items.Add("BT/BT");
            cbo_CargoType.Properties.Items.Add("BT/FO");
            cbo_CargoType.Properties.Items.Add("FIO");
            cbo_CargoType.Properties.Items.Add("TRUCKING");
            cbo_CargoType.Properties.Items.Add("");
            cbo_CargoType.Text = "CY/CY";


            dr_1 = f_co_container_type.get_ContainerType("Y");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    Container_Type = dr_1["c_code"].ToString().Trim();
                    //cbo_FRT_Unit.Properties.Items.Add(Container_Type);
                    cbo_CNTR.Properties.Items.Add(Container_Type);
                    rep_Unit.Items.Add(Container_Type);
                }
            }
            dr_1.Close();
            cbo_CNTR.Text = "20DV";
            //cbo_FRT_Unit.Text = "20DV";

            cbo_CNT.Properties.Items.Add("1");
            cbo_CNT.Properties.Items.Add("2");
            cbo_CNT.Properties.Items.Add("3");
            cbo_CNT.Properties.Items.Add("4");
            cbo_CNT.Properties.Items.Add("5");
            cbo_CNT.Properties.Items.Add("6");
            cbo_CNT.Properties.Items.Add("7");
            cbo_CNT.Properties.Items.Add("8");
            cbo_CNT.Properties.Items.Add("9");
            cbo_CNT.Properties.Items.Add("10");            

            dr_1 = f_om_unit.get_UNIT();
            if (dr_1.HasRows)
            {
                //=====
                while (dr_1.Read())
                {
                    Container_Unit = dr_1["pkg_unit"].ToString().Trim();
                    cbo_UNIT.Properties.Items.Add(Container_Unit);
                    //cbo_FRT_Unit.Properties.Items.Add(Container_Unit);
                    rep_Unit.Items.Add(Container_Unit);
                }
            }
            dr_1.Close();
            cbo_UNIT.Text = "CTN";

            //=====
            //cbo_B_CURR.Properties.Items.Add("KRW");
            //cbo_B_CURR.Properties.Items.Add("USD");
            //cbo_B_CURR.Properties.Items.Add("EUR");
            //cbo_B_CURR.Text = "KRW";

            //cbo_S_CURR.Properties.Items.Add("KRW");
            //cbo_S_CURR.Properties.Items.Add("USD");
            //cbo_S_CURR.Properties.Items.Add("EUR");
            //cbo_S_CURR.Text = "KRW";

            rep_Currency.Items.Add("KRW");
            rep_Currency.Items.Add("USD");
            rep_Currency.Items.Add("EUR");

            //=====
            dr_1 = f_co_user.get_USER(Common.comVarUserID);
            if (dr_1.HasRows)
            {
                //=====
                dr_1.Read();
                
                if (dr_1["oms_url1"].ToString().Trim() == "")
                    txtPath.Text = @"\\203.242.218.62\export";
                else
                    txtPath.Text = dr_1["oms_url1"].ToString().Trim();

                if (dr_1["oms_url2"].ToString().Trim() == "")
                    txtPath2.Text = @"\\203.242.218.62\import";
                else
                    txtPath2.Text = dr_1["oms_url2"].ToString().Trim();

                if (dr_1["oms_url3"].ToString().Trim() == "")
                    txtPath3.Text = "";
                else
                    txtPath3.Text = dr_1["oms_url3"].ToString().Trim();
                
            }
            dr_1.Close();            

            //===== 파일 위치 정보 가져오기
            cmd_Apply_Click(null, null);

        }

        // PROPERTIES POPUP
        private void pop_CUST_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "CUSTOMER");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ SHPR/CNEE CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_Cust_ID.Text.Trim() != "")
            {
                txt_DESC.Text = pop_Cust_ID.Text.Trim();
            }
        }

        private void pop_PIC_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_cust_1.get_Full_CUST1(pop_Cust_ID.Text.Trim());
            grd_Help1_View.Columns[0].FieldName = "seq";
            grd_Help1_View.Columns[1].FieldName = "pic_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ CUSTOMER PIC CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Cnee_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "CNEE");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ CNEE CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_Cnee.Text.Trim() != "")
            {
                txt_DESC.Text = pop_Cnee.Text.Trim();
            }
        }

        private void pop_Agent_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "AGENT");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ POD AGENT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_POD_Agent.Text.Trim() != "")
            {
                txt_DESC.Text = pop_POD_Agent.Text.Trim();
            }
        }

        private void pop_UP_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_shed.get_Full_Shed_Shipper();
            grd_Help1_View.Columns[0].FieldName = "SHED_ID";
            grd_Help1_View.Columns[1].FieldName = "SHED_NAME";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ SHED UP CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_UP.Text.Trim() != "")
            {
                txt_DESC.Text = pop_UP.Text.Trim();
            }
        }

        private void pop_Truck_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "TRUCK");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ TRUCKER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_Truck.Text.Trim() != "")
            {
                txt_DESC.Text = pop_Truck.Text.Trim();
            }
        }

        private void pop_Truck_PIC_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_cust_1.get_Full_CUST1(pop_Truck.Text.Trim());
            grd_Help2_View.Columns[0].FieldName = "seq";
            grd_Help2_View.Columns[1].FieldName = "pic_name";
            grd_Help2_View.Columns[2].FieldName = "pic_mail";
            grd_Help2.DataSource = dt_POPUP;

            lbl_Truck_Title.Text = "[ TRUCKER PIC CODE ]";
            txt_Truck_DESC.Text = "";
            txt_Truck_DESC.Focus();
        }

        private void pop_Clearance_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "CLEARANCE");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ CLEARANCE CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_Clearance.Text.Trim() != "")
            {
                txt_DESC.Text = pop_Clearance.Text.Trim();
            }
        }

        private void pop_Insurance_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "INSURANCE");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ INSURANCE CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_Insurance.Text.Trim() != "")
            {
                txt_DESC.Text = pop_Insurance.Text.Trim();
            }
        }

        private void pop_Carr_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "LINER");

            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ CARRIER/LINER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_Carr.Text.Trim() != "")
            {
                txt_DESC.Text = pop_Carr.Text.Trim();
            }
        }

        private void pop_CoLoad_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "CO-LOAD");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ CO-LOAD CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_CoLoad.Text.Trim() != "")
            {
                txt_DESC.Text = pop_CoLoad.Text.Trim();
            }
        }

        private void pop_POL_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ POL SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_POL.Text.Trim() != "")
            {
                txt_DESC.Text = pop_POL.Text.Trim();
            }
        }

        private void pop_POD_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ POD SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_POD.Text.Trim() != "")
            {
                txt_DESC.Text = pop_POD.Text.Trim();
            }
        }

        private void pop_Down_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_shed.get_Full_Shed();
            grd_Help1_View.Columns[0].FieldName = "shed_id";
            grd_Help1_View.Columns[1].FieldName = "shed_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ SHED DOWN CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_Down.Text.Trim() != "")
            {
                txt_DESC.Text = pop_Down.Text.Trim();
            }
        }

        private void pop_Customs_Office_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_custom_house.get_Custom_House();
            grd_Help1_View.Columns[0].FieldName = "cust_h_id";
            grd_Help1_View.Columns[1].FieldName = "cust_h_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ CUSTOMS OFFICE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_Customs_Office.Text.Trim() != "")
            {
                txt_DESC.Text = pop_Customs_Office.Text.Trim();
            }
        }

        private void pop_Item_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_item.get_Item();
            grd_Help1_View.Columns[0].FieldName = "item_id";
            grd_Help1_View.Columns[1].FieldName = "item_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ ITEM CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_Item.Text.Trim() != "")
            {
                txt_DESC.Text = pop_Item.Text.Trim();
            }
        }

        private void pop_FM_Sales_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_user.Get_USER();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ SALES USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_FM_Sales.Text.Trim() != "")
            {
                txt_DESC.Text = pop_FM_Sales.Text.Trim();
            }
        }

        private void pop_FM_OP_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_user.Get_USER();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ OP PIC USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_FM_OP.Text.Trim() != "")
            {
                txt_DESC.Text = pop_FM_OP.Text.Trim();
            }
        }

        private void pop_FM_CS_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_user.Get_USER();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ CS PIC USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_FM_CS.Text.Trim() != "")
            {
                txt_DESC.Text = pop_FM_CS.Text.Trim();
            }
        }

        // ENTER
        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_PIC_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_PIC_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Cnee_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cnee.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD_Agent_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POD_Agent.Properties.PopupControl = pop_Help1;
        }

        private void pop_UP_Enter(object sender, EventArgs e)
        {
            //=====
            pop_UP.Properties.PopupControl = pop_Help1;
        }

        private void pop_Truck_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Truck.Properties.PopupControl = pop_Help1;
        }

        private void pop_Truck_PIC_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Truck_PIC_ID.Properties.PopupControl = pop_Help2;
        }

        private void pop_Clearance_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Clearance.Properties.PopupControl = pop_Help1;
        }

        private void pop_Insurance_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Insurance.Properties.PopupControl = pop_Help1;
        }

        private void pop_Carr_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Carr.Properties.PopupControl = pop_Help1;
        }

        private void pop_CoLoad_Enter(object sender, EventArgs e)
        {
            //=====
            pop_CoLoad.Properties.PopupControl = pop_Help1;
        }

        private void pop_POL_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POL.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POD.Properties.PopupControl = pop_Help1;
        }

        private void pop_Down_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Down.Properties.PopupControl = pop_Help1;
        }

        private void pop_Customs_Office_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Customs_Office.Properties.PopupControl = pop_Help1;
        }

        private void pop_Item_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Item.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_Sales_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_Sales.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_OP_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_OP.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_CS_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_CS.Properties.PopupControl = pop_Help1;
        }

        // LEAVE
        private void pop_Cust_ID_Leave(object sender, EventArgs e)
        {
            


        }

        private void pop_PIC_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_PIC_ID.Text == "")
            {
                txt_PIC_Name.Text = "";
                //pop_Down.Focus();
                return;
            }

            //=====
            dt_POPUP = f_co_cust_1.get_SEQ_CUST1(pop_Cust_ID.Text.Trim(), pop_PIC_ID.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_PIC_Name.Text = dt_POPUP.Rows[0]["PIC_NAME"].ToString();
                txt_Cust_TEL.Text = dt_POPUP.Rows[0]["PIC_TEL"].ToString();
                txt_Cust_FAX.Text = dt_POPUP.Rows[0]["PIC_FAX"].ToString();
                txt_Cust_EMail.Text = dt_POPUP.Rows[0]["PIC_MAIL"].ToString();
                //pop_Down.Focus();
            }
            else
            {
                XtraMessageBox.Show("PIC Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_PIC_ID.Text = "";
                txt_PIC_Name.Text = "";
                txt_Cust_TEL.Text = "";
                txt_Cust_FAX.Text = "";
                txt_Cust_EMail.Text = "";
                //pop_UP.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_Cnee_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Cnee.Text == "")
            {
                txt_Cnee_Name.Text = "";
                return;
            }

            if (pop_Cnee.Text != "SELSHIP" || pop_Cnee.Text != "SELCNEE")
                txt_Cnee_Name.Properties.ReadOnly = false;
            else
                txt_Cnee_Name.Properties.ReadOnly = true;


            //=====
            dt_POPUP = f_co_customer.get_Customer(pop_Cnee.Text.Trim().Replace("'", "`"));
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Cnee_Name.Text = dt_POPUP.Rows[0]["CUST_KNAME"].ToString();
                //pop_Clearance.Focus();
            }
            else
            {
                XtraMessageBox.Show("Consignee Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Cnee.Text = "";
                txt_Cnee_Name.Text = "";
                //pop_Truck.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_POD_Agent_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POD_Agent.Text == "")
            {
                txt_Agent_POD_Name.Text = "";
                //pop_Item.Focus();
                return;
            }

            //=====
            dt_POPUP = f_co_customer.get_Customer(pop_POD_Agent.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Agent_POD_Name.Text = dt_POPUP.Rows[0]["CUST_ENAME"].ToString();
                //pop_Item.Focus();
            }
            else
            {
                XtraMessageBox.Show("POD Agent Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_POD_Agent.Text = "";
                txt_Agent_POD_Name.Text = "";
                //pop_Agent.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_UP_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_UP.Text == "")
            {
                txt_Up_Name.Text = "";
                //pop_Down.Focus();
                return;
            }

            //=====
            dt_POPUP = f_co_shed.get_Full_Shed_Shipper(pop_UP.Text);
            if (dt_POPUP.Rows.Count > 0)
            {
                if(dt_POPUP.Rows[0]["SHED_CODE"].ToString().Trim() != "SHIPPER")
                    txt_Up_Name.Text = dt_POPUP.Rows[0]["SHED_CODE"].ToString().Trim() + "/ " + dt_POPUP.Rows[0]["SHED_NAME"].ToString();
                else
                    txt_Up_Name.Text = dt_POPUP.Rows[0]["SHED_NAME"].ToString();
                //pop_Down.Focus();
            }
            else
            {
                XtraMessageBox.Show("Shed Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_UP.Text = "";
                txt_Up_Name.Text = "";
                //pop_UP.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_Truck_Leave(object sender, EventArgs e)
        {
            //==== Truck PIC 초기화
            pop_Truck_PIC_ID.Text = "";
            txt_Truck_PIC_Name.Text = "";
            txt_Truck_PIC_Email.Text = "";
            txt_Truck_PIC_Mobile.Text = "";

            //=====
            if (pop_Truck.Text == "")
            {
                txt_Truck_Name.Text = "";
                //pop_Clearance.Focus();
                return;
            }

            // 2016-06-10 자가 차량일경우 ReadOnly = false
            if (pop_Truck.Text.Trim() == "SELTRU")
            {
                txt_Truck_Name.Properties.ReadOnly = false;
                txt_Truck_Name.Focus();
            }
            else txt_Truck_Name.Properties.ReadOnly = true;

            //=====
            dt_POPUP = f_co_customer.get_Customer(pop_Truck.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Truck_Name.Text = dt_POPUP.Rows[0]["CUST_KNAME"].ToString();              
                //pop_Clearance.Focus();
            }
            else
            {
                XtraMessageBox.Show("Trucker Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Truck.Text = "";
                txt_Truck_Name.Text = "";
                //pop_Truck.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_Truck_PIC_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Truck_PIC_ID.Text == "")
            {
                txt_Truck_PIC_Name.Text = "";
                txt_Truck_PIC_Email.Text = "";
                txt_Truck_PIC_Mobile.Text = "";
                //pop_Clearance.Focus();
                return;
            }

            //=====
            dt_POPUP = f_co_cust_1.get_SEQ_CUST1(pop_Truck.Text.Trim(), pop_Truck_PIC_ID.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Truck_PIC_Name.Text = dt_POPUP.Rows[0]["PIC_NAME"].ToString();
                txt_Truck_PIC_Email.Text = dt_POPUP.Rows[0]["PIC_MAIL"].ToString();
                txt_Truck_PIC_Mobile.Text = dt_POPUP.Rows[0]["PIC_CELL_PHONE"].ToString();
                //pop_Clearance.Focus();
            }
            else
            {
                XtraMessageBox.Show("Trucker PIC Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Truck_PIC_ID.Text = "";
                txt_Truck_PIC_Name.Text = "";
                txt_Truck_PIC_Email.Text = "";
                txt_Truck_PIC_Mobile.Text = "";
                //pop_Truck.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_Clearance_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Clearance.Text == "")
            {
                txt_Clearance_Name.Text = "";
                //pop_Insurance.Focus();
                return;
            }

            // 2016-06-10 자가 통관일경우 ReadOnly = false
            if (pop_Clearance.Text == "SELCUS")
            {
                txt_Clearance_Name.Properties.ReadOnly = false;
                txt_Clearance_Name.Focus();
            }
            else txt_Clearance_Name.Properties.ReadOnly = true;

            //=====
            dt_POPUP = f_co_customer.get_Customer(pop_Clearance.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Clearance_Name.Text = dt_POPUP.Rows[0]["CUST_KNAME"].ToString();
                //pop_Insurance.Focus();
            }
            else
            {
                XtraMessageBox.Show("Clearance Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Clearance.Text = "";
                txt_Clearance_Name.Text = "";
                //pop_Clearance.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_Insurance_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Insurance.Text == "")
            {
                txt_Insurance_Name.Text = "";
                //pop_POL.Focus();
                return;
            }

            //2016-06-10 자가 보험일경우 ReadOnly = false
            if (pop_Insurance.Text == "SELINSU")
            {
                txt_Insurance_Name.Properties.ReadOnly = false;
                txt_Insurance_Name.Focus();
            }
            else txt_Insurance_Name.Properties.ReadOnly = true;


            //=====
            dt_POPUP = f_co_customer.get_Customer(pop_Insurance.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Insurance_Name.Text = dt_POPUP.Rows[0]["CUST_KNAME"].ToString();
                //pop_POL.Focus();
            }
            else
            {
                XtraMessageBox.Show("Insurance Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Insurance.Text = "";
                txt_Insurance_Name.Text = "";
                //pop_Insurance.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_Carr_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Carr.Text == "")
            {
                txt_Carr_Name.Text = "";
                //pop_Agent.Focus();
                return;
            }

            //=====
            dt_POPUP = f_co_customer.get_Customer(pop_Carr.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Carr_Name.Text = dt_POPUP.Rows[0]["CUST_ENAME"].ToString();
                //pop_Agent.Focus();
            }
            else
            {
                XtraMessageBox.Show("Liner Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Carr.Text = "";
                txt_Carr_Name.Text = "";
                //pop_Carr.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_CoLoad_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_CoLoad.Text == "")
            {
                txt_CoLoad_Name.Text = "";
                //pop_Item.Focus();
                return;
            }

            //=====
            dt_POPUP = f_co_customer.get_Customer(pop_CoLoad.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_CoLoad_Name.Text = dt_POPUP.Rows[0]["CUST_ENAME"].ToString();
                //pop_Item.Focus();
            }
            else
            {
                XtraMessageBox.Show("Co-Load Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_CoLoad.Text = "";
                txt_CoLoad_Name.Text = "";
                //pop_Agent.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_POL_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POL.Text == "") { txt_POL_Name.Text = ""; return; }

            //=====
            dt_POPUP = f_co_sea_port.get_SEA_Port(pop_POL.Text.Trim());

            if (dt_POPUP.Rows.Count > 0)
            {
                txt_POL_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("POL Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_POL.Text = "";
                txt_POL_Name.Text = "";
                //pop_POL.Focus();
            }
            dt_POPUP.Dispose();

        }

        private void pop_POD_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POD.Text == "") { txt_POD_Name.Text = ""; return; }

            dt_POPUP = f_co_sea_port.get_SEA_Port(pop_POD.Text.Trim());

            if (dt_POPUP.Rows.Count > 0)
            {
                txt_POD_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_POD.Text = "";
                txt_POD_Name.Text = "";
                //pop_POD.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_Down_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Down.Text == "") { txt_Down_Name.Text = ""; return; }

            //=====
            dt_POPUP = f_co_shed.get_Full_Shed(pop_Down.Text);
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Down_Name.Text = dt_POPUP.Rows[0]["SHED_CODE"].ToString().Trim() + "/ " + dt_POPUP.Rows[0]["SHED_NAME"].ToString();
                txt_Bring_TEL.Text = dt_POPUP.Rows[0]["SHED_TEL"].ToString().Trim();
                txt_Bring_PIC.Text = dt_POPUP.Rows[0]["SHED_PIC"].ToString().Trim();
                txt_Bring_Addr.Text = dt_POPUP.Rows[0]["SHED_ADDR"].ToString().Trim();
                //txt_Place_Seq.Focus();
            }
            else
            {
                XtraMessageBox.Show("Shed Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Down.Text = "";
                txt_Down_Name.Text = "";
                txt_Bring_TEL.Text = "";
                txt_Bring_PIC.Text = "";
                txt_Bring_Addr.Text = "";
                //pop_Down.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_Customs_Office_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Customs_Office.Text == "") { txt_Customs_Office.Text = ""; return; }

            //=====
            dt_POPUP = f_co_custom_house.get_Custom_House(pop_Customs_Office.Text.Trim());

            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Customs_Office.Text = dt_POPUP.Rows[0]["CUST_H_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Customs Office Code not found...!  ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Customs_Office.Text = "";
            }
            //=====
            dt_POPUP.Dispose();

        }

        private void cbo_CNT_Leave(object sender, EventArgs e)
        {
            //=====
            if (cbo_CNTR.Text != "" && cbo_CNT.Text != "")
            {
                if (txt_CNTR_QTY.Text == "")
                    txt_CNTR_QTY.Text = cbo_CNTR.Text + "*" + cbo_CNT.Text;
                else
                    txt_CNTR_QTY.Text = txt_CNTR_QTY.Text.Trim() + ", " + cbo_CNTR.Text + "*" + cbo_CNT.Text;
            }

            //=====
            cbo_CNTR.Text = ""; cbo_CNT.Text = "";
        }

        private void pop_Item_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Item.Text == "") { txt_Item_Name.Text = ""; return; }

            //=====
            dt_POPUP = f_co_item.get_Item(pop_Item.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Item_Name.Text = dt_POPUP.Rows[0]["ITEM_NAME"].ToString();
                //cbo_Ship_Type.Focus();
            }
            else
            {
                XtraMessageBox.Show("Item Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Item.Text = "";
                txt_Item_Name.Text = "";
                //pop_Item.Focus();
            }
            dt_POPUP.Dispose();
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
                //pop_FM_OP.Focus();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_Sales.Text = "";
                txt_FM_Sales_Name.Text = "";
                //pop_FM_Sales.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_FM_OP_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_OP.Text.Trim() == "") { txt_FM_OP_Name.Text = ""; return; }

            //=====
            dt_POPUP = f_co_user.Get_USER(pop_FM_OP.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_FM_OP_Name.Text = dt_POPUP.Rows[0]["USER_KNAME"].ToString();
                //pop_FM_CS.Focus();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_OP.Text = "";
                txt_FM_OP_Name.Text = "";
                //pop_FM_OP.Focus();
            }
            dt_POPUP.Dispose();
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

        private void cbo_CNT_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {
            //=====
            if (cbo_CNTR.Text != "" && cbo_CNT.Text != "")
            {
                if (txt_CNTR_QTY.Text == "")
                    txt_CNTR_QTY.Text = cbo_CNTR.Text + "*" + cbo_CNT.Text;
                else
                    txt_CNTR_QTY.Text = txt_CNTR_QTY.Text.Trim() + ", " + cbo_CNTR.Text + "*" + cbo_CNT.Text;
            }

            //=====
            cbo_CNTR.Text = "";
            cbo_CNT.Text = "";
        }

        private void display_1_Job_Process_Check(string sArg_CUST_ID)
        {
            //=====
            string sCustoms_Check, sCustoms_Name;
            string sTruck_Arrangement_Check, sTruck_Arrangement_Name;
            string sInsu_Check, sInsu_Name;
            string sDoc_Check;
            string sPacking_Check, sPacking_Name;
            string sCFS_Check, sCFS_Name;
            string sMail_1_Check, sMail_4_Check;

            //=====
            if (sArg_CUST_ID == "") return;

            //=====
            clear_Job_Process_Check();

            //===== 고객 Code 로 만 조회
            dr_1 = f_co_cust_4.get_CUST_4(sArg_CUST_ID);

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //===== Customs
                    sCustoms_Check = dr_1["customs_chk"].ToString().Trim();

                    sCustoms_Name = dr_1["customs_comp"].ToString().Trim();
                    if (sCustoms_Check == "Y")
                    {
                        chk_Customs.Checked = true;
                        txt_Customs.Text = sCustoms_Name;
                    }
                    else
                        chk_Customs.Checked = false;

                    cmd_Customs.Text = "Action";
                    cmd_Customs.Image = OMS.Properties.Resources.red_ball;

                    //===== Truck
                    sTruck_Arrangement_Check = dr_1["truck_chk"].ToString().Trim();

                    sTruck_Arrangement_Name = dr_1["truck_comp"].ToString().Trim();
                    if (sTruck_Arrangement_Check == "Y")
                    {
                        chk_Truck_Arrangement.Checked = true;
                        txt_Truck_Arrangement.Text = sTruck_Arrangement_Name;
                    }
                    else
                        chk_Truck_Arrangement.Checked = false;

                    cmd_Truck_Arrangement.Text = "Action";
                    cmd_Truck_Arrangement.Image = OMS.Properties.Resources.red_ball;

                    //===== Insurance
                    sInsu_Check = dr_1["insu_chk"].ToString().Trim();

                    sInsu_Name = dr_1["insu_comp"].ToString().Trim();
                    if (sInsu_Check == "Y")
                    {
                        chk_Insu.Checked = true;
                        txt_Insu.Text = sInsu_Name;
                    }
                    else
                        chk_Insu.Checked = false;

                    cmd_Insu.Text = "Action";
                    cmd_Insu.Image = OMS.Properties.Resources.red_ball;

                    //===== Document
                    sDoc_Check = dr_1["doc_chk"].ToString().Trim();

                    if (sDoc_Check == "Y")
                    {
                        chk_Doc.Checked = true;
                    }
                    else
                        chk_Doc.Checked = false;

                    cmd_Doc.Text = "Action";
                    cmd_Doc.Image = OMS.Properties.Resources.red_ball;

                    //===== Packing
                    sPacking_Check = dr_1["packing_chk"].ToString().Trim();

                    sPacking_Name = dr_1["packing_comp"].ToString().Trim();
                    if (sPacking_Check == "Y")
                    {
                        chk_Packing.Checked = true;
                        txt_Packing.Text = sPacking_Name;
                    }
                    else
                        chk_Packing.Checked = false;

                    cmd_Packing.Text = "Action";
                    cmd_Packing.Image = OMS.Properties.Resources.red_ball;

                    //===== CFS
                    sCFS_Check = dr_1["cfs_chk"].ToString().Trim();

                    sCFS_Name = dr_1["cfs_comp"].ToString().Trim();
                    if (sCFS_Check == "Y")
                    {
                        chk_CFS.Checked = true;
                        txt_CFS.Text = sCFS_Name;
                    }
                    else
                        chk_CFS.Checked = false;

                    cmd_CFS.Text = "Action";
                    cmd_CFS.Image = OMS.Properties.Resources.red_ball;

                    //===== Mail 1
                    sMail_1_Check = dr_1["mail_1_chk"].ToString().Trim();
                    if (sMail_1_Check == "Y")
                        chk_Mail_1.Checked = true;
                    else
                        chk_Mail_1.Checked = false;

                    txt_Mail_1.Text = "";
                    cmd_Mail_1.Text = "Action";
                    cmd_Mail_1.Image = OMS.Properties.Resources.red_ball;

                    //===== Mail 4
                    sMail_4_Check = dr_1["mail_4_chk"].ToString().Trim();
                    if (sMail_4_Check == "Y")
                        chk_Mail_4.Checked = true;
                    else
                        chk_Mail_4.Checked = false;

                    txt_Mail_4.Text = "";
                    cmd_Mail_4.Text = "Action";
                    cmd_Mail_4.Image = OMS.Properties.Resources.red_ball;
                }
            }
            dr_1.Close();

        }

        private void clear_Job_Process_Check()
        {
            //=====
            chk_Customs.Checked = true;
            txt_Customs.Text = "";
            cmd_Customs.Text = "Action";
            cmd_Customs.Image = OMS.Properties.Resources.red_ball;

            chk_Truck_Arrangement.Checked = true;
            txt_Truck_Arrangement.Text = "";
            cmd_Truck_Arrangement.Text = "Action";
            cmd_Truck_Arrangement.Image = OMS.Properties.Resources.red_ball;

            chk_Insu.Checked = true;
            txt_Insu.Text = "";
            cmd_Insu.Text = "Action";
            cmd_Insu.Image = OMS.Properties.Resources.red_ball;

            chk_Doc.Checked = true;
            cmd_Doc.Text = "Action";
            cmd_Doc.Image = OMS.Properties.Resources.red_ball;

            chk_Packing.Checked = true;
            txt_Packing.Text = "";
            cmd_Packing.Text = "Action";
            cmd_Packing.Image = OMS.Properties.Resources.red_ball;

            chk_CFS.Checked = true;
            txt_CFS.Text = "";
            cmd_CFS.Text = "Action";
            cmd_CFS.Image = OMS.Properties.Resources.red_ball;

            chk_Mail_1.Checked = true;
            txt_Mail_1.Text = "";
            cmd_Mail_1.Text = "Action";
            cmd_Mail_1.Image = OMS.Properties.Resources.red_ball;

            chk_Mail_4.Checked = true;
            txt_Mail_4.Text = "";
            cmd_Mail_4.Text = "Action";
            cmd_Mail_4.Image = OMS.Properties.Resources.red_ball;
        }                

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ SHPR/CNEE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ POL SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ DELIVERY SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CARRIER/LINER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ CO-LOAD CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ POL AGENT CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ POD AGENT CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ ITEM CODE ]": { search_Code_Grid_View("ITEM_ID LIKE", "ITEM_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ SALES USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ OP PIC USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ CS PIC USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ SHED UP CODE ]": 
                        { 
                            search_Code_Grid_View("SHED_ID LIKE", "SHED_NAME LIKE", "", "", txt_DESC.Text.Trim(), "FIVE"); 
                            break; 
                        }
                    case "[ SHED DOWN CODE ]": { search_Code_Grid_View("SHED_ID LIKE", "SHED_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ TRUCKER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ TRUCKER PIC CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CLEARANCE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ INSURANCE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ CUSTOMER PIC CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CNEE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ CUSTOMS OFFICE ]": { search_Code_Grid_View("CUST_H_ID LIKE", "CUST_H_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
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
            switch ( sArg_Flag )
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

                case "FIVE":
                    //=====
                    {
                        DataTable dt_Imsi = f_co_shed.get_Full_Shed_Shipper(sArg_Key);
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
                case "[ SHPR/CNEE CODE ]": { pop_Cust_ID.Text = sCode; break; }
                case "[ POL SEA PORT CODE ]": { pop_POL.Text = sCode; break; }
                case "[ POD SEA PORT CODE ]": { pop_POD.Text = sCode; break; }
                case "[ DELIVERY SEA PORT CODE ]": { pop_Dli_Port_Code.Text = sCode; break; }
                case "[ CARRIER/LINER CODE ]": { pop_Carr.Text = sCode; break; }
                case "[ CO-LOAD CODE ]": { pop_CoLoad.Text = sCode; break; }
                case "[ POD AGENT CODE ]": { pop_POD_Agent.Text = sCode; break; }
                case "[ ITEM CODE ]": { pop_Item.Text = sCode; break; }
                case "[ SALES USER CODE ]": { pop_FM_Sales.Text = sCode; break; }
                case "[ OP PIC USER CODE ]": { pop_FM_OP.Text = sCode; break; }
                case "[ CS PIC USER CODE ]": { pop_FM_CS.Text = sCode; break; }
                case "[ SHED UP CODE ]": { pop_UP.Text = sCode; break; }
                case "[ SHED DOWN CODE ]": { pop_Down.Text = sCode; break; }
                case "[ TRUCKER CODE ]": { pop_Truck.Text = sCode; break; }
                case "[ TRUCKER PIC CODE ]": { pop_Truck_PIC_ID.Text = sCode; break; }
                case "[ CLEARANCE CODE ]": { pop_Clearance.Text = sCode; break; }
                case "[ INSURANCE CODE ]": { pop_Insurance.Text = sCode; break; }
                case "[ CUSTOMER PIC CODE ]": { pop_PIC_ID.Text = sCode; break; }
                // 2016-06-07 Booking Add Information 김도연
                case "[ CNEE CODE ]": { pop_Cnee.Text = sCode; break; }
                case "[ CUSTOMS OFFICE ]": { pop_Customs_Office.Text = sCode; break; }
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.ClosePopup();
            pop_Truck.ClosePopup();
            pop_Truck_PIC_ID.ClosePopup();
            pop_Clearance.ClosePopup();
            pop_Insurance.ClosePopup();

            pop_POL.ClosePopup();
            pop_POD.ClosePopup();
            pop_Carr.ClosePopup();
            pop_CoLoad.ClosePopup();
            pop_POD_Agent.ClosePopup();
            pop_Dli_Port_Code.ClosePopup();

            pop_Item.ClosePopup();
            pop_FM_Sales.ClosePopup();
            pop_FM_OP.ClosePopup();
            pop_FM_CS.ClosePopup();
            pop_UP.ClosePopup();

            pop_Down.ClosePopup();
            pop_PIC_ID.ClosePopup();
            pop_Cnee.ClosePopup();
            pop_Customs_Office.ClosePopup();

            //=====
            dt_POPUP.Dispose();
        }        

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sB_REF_No = "", sTemp = "", sClose_Flag = "";
            string sT_W = "", sReason_Exist = "";
            int iCntr_Count = 0;

            //=====
            sB_REF_No = txt_B_REF_No.Text.Trim();

            if (sB_REF_No == "") return;

            //=====
            DataTable dt_Search = new DataTable();
            DataTable dt_MASTER_DETAIL = new DataTable();
            DataTable dt_HOUSE_DETAIL = new DataTable();
            DataTable dt_BOOKING_ADD_CUSTOMER = new DataTable();
            SqlDataReader dr_master_list = null ;            
            SqlDataReader dr_holdcheck = null;

            //===== Form Clear
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

            frmBooking_Clear();

            //=====
            dt_Search = f_om_booking.NEW_get_Booking(sB_REF_No, "S", "O");

            if (dt_Search.Rows.Count > 0)
            {
                txt_J_B_REF_No.Text = txt_B_REF_No.Text.Trim();

                //=====
                pop_Cust_ID.Text = dt_Search.Rows[0]["CUST_ID"].ToString().Trim();
                txt_Cust_Name.Text = dt_Search.Rows[0]["CUST_NAME"].ToString().Trim();

                txt_J_B_REF_No.Text = txt_B_REF_No.Text.Trim();
                txt_J_CUST_ID.Text = pop_Cust_ID.Text;
                txt_J_CUST_Name.Text = txt_Cust_Name.Text;

                //=====
                dr_1 = f_co_sop.get_SOP(pop_Cust_ID.Text.Trim());

                if (dr_1.HasRows)
                {
                    cmd_Caution.Visible = true;
                }
                else
                {
                    cmd_Caution.Visible = false;
                }

                dr_1.Close();                

                dr_master_list = f_om_booking.get_Master_Detail(sB_REF_No, "S");
                if (dr_master_list.HasRows)
                {
                    while (dr_master_list.Read())
                    {
                        if (dr_master_list["MBL_NO"].ToString().Trim() != null && dr_master_list["MBL_NO"].ToString().Trim() != "")
                        {
                            if (cbo_MBL_No.Text == "") cbo_MBL_No.Text = dr_master_list["MBL_NO"].ToString().Trim();
                            cbo_MBL_No.Properties.Items.Add(dr_master_list["MBL_NO"].ToString().Trim());
                        }
                    }
                }
                dr_master_list.Close();
                cbo_MBL_No.Properties.Items.Add("");

                //===== Ordersheet에 등록된 Master No / House No 가져오기
                cbo_MBL_No_SelectedIndexChanged(null, null);

                pop_PIC_ID.Text = dt_Search.Rows[0]["CUST_PIC_ID"].ToString().Trim();
                txt_PIC_Name.Text = dt_Search.Rows[0]["CUST_PIC_NAME"].ToString().Trim();
                txt_Cust_TEL.Text = dt_Search.Rows[0]["CUST_TEL"].ToString().Trim();
                txt_Cust_FAX.Text = dt_Search.Rows[0]["CUST_FAX"].ToString().Trim();
                txt_Cust_EMail.Text = dt_Search.Rows[0]["CUST_EMAIL"].ToString().Trim();

                txt_PO_No.Text = dt_Search.Rows[0]["PO_NO"].ToString().Trim();

                pop_POL.Text = dt_Search.Rows[0]["POL_CODE"].ToString().Trim();
                txt_POL_Name.Text = dt_Search.Rows[0]["POL_NAME"].ToString().Trim();

                pop_POD.Text = dt_Search.Rows[0]["POD_CODE"].ToString().Trim();
                txt_POD_Name.Text = dt_Search.Rows[0]["POD_NAME"].ToString().Trim();

                pop_Dli_Port_Code.Text = dt_Search.Rows[0]["DELIVERY_PORT_CODE"].ToString().Trim();
                txt_Dli_Port_Name.Text = dt_Search.Rows[0]["DELIVERY_PORT_NAME"].ToString().Trim();

                txt_Vessel.Text = dt_Search.Rows[0]["VESSEL"].ToString().Trim();
                txt_Voyage.Text = dt_Search.Rows[0]["VOYAGE"].ToString().Trim();

                pop_Carr.Text = dt_Search.Rows[0]["CARRIER_CODE"].ToString().Trim();
                txt_Carr_Name.Text = dt_Search.Rows[0]["CARRIER_NAME"].ToString().Trim();

                pop_CoLoad.Text = dt_Search.Rows[0]["COLOAD_CODE"].ToString().Trim();
                txt_CoLoad_Name.Text = dt_Search.Rows[0]["COLOAD_NAME"].ToString().Trim();

                pop_POD_Agent.Text = dt_Search.Rows[0]["AGENT_CODE"].ToString().Trim();
                txt_Agent_POD_Name.Text = dt_Search.Rows[0]["AGENT_NAME"].ToString().Trim();

                pop_Item.Text = dt_Search.Rows[0]["ITEM_CODE"].ToString().Trim();
                txt_Item_Name.Text = dt_Search.Rows[0]["ITEM_NAME"].ToString().Trim();

                txt_Booking_No.Text = dt_Search.Rows[0]["BOOKING_NO"].ToString().Trim();

                cbo_M_Term.Text = dt_Search.Rows[0]["FR_M_TERM"].ToString().Trim();
                cbo_Term.Text = dt_Search.Rows[0]["FR_TERM"].ToString().Trim();

                txt_PKG_QTY.Text = dt_Search.Rows[0]["PKG_QTY"].ToString().Trim();
                if (txt_PKG_QTY.Text != "") txt_PKG_QTY.Text = string.Format("{0:#,##0.###}", double.Parse(txt_PKG_QTY.Text.Trim()));

                cbo_UNIT.Text = dt_Search.Rows[0]["PKG_UNIT"].ToString().Trim();

                txt_G_WT.Text = dt_Search.Rows[0]["G_WT"].ToString().Trim();
                if (txt_G_WT.Text.Trim() != "") txt_G_WT.Text = string.Format("{0:#,##0.###}", double.Parse(txt_G_WT.Text.Trim()));

                txt_Dimension.Text = dt_Search.Rows[0]["DIMENSION"].ToString().Trim();
                if (txt_Dimension.Text.Trim() != "") txt_Dimension.Text = string.Format("{0:#,##0.###}", double.Parse(txt_Dimension.Text.Trim()));
                
                if (dt_Search.Rows[0]["DIRECT_BL"].ToString() == "Y")
                    chk_Direct_BL.Checked = true;
                else
                    chk_Direct_BL.Checked = false;

                //===== cbo_CargoType 변경되는 순간 CY 체크 하여 FCL/LCL 표기 자동 변경
                cbo_CargoType.Text = dt_Search.Rows[0]["CARGO_TYPE"].ToString();

                if (dt_Search.Rows[0]["INBOUND_SHPR_NAME"].ToString().Trim() == "1")
                {
                    chk_hbl.Checked = true;
                }

                //===== cbo_CargoType 변경되는 순간 CY 체크 하여 FCL/LCL 표기 자동 변경 무시
                if (dt_Search.Rows[0]["FCL_LCL"].ToString() == "F")
                    rad_FCL.Checked = true;
                else
                    rad_LCL.Checked = true;

                txt_CNTR_QTY.Text = dt_Search.Rows[0]["CNTR_QTY"].ToString().Trim();

                sTemp = dt_Search.Rows[0]["CARGO_C_TM"].ToString().Trim();
                if (sTemp.ToString() != "")
                {
                    //=====                            
                    if (sTemp.Length == 12)
                    {
                        txt_Cargo_Close_Time.Text = sTemp.Substring(8, 4);
                        dtm_Cargo_C_TM.Text = sTemp.Substring(0, 8);
                    }

                    if (sTemp.Length <= 8)
                        dtm_Cargo_C_TM.Text = sTemp.Substring(0, sTemp.Length);

                    if (sTemp.Length >= 9 && sTemp.Length <= 11)
                    {
                        txt_Cargo_Close_Time.Text = sTemp.Substring(8, sTemp.Length - 8);
                        dtm_Cargo_C_TM.Text = sTemp.Substring(0, 8);
                    }
                }

                sTemp = dt_Search.Rows[0]["DOCU_C_TM"].ToString().Trim();
                if (sTemp.ToString() != "")
                {
                    //=====                            
                    if (sTemp.Length == 12)
                    {
                        txt_Doc_Close_Time.Text = sTemp.Substring(8, 4);
                        dtm_DOCU_C_TM.Text = sTemp.Substring(0, 8);
                    }

                    if (sTemp.Length <= 8)
                        dtm_DOCU_C_TM.Text = sTemp.Substring(0, sTemp.Length);

                    if (sTemp.Length >= 9 && sTemp.Length <= 11)
                    {
                        txt_Doc_Close_Time.Text = sTemp.Substring(8, sTemp.Length - 8);
                        dtm_DOCU_C_TM.Text = sTemp.Substring(0, 8);
                    }
                }

                sTemp = dt_Search.Rows[0]["PICKUP_TM"].ToString().Trim();
                if (sTemp.ToString() != "")
                {
                    //=====                            
                    if (sTemp.Length == 12)
                    {
                        txt_Pickup_Time.Text = sTemp.Substring(8, 4);
                        dtm_Pickup_TM.Text = sTemp.Substring(0, 8);
                    }

                    if (sTemp.Length <= 8)
                        dtm_Pickup_TM.Text = sTemp.Substring(0, sTemp.Length);

                    if (sTemp.Length >= 9 && sTemp.Length <= 11)
                    {
                        txt_Pickup_Time.Text = sTemp.Substring(8, sTemp.Length - 8);
                        dtm_Pickup_TM.Text = sTemp.Substring(0, 8);
                    }
                }
                pop_UP.Text = dt_Search.Rows[0]["UP_CODE"].ToString().Trim();
                txt_Up_Name.Text = dt_Search.Rows[0]["UP_PLACE"].ToString().Trim();
                pop_Down.Text = dt_Search.Rows[0]["DOWN_CODE"].ToString().Trim();
                txt_Down_Name.Text = dt_Search.Rows[0]["DOWN_PLACE"].ToString().Trim();
                txt_Place_Seq.Text = dt_Search.Rows[0]["PICKUP_ID"].ToString().Trim();
                txt_Place_TEL.Text = dt_Search.Rows[0]["PICKUP_TEL"].ToString().Trim();
                txt_Place_PIC.Text = dt_Search.Rows[0]["PICKUP_PIC"].ToString().Trim();
                txt_Place_Addr.Text = dt_Search.Rows[0]["PICKUP_PLACE"].ToString().Trim();

                //===== 2016-08-05 반입지 정보 추가
                txt_Bring_Seq.Text = dt_Search.Rows[0]["BRING_ID"].ToString().Trim();
                txt_Bring_TEL.Text = dt_Search.Rows[0]["BRING_TEL"].ToString().Trim();
                txt_Bring_PIC.Text = dt_Search.Rows[0]["BRING_PIC"].ToString().Trim();
                txt_Bring_Addr.Text = dt_Search.Rows[0]["BRING_PLACE"].ToString().Trim();

                dtm_Port_1_ETD.Text = dt_Search.Rows[0]["PORT_1_ETD"].ToString().Trim();
                dtm_Port_1_ETA.Text = dt_Search.Rows[0]["PORT_1_ETA"].ToString().Trim();
                dtm_Dli_ETA.Text = dt_Search.Rows[0]["DLI_ETA"].ToString().Trim();

                pop_FM_Sales.Text = dt_Search.Rows[0]["FM_SALES_ID"].ToString().Trim();
                txt_FM_Sales_Name.Text = dt_Search.Rows[0]["FM_SALES_NAME"].ToString().Trim();
                pop_FM_OP.Text = dt_Search.Rows[0]["FM_OP_ID"].ToString().Trim();
                txt_FM_OP_Name.Text = dt_Search.Rows[0]["FM_OP_NAME"].ToString().Trim();
                pop_FM_CS.Text = dt_Search.Rows[0]["FM_CS_ID"].ToString().Trim();
                txt_FM_CS_Name.Text = dt_Search.Rows[0]["FM_CS_NAME"].ToString().Trim();
                txt_WriteBy.Text = dt_Search.Rows[0]["W_ID"].ToString().Trim();
                txt_Booking_DT.Text = Common.convert_8_DateTime(dt_Search.Rows[0]["BOOKING_DT"].ToString().Trim());

                pop_Truck.Text = dt_Search.Rows[0]["TRUCK_ID"].ToString().Trim();
                txt_Truck_Name.Text = dt_Search.Rows[0]["TRUCK_NAME"].ToString().Trim();
                pop_Truck_PIC_ID.Text = dt_Search.Rows[0]["TRUCK_PIC_ID"].ToString().Trim();
                txt_Truck_PIC_Name.Text = dt_Search.Rows[0]["TRUCK_PIC_NAME"].ToString().Trim();
                txt_Truck_PIC_Email.Text = dt_Search.Rows[0]["TRUCK_PIC_MAIL"].ToString().Trim();
                if (dt_Search.Rows[0]["TRUCK_PICKUP_MAIL_ORDER_TM"].ToString().Trim().Length == 12)
                    txt_Truck_Order_Send_Date.Text = Common.convert_12_DateTime(dt_Search.Rows[0]["TRUCK_PICKUP_MAIL_ORDER_TM"].ToString().Trim());
                else
                    txt_Truck_Order_Send_Date.Text = "";

                txt_Truck_Order_Confirm_Date.Text = dt_Search.Rows[0]["TRUCK_PICKUP_ORDER_CONFIRM_TM"].ToString().Trim();
                
                pop_Clearance.Text = dt_Search.Rows[0]["CLEARANCE_ID"].ToString().Trim();
                txt_Clearance_Name.Text = dt_Search.Rows[0]["CLEARANCE_NAME"].ToString().Trim();
                pop_Insurance.Text = dt_Search.Rows[0]["INSURANCE_ID"].ToString().Trim();
                txt_Insurance_Name.Text = dt_Search.Rows[0]["INSURANCE_NAME"].ToString().Trim();

                // 2016 - 06 - 23 김도연 Sales Number 추가
                txt_Sales_No.Text = dt_Search.Rows[0]["SALES_NO"].ToString().Trim();

                // 2016 - 06 - 28 김도연 D/G Cargo 추가
                if (dt_Search.Rows[0]["DG_CARGO"].ToString() == "Y")
                    chk_DG_Cargo.Checked = true;
                else
                    chk_DG_Cargo.Checked = false;


                sClose_Flag = dt_Search.Rows[0]["CLOSE_FLAG"].ToString().Trim();
                if (sClose_Flag == "Y")
                {
                    rad_Lock.Checked = true;
                    rad_Unlock.Checked = false;
                }
                else
                {
                    rad_Lock.Checked = false;
                    rad_Unlock.Checked = true;
                }

                mom_Remark.Text = dt_Search.Rows[0]["REMARK_1"].ToString().Trim();

                mom_Remark2.Text = dt_Search.Rows[0]["REMARK_2"].ToString().Trim();

                //if (dt_Search.Rows[0]["REMARK_2"].ToString().Trim()!="")                
                //    mom_Remark.Text = mom_Remark.Text + "\r\n" + dt_Search.Rows[0]["REMARK_2"].ToString().Trim();
                //if (dt_Search.Rows[0]["REMARK_3"].ToString().Trim() != "")
                //    mom_Remark.Text = mom_Remark.Text + "\r\n" + dt_Search.Rows[0]["REMARK_3"].ToString().Trim();
                //if (dt_Search.Rows[0]["REMARK_4"].ToString().Trim() != "")
                //    mom_Remark.Text = mom_Remark.Text + "\r\n" + dt_Search.Rows[0]["REMARK_4"].ToString().Trim();
                //if (dt_Search.Rows[0]["REMARK_5"].ToString().Trim() != "")
                //    mom_Remark.Text = mom_Remark.Text + "\r\n" + dt_Search.Rows[0]["REMARK_5"].ToString().Trim();
                
                //txt_Remark_1.Text = dt_Search.Rows[0]["REMARK_1"].ToString().Trim();
                //txt_Remark_2.Text = dt_Search.Rows[0]["REMARK_2"].ToString().Trim();
                //txt_Remark_3.Text = dt_Search.Rows[0]["REMARK_3"].ToString().Trim();
                //txt_Remark_4.Text = dt_Search.Rows[0]["REMARK_4"].ToString().Trim();
                //txt_Remark_5.Text = dt_Search.Rows[0]["REMARK_5"].ToString().Trim();

                dtm_Cargo_C_TM.Text = dtm_Cargo_C_TM.Text.Trim();
                txt_Cargo_Close_Time.Text = txt_Cargo_Close_Time.Text.Trim();
                dtm_DOCU_C_TM.Text = dtm_DOCU_C_TM.Text.Trim();
                txt_Doc_Close_Time.Text = txt_Doc_Close_Time.Text.Trim();
                dtm_Port_1_ETD.Text = dtm_Port_1_ETD.Text.Trim();
                dtm_Port_1_ETA.Text = dtm_Port_1_ETA.Text.Trim();
                dtm_Pickup_TM.Text = dtm_Pickup_TM.Text.Trim();
                txt_Pickup_Time.Text = txt_Pickup_Time.Text.Trim();

                //txt_Profit.Text = dt_Search.Rows[0]["PROFIT"].ToString().Trim();

                //if (Common.comVarUserID != txt_WriteBy.Text)
                //{
                //    if (txt_Profit.Text != "")
                //        txt_Profit.Text = "******";
                //}
                //else
                //{
                //    if (txt_Profit.Text != "") txt_Profit.Text = string.Format("{0:#,###}", Convert.ToDouble(txt_Profit.Text));
                //}

                //===== 2016-06-03 김도연 Booking Code ( CNEE , P/O Number , Invoice Number )
                pop_Cnee.Text = dt_Search.Rows[0]["CNEE_CODE"].ToString().Trim();
                txt_Cnee_Name.Text = dt_Search.Rows[0]["CNEE_NAME"].ToString().Trim();
                txt_Inv_Number.Text = dt_Search.Rows[0]["INV_NO"].ToString().Trim();

                txt_Work_List.Text = dt_Search.Rows[0]["WORK_LIST"].ToString();

                pop_Customs_Office.Text = dt_Search.Rows[0]["CUST_H_ID"].ToString().Trim();
                txt_Customs_Office.Text = dt_Search.Rows[0]["CUST_H_NAME"].ToString().Trim();

                if (dt_Search.Rows[0]["BACK_OFFICE"].ToString().Trim() == "Y")
                {
                    chk_Back_Office_Input.Checked = true;
                }

                //===== SR HOLD 여부 체크               
                dr_holdcheck = f_co_backoffice_chklist.get_Backoffice_Check_OMS_No(sB_REF_No);
                if (dr_holdcheck.HasRows)
                {
                    dr_holdcheck.Read();
                    if (dr_holdcheck["sr_hold"].ToString().Trim() == "Y")
                        chk_Back_Office_SR_Hold.Checked = true;                   

                }
                dr_holdcheck.Close();               

                txt_Target_Copy_Bl_No.Text = dt_Search.Rows[0]["HBL_NO_TARGET"].ToString().Trim();

                //===== 업로드된 파일 정보 표기    
                panel_File_List.Enabled = true;

                if (dt_Search.Rows[0]["CIPLONLY_F_NAME"].ToString().Trim() != "")
                {
                    cmd_CIPLOnly_Img.Enabled = true;
                    string sFile_Name_Temp = dt_Search.Rows[0]["CIPLONLY_F_NAME"].ToString().Trim();
                    int iExt_Index = sFile_Name_Temp.LastIndexOf(".");
                    switch (sFile_Name_Temp.Substring(iExt_Index))
                    {
                        case ".pdf": { Server_listView_CIPLOnly.Items.Add(sFile_Name_Temp, 0); chk_CIPL.Enabled = true; chk_CIPLOnly_Img.Enabled = true; chk_CIPL.Checked = true; chk_CIPLOnly_Img.Checked = true; break; } //===== PDF 파일이면 체크박스 활성화
                        case ".PDF": { Server_listView_CIPLOnly.Items.Add(sFile_Name_Temp, 0); chk_CIPL.Enabled = true; chk_CIPLOnly_Img.Enabled = true; chk_CIPL.Checked = true; chk_CIPLOnly_Img.Checked = true; break; } //===== PDF 파일이면 체크박스 활성화
                        case ".xdw": { Server_listView_CIPLOnly.Items.Add(sFile_Name_Temp, 1); break; }
                        case ".xlsx": { Server_listView_CIPLOnly.Items.Add(sFile_Name_Temp, 2); break; }
                        case ".xls": { Server_listView_CIPLOnly.Items.Add(sFile_Name_Temp, 2); break; }
                        default: { Server_listView_CIPLOnly.Items.Add(sFile_Name_Temp, 3); break; }
                    }    
                }

                if (dt_Search.Rows[0]["CIPLPARTNER_F_NAME"].ToString().Trim() != "")
                {
                    cmd_CIPLPartner_Img.Enabled = true;
                    string sFile_Name_Temp = dt_Search.Rows[0]["CIPLPARTNER_F_NAME"].ToString().Trim();
                    int iExt_Index = sFile_Name_Temp.LastIndexOf(".");
                    switch (sFile_Name_Temp.Substring(iExt_Index))
                    {
                        case ".pdf": { Server_listView_CIPLPartner.Items.Add(sFile_Name_Temp, 0);  break; } //===== Partner CI/PL은 S/R 생성할 필요 없음
                        case ".PDF": { Server_listView_CIPLPartner.Items.Add(sFile_Name_Temp, 0); break; } //===== Partner CI/PL은 S/R 생성할 필요 없음
                        case ".xdw": { Server_listView_CIPLPartner.Items.Add(sFile_Name_Temp, 1); break; }
                        case ".xlsx": { Server_listView_CIPLPartner.Items.Add(sFile_Name_Temp, 2); break; }
                        case ".xls": { Server_listView_CIPLPartner.Items.Add(sFile_Name_Temp, 2); break; }
                        default: { Server_listView_CIPLPartner.Items.Add(sFile_Name_Temp, 3); break; }
                    }
                }

                if (dt_Search.Rows[0]["MBLD_F_NAME"].ToString().Trim() != "")
                {
                    cmd_MBLD_Img.Enabled = true;
                    string sFile_Name_Temp = dt_Search.Rows[0]["MBLD_F_NAME"].ToString().Trim();
                    int iExt_Index = sFile_Name_Temp.LastIndexOf(".");
                    switch (sFile_Name_Temp.Substring(iExt_Index))
                    {
                        case ".pdf": { Server_listView_MBLD.Items.Add(sFile_Name_Temp, 0); chk_MBLD.Enabled = true; chk_MBLD_Img.Enabled = true; chk_MBLD.Checked = true; chk_MBLD_Img.Checked = true; break; } //===== PDF 파일이면 체크박스 활성화
                        case ".PDF": { Server_listView_MBLD.Items.Add(sFile_Name_Temp, 0); chk_MBLD.Enabled = true; chk_MBLD_Img.Enabled = true; chk_MBLD.Checked = true; chk_MBLD_Img.Checked = true; break; } //===== PDF 파일이면 체크박스 활성화
                        case ".xdw": { Server_listView_MBLD.Items.Add(sFile_Name_Temp, 1); break; }
                        case ".xlsx": { Server_listView_MBLD.Items.Add(sFile_Name_Temp, 2); break; }
                        case ".xls": { Server_listView_MBLD.Items.Add(sFile_Name_Temp, 2); break; }
                        default: { Server_listView_MBLD.Items.Add(sFile_Name_Temp, 3); break; }
                    }                                                              
                }

                if (dt_Search.Rows[0]["MBLF_F_NAME"].ToString().Trim() != "")
                {
                    cmd_MBLF_Img.Enabled = true;
                    string sFile_Name_Temp = dt_Search.Rows[0]["MBLF_F_NAME"].ToString().Trim();
                    int iExt_Index = sFile_Name_Temp.LastIndexOf(".");
                    switch (sFile_Name_Temp.Substring(iExt_Index))
                    {
                        case ".pdf": { Server_listView_MBLF.Items.Add(sFile_Name_Temp, 0); chk_MBLF.Enabled = true; chk_MBLF_Img.Enabled = true; chk_MBLF.Checked = true; chk_MBLF_Img.Checked = true; break; } //===== PDF 파일이면 체크박스 활성화
                        case ".PDF": { Server_listView_MBLF.Items.Add(sFile_Name_Temp, 0); chk_MBLF.Enabled = true; chk_MBLF_Img.Enabled = true; chk_MBLF.Checked = true; chk_MBLF_Img.Checked = true; break; } //===== PDF 파일이면 체크박스 활성화
                        case ".xdw": { Server_listView_MBLF.Items.Add(sFile_Name_Temp, 1); break; }
                        case ".xlsx": { Server_listView_MBLF.Items.Add(sFile_Name_Temp, 2); break; }
                        case ".xls": { Server_listView_MBLF.Items.Add(sFile_Name_Temp, 2); break; }
                        default: { Server_listView_MBLF.Items.Add(sFile_Name_Temp, 3); break; }
                    }                                                             
                }

                if (dt_Search.Rows[0]["CIPL_F_NAME"].ToString().Trim() != "")
                {
                    cmd_SR_Img.Enabled = true;
                    string sFile_Name_Temp = dt_Search.Rows[0]["CIPL_F_NAME"].ToString().Trim();
                    int iExt_Index = sFile_Name_Temp.LastIndexOf(".");
                    switch (sFile_Name_Temp.Substring(iExt_Index))
                    {
                        case ".pdf": { Server_listView_SR.Items.Add(sFile_Name_Temp, 0); break; } //===== S/R은 체크 박스 없음
                        case ".PDF": { Server_listView_SR.Items.Add(sFile_Name_Temp, 0); break; } //===== S/R은 체크 박스 없음
                        case ".xdw": { Server_listView_SR.Items.Add(sFile_Name_Temp, 1); break; }
                        case ".xlsx": { Server_listView_SR.Items.Add(sFile_Name_Temp, 2); break; }
                        case ".xls": { Server_listView_SR.Items.Add(sFile_Name_Temp, 2); break; }
                        default: { Server_listView_SR.Items.Add(sFile_Name_Temp, 3); break; }
                    }                                        
                }

                if (dt_Search.Rows[0]["CUSTOMS_F_NAME"].ToString().Trim() != "")
                {
                    cmd_Customs_Img.Enabled = true;
                    string sFile_Name_Temp = dt_Search.Rows[0]["CUSTOMS_F_NAME"].ToString().Trim();
                    int iExt_Index = sFile_Name_Temp.LastIndexOf(".");
                    switch (sFile_Name_Temp.Substring(iExt_Index))
                    {
                        case ".pdf": { Server_listView_Customs.Items.Add(sFile_Name_Temp, 0); chk_Add1.Enabled = true; chk_Customs_Img.Enabled = true; chk_Add1.Checked = true; chk_Customs_Img.Checked = true; break; } //===== PDF 파일이면 체크박스 활성화
                        case ".PDF": { Server_listView_Customs.Items.Add(sFile_Name_Temp, 0); chk_Add1.Enabled = true; chk_Customs_Img.Enabled = true; chk_Add1.Checked = true; chk_Customs_Img.Checked = true; break; } //===== PDF 파일이면 체크박스 활성화
                        case ".xdw": { Server_listView_Customs.Items.Add(sFile_Name_Temp, 1); break; }
                        case ".xlsx": { Server_listView_Customs.Items.Add(sFile_Name_Temp, 2); break; }
                        case ".xls": { Server_listView_Customs.Items.Add(sFile_Name_Temp, 2); break; }
                        default: { Server_listView_Customs.Items.Add(sFile_Name_Temp, 3); break; }
                    }
                }

                if (dt_Search.Rows[0]["CUSTOMS2_F_NAME"].ToString().Trim() != "")
                {
                    cmd_Customs2_Img.Enabled = true;
                    string sFile_Name_Temp = dt_Search.Rows[0]["CUSTOMS2_F_NAME"].ToString().Trim();
                    int iExt_Index = sFile_Name_Temp.LastIndexOf(".");
                    switch (sFile_Name_Temp.Substring(iExt_Index))
                    {
                        case ".pdf": { Server_listView_Customs2.Items.Add(sFile_Name_Temp, 0); chk_Add2.Enabled = true; chk_Customs2_Img.Enabled = true; chk_Add2.Checked = true; chk_Customs2_Img.Checked = true; break; } //===== PDF 파일이면 체크박스 활성화
                        case ".PDF": { Server_listView_Customs2.Items.Add(sFile_Name_Temp, 0); chk_Add2.Enabled = true; chk_Customs2_Img.Enabled = true; chk_Add2.Checked = true; chk_Customs2_Img.Checked = true; break; } //===== PDF 파일이면 체크박스 활성화
                        case ".xdw": { Server_listView_Customs2.Items.Add(sFile_Name_Temp, 1); break; }
                        case ".xlsx": { Server_listView_Customs2.Items.Add(sFile_Name_Temp, 2); break; }
                        case ".xls": { Server_listView_Customs2.Items.Add(sFile_Name_Temp, 2); break; }
                        default: { Server_listView_Customs2.Items.Add(sFile_Name_Temp, 3); break; }
                    }
                }
                

                //===== S/R Creation 체크
                //===== Booking Data가 있다면 Booking Data 활성화
                chk_Booking.Enabled = true;
                chk_Booking_Img.Enabled = true;
                chk_Booking.Checked = true;
                chk_Booking_Img.Checked = true;
                                                                               
                //===== 컨테이너 정보
                
                dr_1 = f_om_booking_cntr.get_Booking_cntr(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {                                     
                    while (dr_1.Read())
                    {
                        grd_CNTR_View.AddNewRow();
                        iRowHandle = grd_CNTR_View.GetRowHandle(grd_CNTR_View.DataRowCount);

                        sT_W = dr_1["T_W"].ToString().Trim();
                        if (sT_W != "")
                        {
                            if (char.IsDigit(sT_W, 0))
                                sT_W = string.Format("{0:#,##0.##}", double.Parse(sT_W));
                        }                                            
                        grd_CNTR_View.SetRowCellValue(iRowHandle, grd_CNTR_View.Columns["cntr_no"], dr_1["CNTR_NO"].ToString().Trim());
                        grd_CNTR_View.SetRowCellValue(iRowHandle, grd_CNTR_View.Columns["seal_no"], dr_1["SEAL_NO"].ToString().Trim());
                        grd_CNTR_View.SetRowCellValue(iRowHandle, grd_CNTR_View.Columns["t_w"], sT_W);
                        iCntr_Count++;
                    }
                }                                               
                dr_1.Close();              
                grd_CNTR_View.RefreshData();

                txt_CNTR_Total_Count.Text = iCntr_Count.ToString();

                Application.DoEvents();

                //===== Dimension 정보 확인
                dr_1 = f_om_booking_dimension.get_Dimension(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                    cmd_CBM.Text = "[ CBM.. Exist ]";
                else
                    cmd_CBM.Text = "[ CBM ]";

                dr_1.Close();

                //=====
                sReason_Exist = f_om_booking_modi_reason.get_Booking_Modi_Reason_Count(txt_B_REF_No.Text.Trim().Trim());
                if (sReason_Exist != "0")
                    cmd_REASON_Exist.Visible = true;
                else
                    cmd_REASON_Exist.Visible = false;

                //===== Job Process Check 부분
                display_Job_Process_Check(txt_B_REF_No.Text.Trim(), pop_Cust_ID.Text);
                cmd_DB_Sync.Visible = false;

                //=====  웹 트럭 정보에서 가져올 컨테이너 정보가 있는지 체크
                dr_1 = f_web_truck_trans_info.get_Truck_Trans(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    cmd_Truck_Data.Enabled = true;
                }                
                dr_1.Close();

            }
            else
            {
                //=====
                XtraMessageBox.Show("Booking Data not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                //pop_Cust_ID.Focus();
            }

            dt_Search.Dispose();

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }
        public void display_Job_Process_Check(string sArg_B_REF_No, string sArg_CUST_ID)
        {
            //=====
            string sCustoms_Check, sCustoms_Name, sCustoms_ACT;
            string sTruck_Arrangement_Check, sTruck_Arrangement_Name, sTruck_Arrangement_ACT;
            string sInsu_Check, sInsu_Name, sInsu_ACT;
            string sDoc_Check, sDoc_ACT;
            string sPacking_Check, sPacking_Name, sPacking_ACT;
            string sCFS_Check, sCFS_Name, sCFS_ACT;
            string sMail_0_Check, sMail_0_Send_DT, sMail_0_ACT;
            string sMail_1_Check, sMail_1_Send_DT, sMail_1_ACT;
            string sMail_4_Check, sMail_4_Send_DT, sMail_4_ACT;

            //=====
            if (sArg_B_REF_No == "" && sArg_CUST_ID == "") return;

            //=====
            clear_Job_Process_Check();

            //===== 고객 Code 로 만 조회
            dr_1 = f_om_job_check.get_Job_Check(sArg_B_REF_No, sArg_CUST_ID);

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sCustoms_Check = dr_1["customs_chk"].ToString().Trim();

                    sCustoms_Name = dr_1["customs_comp"].ToString().Trim();
                    if (sCustoms_Check == "Y")
                    {
                        chk_Customs.Checked = true;
                        txt_Customs.Text = sCustoms_Name;
                    }
                    else
                        chk_Customs.Checked = false;

                    sCustoms_ACT = dr_1["customs_act"].ToString().Trim();
                    if (sCustoms_ACT == "Y")
                    {
                        cmd_Customs.Text = "Done";
                        cmd_Customs.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Customs.Text = "Action";
                        cmd_Customs.Image = OMS.Properties.Resources.red_ball;
                    }

                    //=====
                    sTruck_Arrangement_Check = dr_1["truck_chk"].ToString().Trim();

                    sTruck_Arrangement_Name = dr_1["truck_comp"].ToString().Trim();
                    if (sTruck_Arrangement_Check == "Y")
                    {
                        chk_Truck_Arrangement.Checked = true;
                        txt_Truck_Arrangement.Text = sTruck_Arrangement_Name;
                    }
                    else
                        chk_Truck_Arrangement.Checked = false;

                    sTruck_Arrangement_ACT = dr_1["truck_act"].ToString().Trim();
                    if (sTruck_Arrangement_ACT == "Y")
                    {
                        cmd_Truck_Arrangement.Text = "Done";
                        cmd_Truck_Arrangement.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Truck_Arrangement.Text = "Action";
                        cmd_Truck_Arrangement.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Insurance
                    sInsu_Check = dr_1["insu_chk"].ToString().Trim();

                    sInsu_Name = dr_1["insu_comp"].ToString().Trim();
                    if (sInsu_Check == "Y")
                    {
                        chk_Insu.Checked = true;
                        txt_Insu.Text = sInsu_Name;
                    }
                    else
                        chk_Insu.Checked = false;

                    sInsu_ACT = dr_1["insu_act"].ToString().Trim();
                    if (sInsu_ACT == "Y")
                    {
                        cmd_Insu.Text = "Done";
                        cmd_Insu.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Insu.Text = "Action";
                        cmd_Insu.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Document
                    sDoc_Check = dr_1["doc_chk"].ToString().Trim();

                    if (sDoc_Check == "Y")
                        chk_Doc.Checked = true;
                    else
                        chk_Doc.Checked = false;

                    sDoc_ACT = dr_1["doc_act"].ToString().Trim();
                    if (sDoc_ACT == "Y")
                    {
                        cmd_Doc.Text = "Done";
                        cmd_Doc.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Doc.Text = "Action";
                        cmd_Doc.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Packing
                    sPacking_Check = dr_1["packing_chk"].ToString().Trim();

                    sPacking_Name = dr_1["packing_comp"].ToString().Trim();
                    if (sPacking_Check == "Y")
                    {
                        chk_Packing.Checked = true;
                        txt_Packing.Text = sPacking_Name;
                    }
                    else
                        chk_Packing.Checked = false;

                    sPacking_ACT = dr_1["packing_act"].ToString().Trim();
                    if (sPacking_ACT == "Y")
                    {
                        cmd_Packing.Text = "Done";
                        cmd_Packing.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Packing.Text = "Action";
                        cmd_Packing.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== CFS
                    sCFS_Check = dr_1["cfs_chk"].ToString().Trim();

                    sCFS_Name = dr_1["cfs_comp"].ToString().Trim();
                    if (sCFS_Check == "Y")
                    {
                        chk_CFS.Checked = true;
                        txt_CFS.Text = sCFS_Name;
                    }
                    else
                        chk_CFS.Checked = false;

                    sCFS_ACT = dr_1["cfs_act"].ToString().Trim();
                    if (sCFS_ACT == "Y")
                    {
                        cmd_CFS.Text = "Done";
                        cmd_CFS.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_CFS.Text = "Action";
                        cmd_CFS.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Mail 0
                    sMail_0_Check = dr_1["mail_0_chk"].ToString().Trim();

                    sMail_0_Send_DT = dr_1["mail_0_send_dt"].ToString().Trim();
                    if (sMail_0_Check == "Y")
                    {
                        chk_Mail_0.Checked = true;
                        if (sMail_0_Send_DT != "" && sMail_0_Send_DT != null) txt_Mail_0.Text = Common.convert_12_DateTime(sMail_0_Send_DT);
                    }
                    else
                        chk_Mail_0.Checked = false;

                    sMail_0_ACT = dr_1["mail_0_act"].ToString().Trim();
                    if (sMail_0_ACT == "Y")
                    {
                        cmd_Mail_0.Text = "Done";
                        cmd_Mail_0.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Mail_0.Text = "Action";
                        cmd_Mail_0.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Mail 1
                    sMail_1_Check = dr_1["mail_1_chk"].ToString().Trim();

                    sMail_1_Send_DT = dr_1["mail_1_send_dt"].ToString().Trim();
                    if (sMail_1_Check == "Y")
                    {
                        chk_Mail_1.Checked = true;
                        if (sMail_1_Send_DT != "" && sMail_1_Send_DT != null) txt_Mail_1.Text = Common.convert_12_DateTime(sMail_1_Send_DT);
                    }
                    else
                        chk_Mail_1.Checked = false;

                    sMail_1_ACT = dr_1["mail_1_act"].ToString().Trim();
                    if (sMail_1_ACT == "Y")
                    {
                        cmd_Mail_1.Text = "Done";
                        cmd_Mail_1.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Mail_1.Text = "Action";
                        cmd_Mail_1.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Mail 4
                    sMail_4_Check = dr_1["mail_4_chk"].ToString().Trim();

                    sMail_4_Send_DT = dr_1["mail_4_send_dt"].ToString().Trim();
                    if (sMail_4_Check == "Y")
                    {
                        chk_Mail_4.Checked = true;
                        if (sMail_4_Send_DT != "" && sMail_4_Send_DT != null) txt_Mail_4.Text = Common.convert_12_DateTime(sMail_4_Send_DT);
                    }
                    else
                        chk_Mail_4.Checked = false;

                    sMail_4_ACT = dr_1["mail_4_act"].ToString().Trim();
                    if (sMail_4_ACT == "Y")
                    {
                        cmd_Mail_4.Text = "Done";
                        cmd_Mail_4.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Mail_4.Text = "Action";
                        cmd_Mail_4.Image = OMS.Properties.Resources.red_ball;
                    }
                }
            }
            dr_1.Close();

        }

        public void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            DataTable dt_Search = new DataTable();
            string sSet_No = "", sResult = "", sHBL_No_Text = "", sMBL_No_Text = "" ;
            bool bChk_Backup;
            string sSR_HOLD;
            string sB_Ref_No;
            string sTime_Temp = "";

            //=====
            if (txt_Cust_Name.Text == "") return;

            if (cbo_CargoType.Text == "") { XtraMessageBox.Show("Please Check CargoType... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }

            //===== 마감 여부 Check
            if (rad_Lock.Checked == true)
            {
                XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ Display Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }
            else
            {
                sResult = f_om_booking.get_Booking_Close(txt_B_REF_No.Text.Trim());
                if (sResult == "Y")
                {
                    XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ DB Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }
            }

            //===== 전년도 입력값 차단 
            if (dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")            
            {
                string sSys_Date = null, sPort_ETA = null;
                sSys_Date = Common.comVarUserDate.Substring(0, 4);
                sPort_ETA = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "").Substring(0, 4);
                if ((int.Parse(sPort_ETA) - int.Parse(sSys_Date)) < 0)
                {
                    XtraMessageBox.Show("Year input is problem. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    dtm_Port_1_ETD.Focus();
                    return;
                }
            }

            if (txt_Booking_No.Text != "")
            {
                sB_Ref_No = "";

                //===== Booking No를 사용한 자료가 있는지 체크하여 알림만 띄움
                if (txt_B_REF_No.Text.Trim() == "")
                    dr_1 = f_om_booking.get_Booking_No(txt_Booking_No.Text.Trim());
                else
                    dr_1 = f_om_booking.get_Booking_No2(txt_Booking_No.Text.Trim(), txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();
                    sB_Ref_No = dr_1["B_REF_NO"].ToString();
                }
                dr_1.Close();

                if (sB_Ref_No != "")
                {
                    DialogResult sYesNo = XtraMessageBox.Show("Booking No is already used in Reference No:" + sB_Ref_No + "\0\0\0   \nDo you want to continue ...?", "[ Continue ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                        return;
                }
            }
           
            //===== 시간 4자리 등록 체크
            sTime_Temp = "";
            sTime_Temp = txt_Pickup_Time.Text.Trim().Replace(":", "").Replace("_", "");
            if (sTime_Temp != "")
            {
                if(sTime_Temp.Length != 4)
                {
                    XtraMessageBox.Show("Pickup Time setting error....!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }
            }

            sTime_Temp = "";
            sTime_Temp = txt_Doc_Close_Time.Text.Trim().Replace(":", "").Replace("_", "");
            if (sTime_Temp != "")
            {
                if (sTime_Temp.Length != 4)
                {
                    XtraMessageBox.Show("Doc Close Time setting error....!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }
            }

            sTime_Temp = "";
            sTime_Temp = txt_Cargo_Close_Time.Text.Trim().Replace(":", "").Replace("_", "");
            if (sTime_Temp != "")
            {
                if (sTime_Temp.Length != 4)
                {
                    XtraMessageBox.Show("Cargo Close Time setting error....!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }
            }


            //=================================================================================================================================
            if (txt_B_REF_No.Text.Trim() == "" && (Common.comVarUserID == txt_WriteBy.Text.Trim() || txt_WriteBy.Text.Trim() == ""))
            {
                
                //===== New Save
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                //=====
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

                //===== 새로운 Booking No 채번
                sSet_No = f_co_set_no.getSetNo("BOOKING");
                Application.DoEvents();

                //===== Save MBL No Table
                //for (int i = 0; i < cbo_MBL_No.Properties.Items.Count; i++)
                //{
                //    sResult = f_om_master_detail.save_MBL_No(txt_B_REF_No.Text.Trim(), (i + 1).ToString("00"), cbo_MBL_No.Properties.Items[i].ToString());

                //    if (i == 0)
                //    {
                //        sMBL_No_Text = cbo_MBL_No.Properties.Items[i].ToString();
                //    }
                //    else
                //    {
                //        sMBL_No_Text = sMBL_No_Text + ", " + cbo_MBL_No.Properties.Items[i].ToString();
                //    }
                //}

                //===== Save HBL No Table
                //for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
                //{
                //    sResult = f_om_booking.save_HBL_No(sSet_No, (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                //    if (i == 0)
                //    {
                //        sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                //    }
                //    else
                //    {
                //        sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                //    }
                //}
                //Application.DoEvents();

                //===== Save Booking Main Table
                sResult = f_om_booking.save_Booking_SO(this, sSet_No, sMBL_No_Text, sHBL_No_Text, Common.comVarUserID, "N");
                Application.DoEvents();

                if (sResult == "SAVE")
                {
                    sResult = f_om_booking.save_Booking_Log(sSet_No);
                }

                //===== 업로드할 파일이 하나라도 있다면 업로드 작업 진행 (신규 저장)
                if (txt_SR_F_Name.Text.Trim() != "" || txt_Customs_F_Name.Text.Trim() != "" || txt_Customs2_F_Name.Text.Trim() != ""
                    || txt_CIPLOnly_F_Name.Text.Trim() != "" || txt_MBLD_F_Name.Text.Trim() != "" || txt_MBLF_F_Name.Text.Trim() != "")
                {
                    saveDocument_Image(sSet_No);
                    Application.DoEvents();
                }

                //===== Save Booking 컨테이너 (Grid Table) 
                freight_Save(sSet_No);
                Application.DoEvents();

                //===== Job Process Check Save
                sResult = f_om_job_check.delete_Job_Check(sSet_No, pop_Cust_ID.Text.Trim());
                save_Job_Process_Check(sSet_No, pop_Cust_ID.Text.Trim());

                ////===== 업무팀에 Notics 통보
                //if (pop_FM_OP.Text.Trim() != "")
                //    sResult = f_om_notics.save_Notics("BOOKING", sSet_No, Common.comVarUserID, pop_FM_OP.Text.Trim(), "", "");

                //=====
                txt_B_REF_No.Text = sSet_No;
                cmd_Search_Click(null, null);
                cmd_DB_Sync.Visible = false;
                
                //==== SR Hold 
                if (chk_Back_Office_SR_Hold.Checked == true)                
                    sSR_HOLD = "Y";
                else
                    sSR_HOLD = "";
                bChk_Backup = f_co_backoffice_chklist.check_SEA_OMS_Data(sSet_No);
                if (bChk_Backup == false)
                {
                    sResult = f_co_backoffice_chklist.save_Outbound_Backup_SR_Hold(sSet_No, sSR_HOLD);
                    //===== SR제출 보류 알림톡 발송 (Backup Office 직원에게 알림)        
                }
                else
                {
                    sResult = f_co_backoffice_chklist.update_Outbound_Backup_SR_Hold(sSet_No, sSR_HOLD);
                    //===== SR제출 보류 알림톡 발송 (Backup Office 직원에게 알림)        
                }                                                   
                

                //===== 영업담당자 알림톡 전송
                cmd_Biz_Send_Click(null, null);

                //===== Backup Office 직원에게 비즈톡 전송
                if (chk_Back_Office_Input.Checked == true)
                    cmd_vietnam_Biz_Send_Click(null, null);

                //===== 고객에게 알림톡 전송
                if (chk_Biztalk_Send.Checked == true)
                    cmd_Katalk_Send_Click(null, null);


                //=====
                XtraMessageBox.Show("Save Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txt_B_REF_No.Focus();

            }
            else
            {
                //===== Update 및 resave
                dt_Search = f_om_booking.NEW_get_Booking(txt_B_REF_No.Text.Trim(), "S", "O");

                if (dt_Search.Rows.Count == 0)
                {
                    //===== Booking Data 가 존재하지 않음.  새로 생성
                    XtraMessageBox.Show("Booking Note data not found.  New Data... Would you like to add the information...?   ", "[ New Data ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    //===== Form Clear
                    frmBooking_Clear();

                    txt_B_REF_No.Text = "";
                    pop_Cust_ID.Focus();
                }
                else
                {
                    //=====
                    //if (Common.comVarOMS_Close_ACL != "Y")
                    //{
                    //    if (txt_WriteBy.Text != Common.comVarUserID)
                    //    {
                    //        //=====
                    //        pnl_Reason.Location = new Point(515, 15);
                    //        pnl_Reason.Visible = true;
                    //        mom_Reason.Text = "";
                    //        mom_Reason.Focus();
                    //        SplashScreenManager.CloseForm(false);
                    //        Cursor.Current = Cursors.Default;
                    //        //XtraMessageBox.Show("The entered(Write By) is incorrect.    not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    //        return;
                    //    }
                    //}

                    //===== Delete MBL No Table
                    sResult = f_om_master_detail.delete_MBL_No(txt_B_REF_No.Text.Trim());
                    Application.DoEvents();

                    //===== Save MBL No Table
                    //for (int i = 0; i < cbo_MBL_No.Properties.Items.Count; i++)
                    //{
                    //    sResult = f_om_master_detail.save_MBL_No(txt_B_REF_No.Text.Trim(), (i + 1).ToString("00"), cbo_MBL_No.Properties.Items[i].ToString());

                    //    if (i == 0)
                    //    {
                    //        sMBL_No_Text = cbo_MBL_No.Properties.Items[i].ToString();
                    //    }
                    //    else
                    //    {
                    //        sMBL_No_Text = sMBL_No_Text + ", " + cbo_MBL_No.Properties.Items[i].ToString();
                    //    }
                    //}

                    //===== Delete HBL No Table
                    //sResult = f_om_booking.delete_HBL_No(txt_B_REF_No.Text.Trim());
                    //Application.DoEvents();

                    ////===== Save HBL No Table
                    //for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
                    //{
                    //    sResult = f_om_booking.save_HBL_No(txt_B_REF_No.Text.Trim(), (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                    //    if (i == 0)
                    //    {
                    //        sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                    //    }
                    //    else
                    //    {
                    //        sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                    //    }
                    //}

                    // UPDATE
                    sResult = f_om_booking.update_Booking_SO(this, txt_B_REF_No.Text.Trim(), sMBL_No_Text, sHBL_No_Text, txt_WriteBy.Text.Trim());
                    Application.DoEvents();

                    if (sResult == "UPDATE")
                    {
                        sResult = f_om_booking.save_Booking_Log(txt_B_REF_No.Text.Trim());
                    }

                    //===== 업로드할 파일이 하나라도 있다면 업로드 작업 진행 (업데이트 작업)
                    if (txt_SR_F_Name.Text.Trim() != "" || txt_Customs_F_Name.Text.Trim() != "" || txt_Customs2_F_Name.Text.Trim() != ""
                        || txt_CIPLOnly_F_Name.Text.Trim() != "" || txt_MBLD_F_Name.Text.Trim() != "" || txt_MBLF_F_Name.Text.Trim() != "")
                    {
                        saveDocument_Image(txt_B_REF_No.Text.Trim());
                        Application.DoEvents();
                    }

                    //===== Save Booking Freight (Grid Table) 
                    freight_Save(txt_B_REF_No.Text.Trim());
                    Application.DoEvents();

                    ////===== 업무팀에 Notics 통보
                    //sResult = f_om_notics.get_Notics("BOOKING", txt_B_REF_No.Text.Trim());

                    //if (sResult == "NOT")
                    //{
                    //    if (pop_FM_OP.Text.Trim() != "")
                    //        sResult = f_om_notics.save_Notics("BOOKING", txt_B_REF_No.Text.Trim(), Common.comVarUserID, pop_FM_OP.Text.Trim(), "", "");
                    //}


                    //==== SR Hold 
                    if (chk_Back_Office_SR_Hold.Checked == true)
                        sSR_HOLD = "Y";
                    else
                        sSR_HOLD = "";
                    bChk_Backup = f_co_backoffice_chklist.check_SEA_OMS_Data(txt_B_REF_No.Text.Trim());
                    if (bChk_Backup == false)
                    {
                        sResult = f_co_backoffice_chklist.save_Outbound_Backup_SR_Hold(txt_B_REF_No.Text.Trim(), sSR_HOLD);
                        //===== SR제출 보류 알림톡 발송 (Backup Office 직원에게 알림)        
                    }
                    else
                    {
                        sResult = f_co_backoffice_chklist.update_Outbound_Backup_SR_Hold(txt_B_REF_No.Text.Trim(), sSR_HOLD);
                        //===== SR제출 보류 알림톡 발송 (Backup Office 직원에게 알림)        
                    }                    

                    //===== Backup Office 직원에게 비즈톡 전송
                    if (chk_Back_Office_Input.Checked == true)
                        cmd_vietnam_Biz_Send_Click(null, null);

                    //===== 고객에게 알림톡 전송
                    if (chk_Biztalk_Send.Checked == true)
                        cmd_Katalk_Send_Click(null, null);

                    //=====
                    cmd_Search_Click(null, null);

                    //=====
                    SplashScreenManager.CloseForm(false);
                    Cursor.Current = Cursors.Default; Application.DoEvents();

                    XtraMessageBox.Show("Up-Date Completed...!   ", "[ Up-Date ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    txt_B_REF_No.Focus();

                }
                //=====
                dt_Search.Dispose();
            }

            if (chk_push.Checked) btn_push_Click(null,null);

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default;
        }

        public void Save_Before_TruckOrder()
        {
            //=====
            DataTable dt_Search = new DataTable();
            string sSet_No = "", sResult = "", sHBL_No_Text = "", sMBL_No_Text = "";
            bool bChk_Backup;
            string sSR_HOLD;

            //=====
            if (txt_Cust_Name.Text == "") return;

            if (cbo_CargoType.Text == "") { XtraMessageBox.Show("Please Check CargoType... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }

            //===== 마감 여부 Check
            if (rad_Lock.Checked == true)
            {
                XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ Display Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }
            else
            {
                sResult = f_om_booking.get_Booking_Close(txt_B_REF_No.Text.Trim());
                if (sResult == "Y")
                {
                    XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ DB Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }
            }

            //===== 전년도 입력값 차단 
            if (dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")
            {
                string sSys_Date = null, sPort_ETA = null;
                sSys_Date = Common.comVarUserDate.Substring(0, 4);
                sPort_ETA = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "").Substring(0, 4);
                if ((int.Parse(sPort_ETA) - int.Parse(sSys_Date)) < 0)
                {
                    XtraMessageBox.Show("Year input is problem. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    dtm_Port_1_ETD.Focus();
                    return;
                }
            }

            //=================================================================================================================================
            if (txt_B_REF_No.Text.Trim() == "" && (Common.comVarUserID == txt_WriteBy.Text.Trim() || txt_WriteBy.Text.Trim() == ""))
            {
                //===== New Save
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                //=====
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

                //===== 새로운 Booking No 채번
                sSet_No = f_co_set_no.getSetNo("BOOKING");
                Application.DoEvents();

                //===== Save MBL No Table
                //for (int i = 0; i < cbo_MBL_No.Properties.Items.Count; i++)
                //{
                //    sResult = f_om_master_detail.save_MBL_No(txt_B_REF_No.Text.Trim(), (i + 1).ToString("00"), cbo_MBL_No.Properties.Items[i].ToString());

                //    if (i == 0)
                //    {
                //        sMBL_No_Text = cbo_MBL_No.Properties.Items[i].ToString();
                //    }
                //    else
                //    {
                //        sMBL_No_Text = sMBL_No_Text + ", " + cbo_MBL_No.Properties.Items[i].ToString();
                //    }
                //}

                //===== Save HBL No Table
                //for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
                //{
                //    sResult = f_om_booking.save_HBL_No(sSet_No, (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                //    if (i == 0)
                //    {
                //        sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                //    }
                //    else
                //    {
                //        sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                //    }
                //}
                //Application.DoEvents();

                //===== Save Booking Main Table
                sResult = f_om_booking.save_Booking_SO(this, sSet_No, sMBL_No_Text, sHBL_No_Text, Common.comVarUserID, "N");
                Application.DoEvents();

                //===== 업로드할 파일이 하나라도 있다면 업로드 작업 진행 (트럭 오더 작업 전 신규 저장 작업)
                if (txt_SR_F_Name.Text.Trim() != "" || txt_Customs_F_Name.Text.Trim() != "" || txt_Customs2_F_Name.Text.Trim() != ""
                    || txt_CIPLOnly_F_Name.Text.Trim() != "" || txt_MBLD_F_Name.Text.Trim() != "" || txt_MBLF_F_Name.Text.Trim() != "")
                {
                    saveDocument_Image(sSet_No);
                    Application.DoEvents();
                }

                //===== Save Booking Freight (Grid Table) 
                freight_Save(sSet_No);
                Application.DoEvents();

                //===== Job Process Check Save
                sResult = f_om_job_check.delete_Job_Check(sSet_No, pop_Cust_ID.Text.Trim());
                save_Job_Process_Check(sSet_No, pop_Cust_ID.Text.Trim());

                ////===== 업무팀에 Notics 통보
                //if (pop_FM_OP.Text.Trim() != "")
                //    sResult = f_om_notics.save_Notics("BOOKING", sSet_No, Common.comVarUserID, pop_FM_OP.Text.Trim(), "", "");

                //=====
                txt_B_REF_No.Text = sSet_No;
                cmd_Search_Click(null, null);
                cmd_DB_Sync.Visible = false;

                //==== SR Hold 
                if (chk_Back_Office_SR_Hold.Checked == true)
                    sSR_HOLD = "Y";
                else
                    sSR_HOLD = "";
                bChk_Backup = f_co_backoffice_chklist.check_SEA_OMS_Data(sSet_No);
                if (bChk_Backup == false)
                {
                    sResult = f_co_backoffice_chklist.save_Outbound_Backup_SR_Hold(sSet_No, sSR_HOLD);
                    //===== SR제출 보류 알림톡 발송 (Backup Office 직원에게 알림)        
                }
                else
                {
                    sResult = f_co_backoffice_chklist.update_Outbound_Backup_SR_Hold(sSet_No, sSR_HOLD);
                    //===== SR제출 보류 알림톡 발송 (Backup Office 직원에게 알림)        
                }


                //===== 비즈톡 전송
                cmd_Biz_Send_Click(null, null);

                //===== Backup Office 직원에게 비즈톡 전송
                if (chk_Back_Office_Input.Checked == true)
                    cmd_vietnam_Biz_Send_Click(null, null);

                //===== 고객에게 알림톡 전송
                if (chk_Biztalk_Send.Checked == true)
                    cmd_Katalk_Send_Click(null, null);


                //=====
                XtraMessageBox.Show("Save Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txt_B_REF_No.Focus();

            }
            else
            {
                //===== Update 및 resave
                dt_Search = f_om_booking.NEW_get_Booking(txt_B_REF_No.Text.Trim(), "S", "O");

                if (dt_Search.Rows.Count == 0)
                {
                    //===== Booking Data 가 존재하지 않음.  새로 생성
                    XtraMessageBox.Show("Booking Note data not found.  New Data... Would you like to add the information...?   ", "[ New Data ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    //===== Form Clear
                    frmBooking_Clear();

                    txt_B_REF_No.Text = "";
                    pop_Cust_ID.Focus();
                }
                else
                {
                    //=====
                    //if (Common.comVarOMS_Close_ACL != "Y")
                    //{
                    //    if (txt_WriteBy.Text != Common.comVarUserID)
                    //    {
                    //        //=====
                    //        pnl_Reason.Location = new Point(515, 15);
                    //        pnl_Reason.Visible = true;
                    //        mom_Reason.Text = "";
                    //        mom_Reason.Focus();
                    //        SplashScreenManager.CloseForm(false);
                    //        Cursor.Current = Cursors.Default;
                    //        //XtraMessageBox.Show("The entered(Write By) is incorrect.    not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    //        return;
                    //    }
                    //}

                    //===== Delete MBL No Table
                    sResult = f_om_master_detail.delete_MBL_No(txt_B_REF_No.Text.Trim());
                    Application.DoEvents();

                    //===== Save MBL No Table
                    //for (int i = 0; i < cbo_MBL_No.Properties.Items.Count; i++)
                    //{
                    //    sResult = f_om_master_detail.save_MBL_No(txt_B_REF_No.Text.Trim(), (i + 1).ToString("00"), cbo_MBL_No.Properties.Items[i].ToString());

                    //    if (i == 0)
                    //    {
                    //        sMBL_No_Text = cbo_MBL_No.Properties.Items[i].ToString();
                    //    }
                    //    else
                    //    {
                    //        sMBL_No_Text = sMBL_No_Text + ", " + cbo_MBL_No.Properties.Items[i].ToString();
                    //    }
                    //}

                    //===== Delete HBL No Table
                    //sResult = f_om_booking.delete_HBL_No(txt_B_REF_No.Text.Trim());
                    //Application.DoEvents();

                    ////===== Save HBL No Table
                    //for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
                    //{
                    //    sResult = f_om_booking.save_HBL_No(txt_B_REF_No.Text.Trim(), (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                    //    if (i == 0)
                    //    {
                    //        sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                    //    }
                    //    else
                    //    {
                    //        sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                    //    }
                    //}

                    // UPDATE
                    sResult = f_om_booking.update_Booking_SO(this, txt_B_REF_No.Text.Trim(), sMBL_No_Text, sHBL_No_Text, txt_WriteBy.Text.Trim());
                    Application.DoEvents();

                    //===== 업로드할 파일이 하나라도 있다면 업로드 작업 진행 (트럭 오더 작업 전 업데이트 작업)
                    if (txt_SR_F_Name.Text.Trim() != "" || txt_Customs_F_Name.Text.Trim() != "" || txt_Customs2_F_Name.Text.Trim() != ""
                        || txt_CIPLOnly_F_Name.Text.Trim() != "" || txt_MBLD_F_Name.Text.Trim() != "" || txt_MBLF_F_Name.Text.Trim() != "")
                    {
                        saveDocument_Image(txt_B_REF_No.Text.Trim());
                        Application.DoEvents();
                    }

                    //===== Save Booking Freight (Grid Table) 
                    freight_Save(txt_B_REF_No.Text.Trim());
                    Application.DoEvents();

                  


                    //==== SR Hold 
                    if (chk_Back_Office_SR_Hold.Checked == true)
                        sSR_HOLD = "Y";
                    else
                        sSR_HOLD = "";
                    bChk_Backup = f_co_backoffice_chklist.check_SEA_OMS_Data(txt_B_REF_No.Text.Trim());
                    if (bChk_Backup == false)
                    {
                        sResult = f_co_backoffice_chklist.save_Outbound_Backup_SR_Hold(txt_B_REF_No.Text.Trim(), sSR_HOLD);
                        //===== SR제출 보류 알림톡 발송 (Backup Office 직원에게 알림)        
                    }
                    else
                    {
                        sResult = f_co_backoffice_chklist.update_Outbound_Backup_SR_Hold(txt_B_REF_No.Text.Trim(), sSR_HOLD);
                        //===== SR제출 보류 알림톡 발송 (Backup Office 직원에게 알림)        
                    }


                    //===== Backup Office 직원에게 비즈톡 전송
                    if (chk_Back_Office_Input.Checked == true)
                        cmd_vietnam_Biz_Send_Click(null, null);

                    //===== 고객에게 알림톡 전송
                    if (chk_Biztalk_Send.Checked == true)
                        cmd_Katalk_Send_Click(null, null);

                    //=====
                    cmd_Search_Click(null, null);

                    //=====
                    SplashScreenManager.CloseForm(false);
                    Cursor.Current = Cursors.Default; Application.DoEvents();

                    //XtraMessageBox.Show("Up-Date Completed...!   ", "[ Up-Date ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    //txt_B_REF_No.Focus();

                }
                //=====
                dt_Search.Dispose();
            }

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default;
        }

        private void saveDocument_Image(string sB_REF_No)
        {
            //=====
            string sDocument_Dir, sSourceFile, sDestFile, sResult;
            string sCIPL_DIR = "", sCustoms_DIR = "", sCustoms2_DIR = "", sCIPLOnly_DIR = "", sMBLD_DIR = "", sMBLF_DIR = "";
            string s_New_CIPL_File_Name = "", s_New_Customs_No_File_Name = "", s_New_Customs2_No_File_Name = "", s_New_CIPLOnly_File_Name = "", s_New_MBLD_File_Name = "",s_New_MBLF_File_Name = "";
            string sCIPLPartner_DIR, s_New_CIPLPartner_File_Name;
            int iFile_Number;

            //=====
            sDocument_Dir = sDocument_Path + dtm_Port_1_ETD.Text.Replace("-", "").Replace("_", "");

            if (File.Exists(sDocument_Dir) == false) Directory.CreateDirectory(sDocument_Dir);

            //===== SR Image 저장
            if (txt_SR_F_Name.Text.Trim() != "")
            {
                sCIPL_DIR = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                s_New_CIPL_File_Name = "SR_" + txt_SR_F_Name.Text.Trim();
                sSourceFile = txt_SR_File.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + s_New_CIPL_File_Name;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "SR_" + iFile_Number.ToString() + txt_SR_F_Name.Text.Trim();
                    s_New_CIPL_File_Name = "SR_" + iFile_Number.ToString() + txt_SR_F_Name.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);

                //===== Save Booking CIPL
                sResult = f_om_booking.update_Booking_CIPL(sB_REF_No, sCIPL_DIR, s_New_CIPL_File_Name);           
            }            

            //===== 수입면장 Image 저장
            if (txt_Customs_F_Name.Text.Trim() != "")
            {
                sCustoms_DIR = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                s_New_Customs_No_File_Name = "CU_" + txt_Customs_F_Name.Text.Trim();
                sSourceFile = txt_Customs_File.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + s_New_Customs_No_File_Name;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "CU_" + iFile_Number.ToString() + txt_Customs_F_Name.Text.Trim();
                    s_New_Customs_No_File_Name = "CU_" + iFile_Number.ToString() + txt_Customs_F_Name.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);

                //===== Save Booking Customs
                sResult = f_om_booking.update_Booking_Customs(sB_REF_No, sCustoms_DIR, s_New_Customs_No_File_Name);
            }

            //===== 추가 문서 저장
            if (txt_Customs2_F_Name.Text.Trim() != "")
            {
                sCustoms2_DIR = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                s_New_Customs2_No_File_Name = "CU2_" + txt_Customs2_F_Name.Text.Trim();
                sSourceFile = txt_Customs2_File.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + s_New_Customs2_No_File_Name;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "CU2_" + iFile_Number.ToString() + txt_Customs2_F_Name.Text.Trim();
                    s_New_Customs2_No_File_Name = "CU2_" + iFile_Number.ToString() + txt_Customs2_F_Name.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);

                //===== Save Booking Customs
                sResult = f_om_booking.update_Booking_Customs2(sB_REF_No, sCustoms2_DIR, s_New_Customs2_No_File_Name);
            }

            //===== CI/PL Shipper Image 저장
            if (txt_CIPLOnly_F_Name.Text.Trim() != "")
            {
                sCIPLOnly_DIR = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                s_New_CIPLOnly_File_Name = "CIPL_" + txt_CIPLOnly_F_Name.Text.Trim();
                sSourceFile = txt_CIPLOnly_File.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + s_New_CIPLOnly_File_Name;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "CIPL_" + iFile_Number.ToString() + txt_CIPLOnly_F_Name.Text.Trim();
                    s_New_CIPLOnly_File_Name = "CIPL_" + iFile_Number.ToString() + txt_CIPLOnly_F_Name.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);

                //===== Save Booking CIPL
                sResult = f_om_booking.update_Booking_CIPLOnly(sB_REF_No, sCIPLOnly_DIR, s_New_CIPLOnly_File_Name);
            }
            
            //===== CI/PL Partner Image 저장
            if (txt_CIPLPartner_F_Name.Text.Trim() != "")
            {
                sCIPLPartner_DIR = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                s_New_CIPLPartner_File_Name = "CIPLPT_" + txt_CIPLPartner_F_Name.Text.Trim();
                sSourceFile = txt_CIPLPartner_File.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + s_New_CIPLPartner_File_Name;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "CIPLPT_" + iFile_Number.ToString() + txt_CIPLPartner_F_Name.Text.Trim();
                    s_New_CIPLPartner_File_Name = "CIPLPT_" + iFile_Number.ToString() + txt_CIPLPartner_F_Name.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);

                //===== Save Booking CIPL
                sResult = f_om_booking.update_Booking_CIPLPartner(sB_REF_No, sCIPLPartner_DIR, s_New_CIPLPartner_File_Name);
            }

            //===== MBL Draft Image 저장
            if (txt_MBLD_F_Name.Text.Trim() != "")
            {
                sMBLD_DIR = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                s_New_MBLD_File_Name = "MBLD_" + txt_MBLD_F_Name.Text.Trim();
                sSourceFile = txt_MBLD_File.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + s_New_MBLD_File_Name;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "MBLD_" + iFile_Number.ToString() + txt_MBLD_F_Name.Text.Trim();
                    s_New_MBLD_File_Name = "MBLD_" + iFile_Number.ToString() + txt_MBLD_F_Name.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);

                //===== Save Booking MBLD
                sResult = f_om_booking.update_Booking_MBLD(sB_REF_No, sMBLD_DIR, s_New_MBLD_File_Name);
            }

            //===== MBL Final Image 저장
            if (txt_MBLF_F_Name.Text.Trim() != "")
            {
                sMBLF_DIR = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                s_New_MBLF_File_Name = "MBLF_" + txt_MBLF_F_Name.Text.Trim();
                sSourceFile = txt_MBLF_File.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + s_New_MBLF_File_Name;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "MBLF_" + iFile_Number.ToString() + txt_MBLF_F_Name.Text.Trim();
                    s_New_MBLF_File_Name = "MBLF_" + iFile_Number.ToString() + txt_MBLF_F_Name.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);

                //===== Save Booking MBLD
                sResult = f_om_booking.update_Booking_MBLF(sB_REF_No, sMBLF_DIR, s_New_MBLF_File_Name);
            }

        }

        public void cmd_Copy_Click(object sender, EventArgs e)
        {
            //=====
            string sCheck_Copy = "";
            CheckEdit[] Array_Check_Edit = { chk_COPY_MBL_HBL,       chk_COPY_Customer,            chk_COPY_Consignee,
                                             chk_COPY_POD_Agent,     chk_COPY_Up_Place,            chk_COPY_Trucker,
                                             chk_COPY_Clearance,     chk_COPY_Insurance,           chk_COPY_Liner,
                                             chk_COPY_Co_Load,       chk_COPY_Booking_No,          chk_COPY_POL_POD,
                                             chk_COPY_Vessel_Voyage, chk_COPY_Down_Place,          chk_COPY_PKG_QTY,
                                             chk_COPY_Dimension,     chk_COPY_Gross_WT,            chk_COPY_Container_QTY,
                                             chk_COPY_Item,          chk_COPY_PO_Number,           chk_COPY_Invoice_Number,
                                             chk_COPY_FM,            chk_COPY_FRT_Charge,
                                               
                                             chk_COPY_JOB_Customs, 
                                             chk_COPY_JOB_Truck,     chk_COPY_JOB_Insurance,       chk_COPY_JOB_Document,  
                                             chk_COPY_JOB_Packing,   chk_COPY_JOB_CFS,             chk_COPY_JOB_Mail_0, 
                                             chk_COPY_JOB_Mail_1,    chk_COPY_JOB_Mail_4};

            //===== Customer ID가 KEY값이기 때문에 없으면 리턴
            if (pop_Cust_ID.Text == "")
                return;

            //=====
            txt_B_REF_No.Text = "";

            /*---------------------------------------------------------------------------------
              1. MBL / HBL No           2. Customer PIC             3. Consignee
              4. POD Agent              5. Up Place                 6. Trucker
              7. Clearance              8. Insurance                9. Liner
             10. Co-Load               11. Booking No              12. POL / POD
             13. Vessel / Voyage       14. Down Place              15. PKG Q'TY
             16. Dimension             17. Gross W/T               18. Container Q'TY
             19. Item                  20. P/O Number              21. Invoice Number
             22. FORMAN PIC            23. Freight Charge          24. Customs
             25. Truck                 26. Insurance               27. Document
             28. Packing               29. CFS                     30. Booking Mail
             31. Pre-Alert Mail        
             32. SSR Mail 
           -----------------------------------------------------------------------------------*/

            dr_1 = f_om_booking_copy_check.NEW_get_Booking_Copy_Check(pop_Cust_ID.Text.Trim(), "SO");

            if (dr_1.HasRows)
            {
                dr_1.Read();
                sCheck_Copy = dr_1["check_copy"].ToString().Trim();
            }

            dr_1.Close();

            for (int i = 0; i < sCheck_Copy.Length; i++)
            {
                if (sCheck_Copy.Substring(i, 1) == "Y") Array_Check_Edit[i].Checked = true;
            }

            pnl_Copy.Location = new Point(1267 / 2 - pnl_Copy.Size.Width / 2,
                                         757 / 2 - pnl_Copy.Size.Height / 2);
            pnl_Copy.Anchor = AnchorStyles.None;
            pnl_Copy.Visible = true;
        }

        private void cmd_Print_Click(object sender, EventArgs e)
        {
            popupMenu1.ShowPopup(Control.MousePosition);
        }

        private void cmd_Make_Excel_Click(object sender, EventArgs e)
        {
            //=====
            if (txt_B_REF_No.Text == "" || txt_Cust_Name.Text == "") return;

            make_Print_PDF("EXCEL");
        }

        private void cmd_Make_PDF_Click(object sender, EventArgs e)
        {
            //=====
            if (txt_B_REF_No.Text == "" || txt_Cust_Name.Text == "") return;

            make_Print_PDF("PDF");
        }

        private void make_Print_PDF(string sFlag)
        {
            //=====
            DataTable dt = new DataTable();
            bool bCheck = false;

            //=====
            BookingNote_SEA_OUTBOUND rp = new BookingNote_SEA_OUTBOUND();
            ReportPrintTool rt = new ReportPrintTool(rp);
            rp.PaperKind = System.Drawing.Printing.PaperKind.A4;

            //=====
            rp.xr_Ref_No.Text = txt_B_REF_No.Text.Trim();

            rp.xr_CUST_Name.Text = "";
            if (txt_Cust_Name.Text.Trim() != "") rp.xr_CUST_Name.Text = pop_Cust_ID.Text + "/ " + txt_Cust_Name.Text.Trim();

            rp.xr_Ship_Method.Text = "OCEAN";
            rp.xr_CUST_PIC_ID.Text = txt_PIC_Name.Text.Trim();
            rp.xr_Ship_Type.Text = "OUTBOUND";
            rp.xr_CUST_Tel.Text = txt_Cust_TEL.Text.Trim();
            rp.xr_fm_sales_name.Text = txt_FM_Sales_Name.Text.Trim();
            rp.xr_fm_cs_name.Text = txt_FM_CS_Name.Text.Trim();
            //rp.xr_fm_op_name.Text = txt_FM_OP_Name.Text.Trim();

            rp.xr_pol_name.Text = "";
            rp.xr_pol_etd_name.Text = "";
            if (txt_POL_Name.Text.Trim() != "")
            {
                rp.xr_pol_name.Text = txt_POL_Name.Text.Trim();
                rp.xr_pol_etd_name.Text = txt_POL_Name.Text.Trim();
            }

            rp.xr_pod_eta_name.Text = "";
            if (txt_POD_Name.Text.Trim() != "")
            {
                rp.xr_pod_eta_name.Text = txt_POD_Name.Text.Trim();
            }

            rp.xr_deli_port_name.Text = "";
            if (txt_Dli_Port_Name.Text.Trim() != "")
            {
                rp.xr_deli_port_name.Text = txt_Dli_Port_Name.Text.Trim();
            }

            //rp.xr_Final_Name.Text = "";

            rp.xr_pkg_qty.Text = "";
            if (txt_PKG_QTY.Text.Trim() != "") rp.xr_pkg_qty.Text = txt_PKG_QTY.Text.Trim() + cbo_UNIT.Text.Trim();

            if (txt_G_WT.Text.Trim() != "")
            {
                if (rp.xr_pkg_qty.Text != "")
                    rp.xr_pkg_qty.Text = rp.xr_pkg_qty.Text + "/ " + txt_G_WT.Text.Trim() + " KGS";
                else
                    rp.xr_pkg_qty.Text = txt_G_WT.Text.Trim() + " KGS";
            }

            if (txt_Dimension.Text.Trim() != "")
            {
                if (rp.xr_pkg_qty.Text != "")
                    rp.xr_pkg_qty.Text = rp.xr_pkg_qty.Text + "/ " + txt_Dimension.Text.Trim() + " CBM";
                else
                    rp.xr_pkg_qty.Text = txt_Dimension.Text.Trim() + " CBM";
            }

            rp.xr_booking_no.Text = txt_Booking_No.Text.Trim();

            if (rad_FCL.Checked == true) rp.xr_carrier_name.Text = pop_Carr.Text.Trim() + "/ " + txt_Carr_Name.Text.Trim();
            if (rad_LCL.Checked == true) rp.xr_carrier_name.Text = pop_CoLoad.Text.Trim() + "/ " + txt_CoLoad_Name.Text.Trim();

            rp.xr_fr_term.Text = cbo_Term.Text.Trim();
            rp.xr_cntr_qty.Text = txt_CNTR_QTY.Text.Trim();

            if (txt_Voyage.Text.Trim() == "")
                rp.xr_Vessel_Voyage.Text = "";
            else
                rp.xr_Vessel_Voyage.Text = txt_Vessel.Text.Trim() + " " + txt_Voyage.Text.Trim();

            if (txt_Agent_POD_Name.Text.Trim() == "")
                rp.xr_pod_agent_name.Text = "";
            else
                rp.xr_pod_agent_name.Text = pop_POD_Agent.Text + "/ " + txt_Agent_POD_Name.Text.Trim();

            if (cbo_MBL_No.Properties.Items.Count > 1)
            {
                rp.xr_mbl_no.Text = cbo_MBL_No.Text.Trim() + " 외 " + (cbo_MBL_No.Properties.Items.Count - 1).ToString() + "건";
            }
            else
            {
                rp.xr_mbl_no.Text = cbo_MBL_No.Text.Trim();
            }

            if (cbo_HBL_No.Properties.Items.Count > 1)
            {
                rp.xr_hbl_no.Text = cbo_HBL_No.Text.Trim() + " 외 " + (cbo_HBL_No.Properties.Items.Count - 1).ToString() + "건";
            }
            else
            {
                rp.xr_hbl_no.Text = cbo_HBL_No.Text.Trim();
            }

            if (dtm_Port_1_ETD.Text.Trim() != "")
            {
                if (dtm_Port_1_ETD.Text.Trim().Substring(0, 1) == "_")
                    rp.xr_port_1_etd.Text = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                else
                    rp.xr_port_1_etd.Text = dtm_Port_1_ETD.Text.Trim();
            }

            if (dtm_Port_1_ETA.Text.Trim() != "")
            {
                if (dtm_Port_1_ETA.Text.Trim().Substring(0, 1) == "_")
                {
                    rp.xr_port_1_eta.Text = dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "");
                }
                else
                {
                    rp.xr_port_1_eta.Text = dtm_Port_1_ETA.Text.Trim();
                }
            }

            if (dtm_Dli_ETA.Text.Trim() != "")
            {
                if (dtm_Dli_ETA.Text.Trim().Substring(0, 1) == "_")
                {
                    rp.xr_Delivery_ETA.Text = dtm_Dli_ETA.Text.Trim().Replace("-", "").Replace("_", "");
                }
                else
                {
                    rp.xr_Delivery_ETA.Text = dtm_Dli_ETA.Text.Trim();
                }
            }

            // Cargo Closing Date/Time
            if (dtm_Cargo_C_TM.Text.Trim().Replace("-", "").Replace("_", "") != "")
            {
                if(txt_Cargo_Close_Time.Text.Trim().Replace(":", "").Replace("_", "") != "")
                    rp.xr_cargo_c_tm.Text = dtm_Cargo_C_TM.Text.Trim() + " " + txt_Cargo_Close_Time.Text.Trim();
                else
                    rp.xr_cargo_c_tm.Text = dtm_Cargo_C_TM.Text.Trim();
            }
            else
            {
                rp.xr_cargo_c_tm.Text = "";
            }
            
            // Document Closing Date/Time
            if (dtm_DOCU_C_TM.Text.Trim().Replace("-", "").Replace("_", "") != "")
            {
                if (txt_Doc_Close_Time.Text.Trim().Replace(":", "").Replace("_", "") != "")
                    rp.xr_docu_c_tm.Text = dtm_DOCU_C_TM.Text.Trim() + " " + txt_Doc_Close_Time.Text.Trim();
                else
                    rp.xr_docu_c_tm.Text = dtm_DOCU_C_TM.Text.Trim();
            }
            else
            {
                rp.xr_docu_c_tm.Text = "";
            }

            // Pickup Date/Time
            if (dtm_Pickup_TM.Text.Trim().Replace("-", "").Replace("_", "") != "")
            {
                if (txt_Pickup_Time.Text.Trim().Replace(":", "").Replace("_", "") != "")
                    rp.xr_pickup_tm.Text = dtm_Pickup_TM.Text.Trim() + " " + txt_Pickup_Time.Text.Trim();
                else
                    rp.xr_pickup_tm.Text = dtm_Pickup_TM.Text.Trim();
            }
            else
            {
                rp.xr_pickup_tm.Text = "";
            }
            
            rp.xr_up_name.Text = txt_Up_Name.Text.Trim();
            rp.xr_pickup_tel.Text = txt_Place_TEL.Text.Trim();
            rp.xr_pickup_pic.Text = txt_Place_PIC.Text.Trim();
            rp.xr_pickup_place.Text = txt_Place_Addr.Text.Trim();

            //===== 2016-08-08 반입지 추가
            rp.xr_down_name.Text = txt_Down_Name.Text.Trim();
            rp.xr_bring_pic.Text = txt_Bring_PIC.Text.Trim();
            rp.xr_bring_tel.Text = txt_Bring_TEL.Text.Trim();
            rp.xr_bring_place.Text = txt_Bring_Addr.Text.Trim();

            rp.xr_Truck_Name.Text = txt_Truck_Name.Text.Trim();
            rp.xr_Clearance.Text = txt_Clearance_Name.Text.Trim();
            rp.xr_Insurance.Text = txt_Insurance_Name.Text.Trim();

            rp.xr_Direct_BL.Text = "";
            if (chk_Direct_BL.Checked == true)
                rp.xr_Direct_BL.Text = "DIRECT B/L";

            // 2016 - 06 - 28 
            rp.xr_DG_Cargo.Text = "";

            rp.xr_FCL_LCL.Text = "";
            if (rad_FCL.Checked == true)
            {
                rp.xr_FCL_LCL.Text = "FCL Cargo";
                // 2016 - 06 - 28
                if (chk_DG_Cargo.Checked == true)
                    rp.xr_DG_Cargo.Text = "Dangerous Goods Cargo";
            }
            if (rad_LCL.Checked == true) rp.xr_FCL_LCL.Text = "LCL Cargo";

            //=====
            rp.xr_Remark_1.Text = mom_Remark.Text.Trim();
            rp.xr_Remark_2.Text = mom_Remark2.Text.Trim();
            //rp.xr_Remark_1.Text = txt_Remark_1.Text.Trim();
            //rp.xr_Remark_2.Text = txt_Remark_2.Text.Trim();
            //rp.xr_Remark_3.Text = txt_Remark_3.Text.Trim();
            //rp.xr_Remark_4.Text = txt_Remark_4.Text.Trim();
            //rp.xr_Remark_5.Text = txt_Remark_5.Text.Trim();

            //=====
            foreach (GridColumn column in grd_CNTR_View.VisibleColumns)
            {
                dt.Columns.Add(column.FieldName, column.ColumnType);
            }
            for (int i = 0; i < grd_CNTR_View.DataRowCount; i++)
            {               
               
                DataRow row = dt.NewRow();                    
                row["cntr_no"] = grd_CNTR_View.GetRowCellValue(i, "cntr_no");
                row["seal_no"] = grd_CNTR_View.GetRowCellValue(i, "seal_no");
                row["t_w"] = grd_CNTR_View.GetRowCellValue(i, "t_w");       
                dt.Rows.Add(row);
               
            }

            grd_CNTR_Print.DataSource = dt;
            grd_CNTR_Print.Refresh();

            if (grd_CNTR_Print_View.DataRowCount > 0)
                rp.xr_cntr_qty2.Text = "Total Qty : " + txt_CNTR_Total_Count.Text;   

            if (grd_CNTR_Print_View.DataRowCount < 6)
            {
                // Container info GRIDVIEW
                rp.printableComponentContainer1.PrintableComponent = grd_CNTR_Print;
                rp.xr_cntr_qty2.Text = "Total Qty : " + txt_CNTR_Total_Count.Text;
                rp.xr_lbl_Attach_Rider.Visible = false;
            }
            else
            {
                Booking_Attached_Rider ar = new Booking_Attached_Rider();
                ar.printableComponentContainer1.PrintableComponent = grd_CNTR_Print;
                ar.xr_cntr_qty2.Text = "Total Qty : " + txt_CNTR_Total_Count.Text;
                ar.xr_Ref_No.Text = txt_B_REF_No.Text.Trim();
                rp.xr_lbl_Attach_Rider.Visible = true;

                rp.CreateDocument();
                ar.CreateDocument();
                rp.Pages.AddRange(ar.Pages);

                rp.PrintingSystem.ContinuousPageNumbering = true;
            }
                       
            //=====
            if (sFlag == "PRINT")
            {
                rp.ShowPreview();
            }

            if (sFlag == "PDF")
            {
                //=====
                SaveFileDialog dlg = new SaveFileDialog();
                dlg.Filter = "*.pdf|";
                //dlg.FileName = "Booking_Note" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
                dlg.FileName = "Booking_Note_" + txt_B_REF_No.Text.Trim();
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    rp.ExportToPdf(dlg.FileName + ".pdf");
                    Application.DoEvents();
                    XtraMessageBox.Show("PDF File has been created.", "[ Create ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }

            if (sFlag == "PDF_Merge")
            {
                //=====
                SaveFileDialog dlg = new SaveFileDialog();
                dlg.Filter = "*.pdf|";
                //dlg.FileName = "Booking_Note" + DateTime.Now.ToString("_yyyymmdd_hhmmss");

                if (Directory.Exists("C:/OMS/TEMP") == false)
                    Directory.CreateDirectory("C:/OMS/TEMP");

                dlg.FileName = "C:/OMS/TEMP/Booking_Temp.pdf";                
                rp.ExportToPdf(dlg.FileName);
                Application.DoEvents();               
            }

            if (sFlag == "EXCEL")
            {
                //=====
                SaveFileDialog dlg = new SaveFileDialog();
                dlg.Filter = "*.xlsx|";
                //dlg.FileName = "Booking_Note" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
                dlg.FileName = "Booking_Note_" + txt_B_REF_No.Text.Trim();
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    rp.ExportToXlsx(dlg.FileName + ".xlsx");
                    Application.DoEvents();
                    XtraMessageBox.Show("Excel File has been created.", "[ Create ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = null;
            DataTable dt_1 = new DataTable();

            //=====
            if (txt_B_REF_No.Text == "" || txt_Cust_Name.Text == "") return;

            //=====
            //if (txt_WriteBy.Text != Common.comVarUserID)
            //{
            //    XtraMessageBox.Show("The entered(Write By) is incorrect.    not Delete...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //    return;
            //}

            ////=====
            //if (rad_Lock.Checked == true)
            //{
            //    XtraMessageBox.Show("Booking Data Closed.    not Delete...!   ", "[ Display Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //    return;
            //}
            //else
            //{
            //    sResult = f_om_booking.get_Booking_Close(txt_B_REF_No.Text.Trim());
            //    if (sResult == "Y")
            //    {
            //        XtraMessageBox.Show("Booking Data Closed.    not Delete...!   ", "[ DB Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //        return;
            //    }
            //}

            //===== ABC Truck Data가 없거나 오더취소완료일 경우에만 삭제 가능
            dr_1 = f_om_truck_edi.check_Truck_EDI(txt_B_REF_No.Text.Trim());
            if (dr_1.HasRows)
            {
                //=====
                dr_2 = f_om_truck_edi.check_Truck_EDI_Order_Cancle(txt_B_REF_No.Text.Trim());

                if (dr_2.HasRows)
                {
                    //XtraMessageBox.Show("EDI Truck Data Status is Not Completed Cancle...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    //return;
                }
                else
                {
                    XtraMessageBox.Show("EDI Truck Data Found... not Delete...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

            }

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                //=====
                dt_1 = f_om_booking.get_Booking(txt_B_REF_No.Text.Trim());

                if (dt_1.Rows.Count > 0)
                {
                    //=====
                    DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete it...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                    {
                        SplashScreenManager.CloseForm(false);
                        Cursor.Current = Cursors.Default; Application.DoEvents();
                        return;
                    }

                    //===== Delete
                    cmd_Img_All_DEL_Click(null, null); //===== 파일 삭제
                    sResult = f_om_booking.delete_Booking(txt_B_REF_No.Text.Trim());
                    sResult = f_om_booking_frt.delete_Booking_frt(txt_B_REF_No.Text.Trim());
                    sResult = f_om_booking_modi_reason.delete_Booking_Modi_Reason(txt_B_REF_No.Text.Trim());
                    sResult = f_om_job_check.delete_Job_Check(txt_B_REF_No.Text.Trim(), pop_Cust_ID.Text.Trim());
                    sResult = f_om_notics.delete_Notics("BOOKING", txt_B_REF_No.Text.Trim());
                    sResult = f_om_notics.delete_Notics("BOOKING_REPLY", txt_B_REF_No.Text.Trim());

                    //===== Biz Talk 
                    sResult = f_web_biz_send.delete_Web_Biz_Send(txt_B_REF_No.Text.Trim());

                    //===== Vietnam Biz Talk 
                    sResult = f_web_biz_send_vietnam.delete_Web_Biz_Send(txt_B_REF_No.Text.Trim());

                    //=====
                    frmBooking_Clear();
                    clear_Job_Process_Check();

                    txt_B_REF_No.Text = "";
                    txt_B_REF_No.Focus();
                }
                else
                {
                    //=====
                    XtraMessageBox.Show("Booking Data not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_B_REF_No.Focus();
                }

                dt_1.Dispose();

            }
            else
            {
                //=====
                XtraMessageBox.Show("Booking Referance No not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_B_REF_No.Focus();
            }

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        public void frmBooking_Clear()
        {
            //=====
            cmd_Caution.Visible = false;

            //=====
            pop_Cust_ID.Text = "";
            txt_Cust_Name.Text = "";
            txt_MBL_No.Text = "";
            cbo_MBL_No.Text = "";
            cbo_MBL_No.Properties.Items.Clear();
            cbo_HBL_No.Text = "";
            cbo_HBL_No.Properties.Items.Clear();
            pop_PIC_ID.Text = "";
            txt_PIC_Name.Text = "";
            txt_Cust_TEL.Text = "";
            txt_Cust_FAX.Text = "";
            txt_Cust_EMail.Text = "";
            txt_PO_No.Text = "";
            pop_POL.Text = "";
            txt_POL_Name.Text = "";
            txt_Vessel.Text = "";
            txt_Voyage.Text = "";
            
            pop_POD.Text = "";
            txt_POD_Name.Text = "";

            pop_Dli_Port_Code.Text = "";
            txt_Dli_Port_Name.Text = "";

            pop_Carr.Text = "";
            txt_Carr_Name.Text = "";
            pop_CoLoad.Text = "";
            txt_CoLoad_Name.Text = "";
            pop_POD_Agent.Text = "";
            txt_Agent_POD_Name.Text = "";

            cbo_Term.Text = "CFR / PREPAID";

            pop_Item.Text = "";
            txt_Item_Name.Text = "";
            txt_Booking_No.Text = "";
            cbo_M_Term.Text = "PREPAID";
            cbo_Term.Text = "";
            txt_PKG_QTY.Text = "";
            txt_G_WT.Text = "";
            txt_Dimension.Text = "";
            txt_CNTR_QTY.Text = "";

            rad_FCL.Checked = true;
            rad_LCL.Checked = false;
            cbo_CargoType.Text = "CY/CY";

            dtm_Cargo_C_TM.Text = "";
            txt_Cargo_Close_Time.Text = "";
            dtm_DOCU_C_TM.Text = "";
            txt_Doc_Close_Time.Text = "";
            dtm_Pickup_TM.Text = "";
            txt_Pickup_Time.Text = "";

            pop_UP.Text = "";
            txt_Up_Name.Text = "";
            pop_Down.Text = "";
            txt_Down_Name.Text = "";
            txt_Place_Seq.Text = "";
            txt_Place_TEL.Text = "";
            txt_Place_PIC.Text = "";
            txt_Place_Addr.Text = "";

            //===== 2016-08-05 반입지 추가
            txt_Bring_Seq.Text = "";
            txt_Bring_TEL.Text = "";
            txt_Bring_PIC.Text = "";
            txt_Bring_Addr.Text = "";

            pop_Truck.Text = "";
            txt_Truck_Name.Text = "";
            pop_Truck_PIC_ID.Text = "";
            txt_Truck_PIC_Name.Text = "";
            txt_Truck_PIC_Email.Text = "";
            txt_Truck_Order_Send_Date.Text = "";

            pop_Clearance.Text = "";
            txt_Clearance_Name.Text = "";
            pop_Insurance.Text = "";
            txt_Insurance_Name.Text = "";

            dtm_Port_1_ETD.Text = "";
            dtm_Port_1_ETA.Text = "";
            dtm_Dli_ETA.Text = "";

            cbo_CNTR.Text = ""; cbo_CNT.Text = "";

            pop_FM_Sales.Text = "";
            txt_FM_Sales_Name.Text = "";
            pop_FM_CS.Text = "";
            txt_FM_CS_Name.Text = "";
            pop_FM_OP.Text = "";
            txt_FM_OP_Name.Text = "";

            rad_Unlock.Checked = true;
            rad_Lock.Checked = false;

            mom_Remark.Text = "";
            //txt_Remark_1.Text = "";
            //txt_Remark_2.Text = "";
            //txt_Remark_3.Text = "";
            //txt_Remark_4.Text = "";
            //txt_Remark_5.Text = "";
                      
            txt_WriteBy.Text = "";
            txt_Profit.Text = "";

            // 2016 - 06 - 23 Sales Number Clear
            txt_Sales_No.Text = "";

            cmd_CIPL_Del.Visible = false;
            cmd_REASON_Exist.Visible = false;

            //=====
            GridClear();

            //=====
            txt_J_B_REF_No.Text = "";
            txt_J_CUST_ID.Text = "";
            txt_J_CUST_Name.Text = "";

            // 2016-06-08 김도연 
            pop_Cnee.Text = ""; txt_Cnee_Name.Text = ""; txt_Inv_Number.Text = "";
            pop_Customs_Office.Text = ""; txt_Customs_Office.Text = "";

            txt_Work_List.Text = "";

            chk_Direct_BL.Checked = false;
            chk_DG_Cargo.Checked = false;
            chk_Back_Office_Input.Checked = false;
            chk_Back_Office_SR_Hold.Checked = false;

            //====== 이미지 업로드 후 초기화
            panel_File_List.Enabled = false;

            txt_SR_File.Text = "";            
            txt_SR_F_Name.Text = "";
            txt_Customs_File.Text = "";            
            txt_Customs_F_Name.Text = "";
            txt_Customs2_File.Text = "";           
            txt_Customs2_F_Name.Text = "";
            txt_CIPLOnly_File.Text = "";
            txt_CIPLOnly_F_Name.Text = "";
            txt_CIPLPartner_File.Text = "";
            txt_CIPLPartner_F_Name.Text = "";
            txt_MBLD_File.Text = "";
            txt_MBLD_F_Name.Text = "";
            txt_MBLF_File.Text = "";
            txt_MBLF_F_Name.Text = "";            

            if (Server_listView_SR.Items.Count > 0)
                Server_listView_SR.Items.RemoveAt(0);
            if (Server_listView_Customs.Items.Count > 0)
                Server_listView_Customs.Items.RemoveAt(0);
            if (Server_listView_Customs2.Items.Count > 0)
                Server_listView_Customs2.Items.RemoveAt(0);
            if (Server_listView_CIPLOnly.Items.Count > 0)
                Server_listView_CIPLOnly.Items.RemoveAt(0);
            if (Server_listView_CIPLPartner.Items.Count > 0)
                Server_listView_CIPLPartner.Items.RemoveAt(0);           
            if (Server_listView_MBLD.Items.Count > 0)
                Server_listView_MBLD.Items.RemoveAt(0);
            if (Server_listView_MBLF.Items.Count > 0)
                Server_listView_MBLF.Items.RemoveAt(0);          

            //=====
            txt_Booking_DT.Text = "";
            txt_Target_Copy_Bl_No.Text = "";

            //===== S/R Creation 데이터 초기화
            chk_Booking.Enabled = false;
            chk_CIPL.Enabled = false;
            chk_MBLD.Enabled = false;
            chk_MBLF.Enabled = false;
            chk_Add1.Enabled = false;
            chk_Add2.Enabled = false;
            chk_CIPLOnly_Img.Enabled = false;
            chk_MBLD_Img.Enabled = false;
            chk_MBLF_Img.Enabled = false;
            chk_Customs_Img.Enabled = false;
            chk_Customs2_Img.Enabled = false;
            chk_Booking_Img.Enabled = false;

            chk_Booking.Checked = false;
            chk_CIPL.Checked = false;
            chk_MBLD.Checked = false;
            chk_MBLF.Checked = false;
            chk_Add1.Checked = false;
            chk_Add2.Checked = false;
            chk_CIPLOnly_Img.Checked = false;
            chk_MBLD_Img.Checked = false;
            chk_MBLF_Img.Checked = false;
            chk_Customs_Img.Checked = false;
            chk_Customs2_Img.Checked = false;
            chk_Booking_Img.Checked = false;

            cmd_SR_Creation.Enabled = false;
            cmd_SR_Creation_Img.Enabled = false;

            //===== 파일 이미지 초기화
            cmd_CIPLOnly_Img.Enabled = false;
            cmd_CIPLPartner_Img.Enabled = false;
            cmd_MBLD_Img.Enabled = false;
            cmd_MBLF_Img.Enabled = false;
            cmd_SR_Img.Enabled = false;
            cmd_Customs_Img.Enabled = false;
            cmd_Customs2_Img.Enabled = false;

            //===== 웹 트럭 운송정보에서 컨테이너 정보 가져오기 버튼
            cmd_Truck_Data.Enabled = false;

            //=====
            Application.DoEvents();
        }

        public void GridClear()
        {
            //=====
            _tbl.Clear();
            grd_CNTR.DataSource = null;
            grd_CNTR.DataSource = _tbl;
        }

        private void save_Job_Process_Check(string sArg_B_REF_No, string sArg_CUST_ID)
        {
            //=====
            string sResult = null;
            string sCustoms_Check, sCustoms_COMP, sCustoms_ACT;
            string sTruck_Arrangement_Check, sTruck_Arrangement_COMP, sTruck_Arrangement_ACT;
            string sInsu_Check, sInsu_COMP, sInsu_ACT;
            string sDoc_Check, sDoc_ACT;
            string sPacking_Check, sPacking_COMP, sPacking_ACT;
            string sCFS_Check, sCFS_COMP, sCFS_ACT;

            string sMail_0_check, sMail_0_Send_DT, sMail_0_ACT;
            string sMail_1_Check, sMail_1_Send_DT, sMail_1_ACT;
            string sMail_4_Check, sMail_4_Send_DT, sMail_4_ACT;

            //=====
            if (chk_Customs.Checked == true)
            {
                sCustoms_Check = "Y"; sCustoms_COMP = txt_Customs.Text.Trim();
                if (cmd_Customs.Text == "Action")
                    sCustoms_ACT = "";
                else
                    sCustoms_ACT = "Y";
            }
            else
            {
                sCustoms_Check = ""; sCustoms_COMP = txt_Customs.Text.Trim(); sCustoms_ACT = "";
            }

            //=====
            if (chk_Truck_Arrangement.Checked == true)
            {
                sTruck_Arrangement_Check = "Y"; sTruck_Arrangement_COMP = txt_Truck_Arrangement.Text.Trim();
                if (cmd_Truck_Arrangement.Text == "Action")
                    sTruck_Arrangement_ACT = "";
                else
                    sTruck_Arrangement_ACT = "Y";
            }
            else
            {
                sTruck_Arrangement_Check = ""; sTruck_Arrangement_COMP = txt_Truck_Arrangement.Text.Trim(); sTruck_Arrangement_ACT = "";
            }

            //=====
            if (chk_Insu.Checked == true)
            {
                sInsu_Check = "Y"; sInsu_COMP = txt_Insu.Text.Trim();
                if (cmd_Insu.Text == "Action")
                    sInsu_ACT = "";
                else
                    sInsu_ACT = "Y";
            }
            else
            {
                sInsu_Check = ""; sInsu_COMP = txt_Insu.Text.Trim(); sInsu_ACT = "";
            }

            //=====
            if (chk_Doc.Checked == true)
            {
                sDoc_Check = "Y";
                if (cmd_Doc.Text == "Action")
                    sDoc_ACT = "";
                else
                    sDoc_ACT = "Y";
            }
            else
            {
                sDoc_Check = ""; sDoc_ACT = "";
            }

            //=====
            if (chk_Packing.Checked == true)
            {
                sPacking_Check = "Y"; sPacking_COMP = txt_Packing.Text.Trim();
                if (cmd_Packing.Text == "Action")
                    sPacking_ACT = "";
                else
                    sPacking_ACT = "Y";
            }
            else
            {
                sPacking_Check = ""; sPacking_COMP = txt_Packing.Text.Trim(); sPacking_ACT = "";
            }

            //=====
            if (chk_CFS.Checked == true)
            {
                sCFS_Check = "Y"; sCFS_COMP = txt_CFS.Text.Trim();
                if (cmd_CFS.Text == "Action")
                    sCFS_ACT = "";
                else
                    sCFS_ACT = "Y";
            }
            else
            {
                sCFS_Check = ""; sCFS_COMP = txt_CFS.Text.Trim(); sCFS_ACT = "";
            }

            //=====
            if (chk_Mail_0.Checked == true)
            {
                sMail_0_check = "Y"; sMail_0_Send_DT = txt_Mail_0.Text.Trim();
                if (cmd_Mail_0.Text == "Action")
                    sMail_0_ACT = "";
                else
                    sMail_0_ACT = "Y";
            }
            else
            {
                sMail_0_check = ""; sMail_0_Send_DT = ""; sMail_0_ACT = "";
            }

            //=====
            if (chk_Mail_1.Checked == true)
            {
                sMail_1_Check = "Y"; sMail_1_Send_DT = txt_Mail_1.Text.Trim();
                if (cmd_Mail_1.Text == "Action")
                    sMail_1_ACT = "";
                else
                    sMail_1_ACT = "Y";
            }
            else
            {
                sMail_1_Check = ""; sMail_1_Send_DT = ""; sMail_1_ACT = "";
            }

            //=====
            if (chk_Mail_4.Checked == true)
            {
                sMail_4_Check = "Y"; sMail_4_Send_DT = txt_Mail_4.Text.Trim();
                if (cmd_Mail_4.Text == "Action")
                    sMail_4_ACT = "";
                else
                    sMail_4_ACT = "Y";
            }
            else
            {
                sMail_4_Check = ""; sMail_4_Send_DT = ""; sMail_4_ACT = "";
            }

            //=====
            dr_1 = f_om_job_check.get_Job_Check(sArg_B_REF_No, sArg_CUST_ID);
            if (dr_1.HasRows)
            {
                //===== Update
                sResult = f_om_job_check.update_Job_Check(sArg_B_REF_No, sArg_CUST_ID,
                                                          sCustoms_Check, sCustoms_COMP, sCustoms_ACT,
                                                          sTruck_Arrangement_Check, sTruck_Arrangement_COMP, sTruck_Arrangement_ACT,
                                                          sInsu_Check, sInsu_COMP, sInsu_ACT,
                                                          sDoc_Check, sDoc_ACT,
                                                          sPacking_Check, sPacking_COMP, sPacking_ACT,
                                                          sCFS_Check, sCFS_COMP, sCFS_ACT,
                                                          sMail_0_check, sMail_0_Send_DT, sMail_0_ACT,
                                                          sMail_1_Check, sMail_1_Send_DT, sMail_1_ACT,
                                                          "",            "",              "",
                                                          "",            "",              "",
                                                          sMail_4_Check, sMail_4_Send_DT, sMail_4_ACT
                                                          );
            }
            else
            {
                //===== Insert
                sResult = f_om_job_check.insert_Job_Check(sArg_B_REF_No, sArg_CUST_ID,
                                                          sCustoms_Check, sCustoms_COMP, sCustoms_ACT,
                                                          sTruck_Arrangement_Check, sTruck_Arrangement_COMP, sTruck_Arrangement_ACT,
                                                          sInsu_Check, sInsu_COMP, sInsu_ACT,
                                                          sDoc_Check, sDoc_ACT,
                                                          sPacking_Check, sPacking_COMP, sPacking_ACT,
                                                          sCFS_Check, sCFS_COMP, sCFS_ACT,
                                                          sMail_0_check, "", "",
                                                          sMail_1_Check, "", "",
                                                          "", "", "",
                                                          "", "", "",
                                                          sMail_4_Check, "", ""
                                                          );
            }
            dr_1.Close();

        }

        private void freight_Save(string sArg_sSet_No)
        {
            //=====
            string sResult, sCNTR_No, sSeal_No, sT_W;

            //=====
            sResult = f_om_booking_cntr.delete_Booking_cntr(sArg_sSet_No);     //===== 일단은 같은 Booking No 지우고

            for (int i = 0; i <= grd_CNTR_View.DataRowCount - 1; i++)
            {
                sCNTR_No = grd_CNTR_View.GetRowCellValue(i, grd_CNTR_View.Columns["cntr_no"]).ToString().Trim();
                sSeal_No = grd_CNTR_View.GetRowCellValue(i, grd_CNTR_View.Columns["seal_no"]).ToString().Trim();
                sT_W = grd_CNTR_View.GetRowCellValue(i, grd_CNTR_View.Columns["t_w"]).ToString().Trim();

                if (sCNTR_No != "" )
                {
                    sResult = f_om_booking_cntr.save_Booking_cntr(sArg_sSet_No, sCNTR_No, sSeal_No, sT_W);
                }
            }
        }

        private void cmd_M_Item_Click(object sender, EventArgs e)
        {
            if (txt_Item_Name.Text.Contains("MULTI-ITEM")) return;

            //=====
            if (txt_Item_Name.Text != "")
            {

                txt_Item_Name.Text = txt_Item_Name.Text.Trim() + ", Multi-Item";
            }
        }

        private void cmd_Get_SOP_Data_Click(object sender, EventArgs e)
        {
            //=====
            SqlDataReader dr;
            SqlDataReader dr_2;
            DataTable dt_SOP_GET = new DataTable();
            string sSales_No = "";
            string sBuying, sSelling;
            int iRowHandle;

            sSales_No = txt_Sales_No.Text.Trim();

            if (sSales_No == "") return;

            dr = f_om_sales_sop.NEW_get_Sales_SOP(sSales_No, "OE");

            if (dr.HasRows)
            {
                dr.Read();

                pop_Cust_ID.Text = dr["k_company_code"].ToString().Trim();
                txt_Cust_Name.Text = dr["k_company_name"].ToString().Trim();

                pop_PIC_ID.Text = dr["k_company_pic_code"].ToString().Trim();
                txt_PIC_Name.Text = dr["k_company_pic_name"].ToString().Trim();

                //=====
                if (pop_Cust_ID.Text == "TEMPSHIP")
                {
                    txt_Cust_Name.Properties.ReadOnly = false;
                    txt_Cust_Name.Focus();

                    txt_PIC_Name.Properties.ReadOnly = false;
                }
                else
                {
                    txt_Cust_Name.Properties.ReadOnly = true;

                    txt_PIC_Name.Properties.ReadOnly = false;
                }

                switch(dr["mode"].ToString().Trim())
                {
                    case "FCL": rad_FCL.Checked = true; rad_LCL.Checked = false; break;
                    case "LCL": rad_LCL.Checked = false; rad_LCL.Checked = true; break;
                }

                pop_Carr.Text = dr["liner_carr_coload_code"].ToString().Trim();
                txt_Carr_Name.Text = dr["liner_carr_coload_name"].ToString().Trim();

                pop_POL.Text = dr["pol_code"].ToString().Trim();
                txt_POL_Name.Text = dr["pol_name"].ToString().Trim();

                pop_POD.Text = dr["pod_code"].ToString().Trim();
                txt_POD_Name.Text = dr["pod_name"].ToString().Trim();

                pop_POD_Agent.Text = dr["cust_id"].ToString().Trim();
                txt_Agent_POD_Name.Text = dr["cust_name"].ToString().Trim();

                txt_CNTR_QTY.Text = dr["wt"].ToString().Trim();

                mom_Remark.Text = dr["req1"].ToString().Trim() + "r\n" + dr["req2"].ToString().Trim();

                //txt_Remark_1.Text = dr["req1"].ToString().Trim();
                //txt_Remark_2.Text = dr["req2"].ToString().Trim();

                


                //=====================================================================================================
                txt_Vessel.Enabled = true; txt_Vessel.BackColor = Color.White;
                txt_Voyage.Enabled = true; txt_Voyage.BackColor = Color.White;
                rad_FCL.Enabled = true; rad_FCL.Checked = true;
                rad_LCL.Enabled = true; rad_LCL.Checked = false;
                cbo_CargoType.Enabled = true; cbo_CargoType.Text = "CY/CY"; cbo_CargoType.BackColor = Color.White;
                txt_CNTR_QTY.Enabled = true; txt_CNTR_QTY.BackColor = Color.White;
                txt_Booking_No.Enabled = true; txt_Booking_No.BackColor = Color.White;

                cbo_CNTR.Enabled = true; cbo_CNTR.Text = ""; cbo_CNTR.BackColor = Color.White;
                cbo_CNT.Enabled = true; cbo_CNT.Text = ""; cbo_CNT.BackColor = Color.White;
                                
                Application.DoEvents();

            }
            else
            {
                //=====
                XtraMessageBox.Show("Sales Number Not Found ... Please Check Ship Type ...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            dr.Close();


        }

        private void txt_Sales_No_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                if (txt_Sales_No.Text != "")
                {
                    dr_1 = f_om_sales_sop.get_Sales_SOP(txt_Sales_No.Text.Trim());

                    if (dr_1.HasRows)
                    {
                        cmd_Get_SOP_Data.Enabled = true;
                        cmd_SOP.Enabled = true;
                        lab_Caution.Visible = false;
                    }
                    else
                    {
                        cmd_Get_SOP_Data.Enabled = false;
                        cmd_SOP.Enabled = false;
                        lab_Caution.Visible = true;
                    }

                    dr_1.Close();
                }
                else
                {
                    cmd_Get_SOP_Data.Enabled = false;
                    cmd_SOP.Enabled = false;
                    lab_Caution.Visible = false;
                }
            }
        }

        private void txt_Sales_No_Leave(object sender, EventArgs e)
        {
            if (txt_Sales_No.Text != "")
            {
                dr_1 = f_om_sales_sop.get_Sales_SOP(txt_Sales_No.Text.Trim());

                if (dr_1.HasRows)
                {
                    cmd_Get_SOP_Data.Enabled = true;
                    cmd_SOP.Enabled = true;
                    lab_Caution.Visible = false;
                }
                else
                {
                    cmd_Get_SOP_Data.Enabled = false;
                    cmd_SOP.Enabled = false;
                    lab_Caution.Visible = true;
                }

                dr_1.Close();
            }
            else
            {
                cmd_Get_SOP_Data.Enabled = false;
                cmd_SOP.Enabled = false;
                lab_Caution.Visible = false;
            }
        }

        private void cmd_SOP_Click(object sender, EventArgs e)
        {
            //=====
            SqlDataReader dr_1;

            if (txt_Sales_No.Text != "")
            {
                dr_1 = f_om_sales_sop.get_Sales_SOP(txt_Sales_No.Text.Trim());

                if (dr_1.HasRows)
                {
                    dr_1.Read();
                    //=====
                    frmSales_Input_SOP _frm = new frmSales_Input_SOP();
                    _frm.txt_Sales_No.Text = txt_Sales_No.Text.Trim();
                    _frm.search_Sales_SOP(txt_Sales_No.Text.Trim());
                    _frm.cmd_Save.Enabled = false;
                    _frm.cmd_Delete.Enabled = false;
                    _frm.StartPosition = FormStartPosition.CenterScreen;
                    _frm.Show();
                }
                dr_1.Close();
            }
        }

        private void cbo_CargoType_TextChanged(object sender, EventArgs e)
        {
            if (cbo_CargoType.Text.Trim().StartsWith("CY") == true || cbo_CargoType.Text.Trim().EndsWith("CY") == true)
                rad_FCL.Checked = true;
            else
                rad_LCL.Checked = true;
        }

        private void cmd_Print_Sheet_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (txt_B_REF_No.Text == "" || txt_Cust_Name.Text == "") return;

            make_Print_PDF("PRINT");
        }

        private void cmd_Print_Schedule_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (txt_B_REF_No.Text == "" || txt_Cust_Name.Text == "") return;

            make_Schedule_PDF("PRINT");
        }

        private void make_Schedule_PDF(string sFlag)
        {
            //=====
            DataTable dt_1 = new DataTable();
            BookingSchedule_SEA rp = new BookingSchedule_SEA();
            Booking_CNTR_SEAL_NO cn = new Booking_CNTR_SEAL_NO();
            ReportPrintTool rt = new ReportPrintTool(rp);
            rp.PaperKind = System.Drawing.Printing.PaperKind.A4;

            string sPickup_Date = "", sPickup_Time = "", sPickup_Place = "", sBring_Place = "" ;

            ////===== 디와이엠 솔루션 제외
            //if ( pop_Cust_ID.Text.Trim() == "DAE140")
            //{
            //    rp.xr_CUST_Name.Text = "";
            //    if (txt_Cust_Name.Text.Trim() != "") rp.xr_CUST_Name.Text = "";

            //    rp.xr_receive_bar.Text = "";
            //    rp.xr_CUST_PIC_ID.Text = "";
            //    rp.xr_fm_cs_name.Text = txt_FM_CS_Name.Text.Trim();
            //    rp.xr_pol_name.Text = txt_POL_Name.Text.Trim().Substring(0, 5);
            //    rp.xr_pod_name.Text = txt_POD_Name.Text.Trim();
            //}
            //else
            //{
            rp.xr_CUST_Name.Text = "";
            if (txt_Cust_Name.Text.Trim() != "") rp.xr_CUST_Name.Text = txt_Cust_Name.Text.Trim();

            rp.xr_CUST_PIC_ID.Text = txt_PIC_Name.Text.Trim();
            
            //=====
            if (pop_FM_CS.Text != "")
            {
                dt_1 = f_co_user.Get_USER(pop_FM_CS.Text);
                if (dt_1.Rows.Count > 0)
                    rp.xr_fm_cs_name.Text = txt_FM_CS_Name.Text.Trim() + " (Direct : " + dt_1.Rows[0]["TEL"].ToString().Trim() + ")";

                dt_1.Dispose();
            }
            else
            {
                rp.xr_fm_cs_name.Text = txt_FM_CS_Name.Text.Trim();
            }
                        
            rp.xr_pol_name.Text = txt_POL_Name.Text.Trim();
            rp.xr_pod_name.Text = txt_POD_Name.Text.Trim();            
            //}            

            rp.xr_booking_no.Text = txt_Booking_No.Text.Trim();

            if (rad_FCL.Checked == true)
            {
                rp.xrLabel3.Text = "제 목 : FCL Shipping Schedule";
                rp.xr_carrier_name.Text = txt_Carr_Name.Text.Trim();

                // 2016-06-08 김도연 Down Place
                if (txt_Down_Name.Text.Trim() != "")
                {
                    int iIndex = txt_Down_Name.Text.Trim().IndexOf("/");
                    string sCode = txt_Down_Name.Text.Trim().Substring(0, iIndex);
                    string sName = txt_Down_Name.Text.Trim().Substring(iIndex).Replace("/", "");

                    rp.xr_down_place.Text = "";
                    if (txt_Down_Name.Text.Trim() != "") rp.xr_down_place.Text = pop_Down.Text.Trim() + "   " + sName + "   장치장코드 : " + sCode;
                }
                else
                    rp.xr_down_place.Text = "";
            }

            if (rad_LCL.Checked == true)
            {
                rp.xrLabel3.Text = "제 목 : LCL Shipping Schedule";
                //rp.xr_carrier_name.Text = txt_CoLoad_Name.Text.Trim();
                rp.xr_carrier_name.Text = "";

                // 2016-06-08 김도연 Down Place
                if (txt_Down_Name.Text.Trim() != "")
                {
                    int iIndex = txt_Down_Name.Text.Trim().IndexOf("/");
                    string sCode = txt_Down_Name.Text.Trim().Substring(0, iIndex);
                    string sName = txt_Down_Name.Text.Trim().Substring(iIndex).Replace("/", "");

                    rp.xr_down_place.Text = "";
                    if (txt_Down_Name.Text.Trim() != "") rp.xr_down_place.Text = pop_Down.Text.Trim() + "   " + sName + "   장치장코드 : " + sCode;

                    if (txt_Bring_Addr.Text.Trim() != "") sBring_Place = txt_Bring_Addr.Text.Trim();
                    if (txt_Bring_TEL.Text.Trim() != "")
                    {
                        if (sBring_Place != "") sBring_Place = sBring_Place + " / " + txt_Bring_TEL.Text.Trim();
                        if (sBring_Place == "") sBring_Place = txt_Bring_TEL.Text.Trim();
                    }
                    if (txt_Bring_PIC.Text.Trim() != "")
                    {
                        if (sBring_Place != "") sBring_Place = sBring_Place + " / " + txt_Bring_PIC.Text.Trim();
                        if (sBring_Place == "") sBring_Place = txt_Bring_PIC.Text.Trim();
                    }

                    if (sBring_Place != "") rp.xr_down_place.Text = rp.xr_down_place.Text + "\n" + sBring_Place;
                }
                else
                    rp.xr_down_place.Text = "";
            }


            rp.xr_cntr_qty.Text = txt_CNTR_QTY.Text.Trim();

            if (txt_Voyage.Text.Trim() == "")
                rp.xr_Vessel_Voyage.Text = "";
            else
                rp.xr_Vessel_Voyage.Text = txt_Vessel.Text.Trim() + " " + txt_Voyage.Text.Trim();

            if (dtm_Port_1_ETD.Text.Trim() != "")
            {
                if (dtm_Port_1_ETD.Text.Trim().Substring(0, 1) == "_")
                    rp.xr_port_1_etd.Text = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                else
                    rp.xr_port_1_etd.Text = dtm_Port_1_ETD.Text.Trim().Substring(5, 5);
            }

            if (dtm_Port_1_ETA.Text.Trim() != "")
            {
                if (dtm_Port_1_ETA.Text.Trim().Substring(0, 1) == "_")
                    rp.xr_port_1_eta.Text = dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "");
                else
                    rp.xr_port_1_eta.Text = dtm_Port_1_ETA.Text.Trim().Substring(5, 5);
            }

            rp.xr_cargo_c_tm.Text = dtm_Cargo_C_TM.Text.Trim().Substring(5, 5) + " " + txt_Cargo_Close_Time.Text.Trim();
            rp.xr_docu_c_tm.Text = dtm_DOCU_C_TM.Text.Trim().Substring(5, 5) + " " + txt_Doc_Close_Time.Text.Trim();

            // 2016-06-08 김도연 Up Place
            if (txt_Up_Name.Text.Trim() != "")
            {
                int iIndex = txt_Up_Name.Text.Trim().IndexOf("/");
                if (txt_Up_Name.Text.Trim().IndexOf("/") != -1)
                {
                    string sCode = txt_Up_Name.Text.Trim().Substring(0, iIndex);
                    string sName = txt_Up_Name.Text.Trim().Substring(iIndex).Replace("/", "");

                    rp.xr_up_place.Text = pop_UP.Text.Trim() + "   " + sName + "   장치장코드 : " + sCode;
                }
                else
                {
                    rp.xr_up_place.Text = txt_Up_Name.Text.Trim();
                }

                if (txt_Place_Addr.Text.Trim() != "") sPickup_Place = txt_Place_Addr.Text.Trim();
                if (txt_Place_TEL.Text.Trim() != "")
                {
                    if(sPickup_Place != "") sPickup_Place = sPickup_Place + " / " + txt_Place_TEL.Text.Trim();
                    if(sPickup_Place == "") sPickup_Place = txt_Place_TEL.Text.Trim();
                }
                if (txt_Place_PIC.Text.Trim() != "") 
                {
                    if (sPickup_Place != "") sPickup_Place = sPickup_Place + " / " + txt_Place_PIC.Text.Trim();
                    if (sPickup_Place == "") sPickup_Place = txt_Place_PIC.Text.Trim();
                }

                if (sPickup_Place != "") rp.xr_up_place.Text = rp.xr_up_place.Text + "\n" + sPickup_Place;
            }
            else
                rp.xr_up_place.Text = "";

            // 2016-06-08 김도연 CNEE 
            //if (txt_Cnee_Name.Text.Trim() != "")
            //{
            //    rp.xr_cnee_code.Text = txt_Cnee_Name.Text.Trim();
            //}
            //else
            //{
            //    rp.xr_CNEE_Title.Text = "";
            //    rp.xr_cnee_code.Text = "";
            //}
            // 2016-06-08 김도연 P/O Number
            //if (txt_PO_No.Text.Trim() != "")
            //{
            //    rp.xr_po_number.Text = txt_PO_No.Text.Trim();
            //}
            //else
            //{
            //    rp.xr_PO_Title.Text = "";
            //    rp.xr_po_number.Text = "";
            //}

            // 2016-06-08 김도연 Invoice Number
            //if (txt_Inv_Number.Text.Trim() != "")
            //{
            //    rp.xr_invoice_number.Text = txt_Inv_Number.Text.Trim();
            //}
            //else
            //{
            //    rp.xr_Invoice_Title.Text = "";
            //    rp.xr_invoice_number.Text = "";
            //}

            //===== Work List
            sPickup_Date = dtm_Pickup_TM.Text;
            sPickup_Time = txt_Pickup_Time.Text;

            if (sPickup_Date.Trim().Replace("_", "").Replace("-", "") != "" &&
                sPickup_Time.Trim().Replace(":", "").Replace("_", "") == "") 
            {
                rp.xr_work_1.Text = sPickup_Date + "\r\n" + txt_Work_List.Text;
            }
            else if (sPickup_Date.Trim().Replace("_", "").Replace("-", "") != "" &&
                     sPickup_Time.Trim().Replace("_", "").Replace(":", "") != "")
            {
                rp.xr_work_1.Text = sPickup_Date + " " + sPickup_Time + "\r\n" + txt_Work_List.Text;
            }
            else
            {
                rp.xr_work_1.Text = txt_Work_List.Text;
            }

            //===== REMARK
            rp.xr_remark.Text = "";
            if (mom_Remark.Text != "")
                rp.xr_remark.Text = mom_Remark.Text;

            //if (txt_Remark_1.Text != "")            
            //    rp.xr_remark.Text = txt_Remark_1.Text;
            //if (txt_Remark_2.Text != "")
            //    rp.xr_remark.Text = rp.xr_remark.Text + "\r\n" + txt_Remark_2.Text;
            //if (txt_Remark_3.Text != "")
            //    rp.xr_remark.Text = rp.xr_remark.Text + "\r\n" + txt_Remark_3.Text;
            //if (txt_Remark_4.Text != "")
            //    rp.xr_remark.Text = rp.xr_remark.Text + "\r\n" + txt_Remark_4.Text;
            //if (txt_Remark_5.Text != "")
            //    rp.xr_remark.Text = rp.xr_remark.Text + "\r\n" + txt_Remark_5.Text;

            //===== 운송사
            if (txt_Truck_Name.Text != "")
                rp.xr_trucker_name.Text = txt_Truck_Name.Text;
            else
                rp.xr_trucker_name.Text = "";

            // 2016-06-08 김도연 Booking Ref No
            if (txt_B_REF_No.Text.Trim() != "") rp.xr_ref_no.Text = txt_B_REF_No.Text.Trim();
            else rp.xr_ref_no.Text = "";

            //=====
            if (sFlag == "PRINT")
            {
                rp.ShowPreview();
            }

            if (sFlag == "PDF")
            {
                //=====
                SaveFileDialog dlg = new SaveFileDialog();
                dlg.Filter = "*.pdf|";
                //dlg.FileName = "Booking_Note" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
                dlg.FileName = "Booking_Note_" + txt_B_REF_No.Text.Trim();
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    rp.ExportToPdf(dlg.FileName + ".pdf");
                    Application.DoEvents();
                    XtraMessageBox.Show("PDF File has been created.", "[ Create ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }

            if (sFlag == "EXCEL")
            {
                //=====
                SaveFileDialog dlg = new SaveFileDialog();
                dlg.Filter = "*.xlsx|";
                //dlg.FileName = "Booking_Note" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
                dlg.FileName = "Booking_Note_" + txt_B_REF_No.Text.Trim();
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    rp.ExportToXlsx(dlg.FileName + ".xlsx");
                    Application.DoEvents();
                    XtraMessageBox.Show("Excel File has been created.", "[ Create ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }

        private void cmd_Print_FCL_Door_Order_Sheet_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            make_Print_PCL_BN_DOS();
        }

        private void make_Print_PCL_BN_DOS()
        {

            DataTable dt_user = new DataTable();

            //=====
            string sPickupTemp = null;
            string sUser_Tel = null, sUser_Fax = null, sWork_List_1 = "";
            string[] sWork_List = null;

            //=====
            FCL_BookingNote_DOS rp = new FCL_BookingNote_DOS();
            //Booking_CNTR_SEAL_NO cn = new Booking_CNTR_SEAL_NO();
            ReportPrintTool rt = new ReportPrintTool(rp);
            rp.PaperKind = System.Drawing.Printing.PaperKind.A4;

            dt_user = f_co_user.get_USER(pop_FM_CS.Text, null, null, "USER_ID");

            if (rad_FCL.Checked == true)
            {
                if (txt_Work_List.Text.Trim() != "")
                {
                    sWork_List = txt_Work_List.Text.Split(new char[] { '\n' });
                    for (int i = 0; i < sWork_List.Length; i++)
                    {
                        if (i == 0)
                        {
                            sWork_List_1 = sWork_List[i].ToString();
                        }
                        else
                        {
                            sWork_List_1 = sWork_List_1 + "\n" + sWork_List[i].ToString();
                        }

                        /*if (i % 2 == 0)
                        {
                            if (i == 0)
                            {
                                sWork_List_1 = sWork_List[i].ToString();
                            }
                            else
                            {
                                sWork_List_1 = sWork_List_1 + "\n" + sWork_List[i].ToString();
                            }
                        }
                        else
                        {
                            if (i == 1)
                            {
                                sWork_List_2 = sWork_List[i].ToString();
                            }
                            else
                            {
                                sWork_List_2 = sWork_List_2 + "\n" + sWork_List[i].ToString();
                            }
                        }*/
                    }

                    rp.xr_Worklist_1.Text = sWork_List_1;
                    rp.xr_VOL.Text = txt_CNTR_QTY.Text.Trim();
                    //rp.xr_Worklist_2.Text = sWork_List_2;
                }
                else
                {
                    rp.xr_Worklist_1.Text = dtm_Pickup_TM.Text.Trim() + " " + txt_Pickup_Time.Text.Trim();
                    rp.xr_VOL.Text = txt_CNTR_QTY.Text.Trim();
                    //rp.xr_Worklist_2.Text = txt_CNTR_QTY.Text.Trim();
                }

                // Up Place 체크( [2016.06.07 박정호]
                if (pop_UP.Text.Trim() == "")
                {
                    rp.xr_Up_Name.Text = "";
                }
                else
                {
                    rp.xr_Up_Name.Text = pop_UP.Text.Trim() + " / " + txt_Up_Name.Text.Trim();
                }

                rp.xr_G_WT.Text = txt_G_WT.Text.Trim();

                rp.xr_Carr_Name.Text = "";
                if (pop_Carr.Text.Trim() != "") rp.xr_Carr_Name.Text = pop_Carr.Text.Trim() + " / " + txt_Carr_Name.Text.Trim();

                rp.xr_POL_POD.Text = txt_POL_Name.Text.Trim() + " / " + txt_POD_Name.Text.Trim();
                rp.xr_ETD_ETA.Text = dtm_Port_1_ETD.Text.Trim() + " / " + dtm_Port_1_ETA.Text.Trim();

                // Down Place 체크 [2016.06.07 박정호]
                rp.xr_Down_Name.Text = "";
                if (pop_Down.Text.Trim() != "") rp.xr_Down_Name.Text = pop_Down.Text.Trim() + " / " + txt_Down_Name.Text.Trim();
            }

            if (rad_LCL.Checked == true)
            {
                rp.xrLabel1.Text = "LCL BOOKING NOTE (OCEAN OUTBOUND)";
                rp.xrLabel45.Text = "LCL 운송요청서";
                rp.xrLabel4.Text = "CO-LOADER";
                rp.xrLabel10.Text = "PICK-UP PLACE";
                rp.xrLabel12.Text = "반입 CFS";

                rp.xr_VOL.Text = "";
                if (txt_PKG_QTY.Text.Trim() != "") rp.xr_VOL.Text = txt_PKG_QTY.Text.Trim() + cbo_UNIT.Text.Trim();
                if (txt_G_WT.Text.Trim() != "") rp.xr_VOL.Text = rp.xr_VOL.Text + " / " + txt_G_WT.Text.Trim() + "KGS";
                if (txt_Dimension.Text.Trim() != "") rp.xr_VOL.Text = rp.xr_VOL.Text + " / " + txt_Dimension.Text.Trim() + "CBM";

                // Up Place 체크( [2016.06.07 박정호]
                rp.xr_Worklist_1.Text = dtm_Pickup_TM.Text.Trim() + " " + txt_Pickup_Time.Text.Trim();
                //if (dtm_Pickup_TM.Text.Trim() != "") rp.xr_Up_Name.Text = dtm_Pickup_TM.Text.Trim() + " " + txt_Pickup_Time.Text.Trim();
                if (txt_Up_Name.Text.Trim() != "") rp.xr_Up_Name.Text = txt_Up_Name.Text.Trim();
                if (txt_Place_Addr.Text.Trim() != "") rp.xr_Up_Name.Text = rp.xr_Up_Name.Text + "\n" + txt_Place_Addr.Text.Trim();
                if (txt_Place_PIC.Text.Trim() != "") rp.xr_Up_Name.Text = rp.xr_Up_Name.Text + "\n" + txt_Place_PIC.Text.Trim() + " / ";
                if (txt_Place_TEL.Text.Trim() != "") rp.xr_Up_Name.Text = rp.xr_Up_Name.Text + txt_Place_TEL.Text.Trim();
                rp.xr_G_WT.Text = "";

                rp.xr_Carr_Name.Text = "";
                if (pop_CoLoad.Text.Trim() != "") rp.xr_Carr_Name.Text = pop_CoLoad.Text.Trim() + " / " + txt_CoLoad_Name.Text.Trim();

                rp.xr_POL_POD.Text = txt_POL_Name.Text.Trim() + " / " + txt_Dli_Port_Name.Text.Trim();
                rp.xr_ETD_ETA.Text = dtm_Port_1_ETD.Text.Trim() + " / " + dtm_Dli_ETA.Text.Trim();

                // Down Place 체크 [2016.06.07 박정호]
                rp.xr_Down_Name.Text = "";
                if (pop_Down.Text.Trim() != "") rp.xr_Down_Name.Text = txt_Down_Name.Text.Trim();
                if (txt_Bring_Addr.Text.Trim() != "") rp.xr_Down_Name.Text = rp.xr_Down_Name.Text + "\n" + txt_Bring_Addr.Text.Trim();
                if (txt_Bring_PIC.Text.Trim() != "") rp.xr_Down_Name.Text = rp.xr_Down_Name.Text + "\n" + txt_Bring_PIC.Text.Trim() + " / ";
                if (txt_Bring_TEL.Text.Trim() != "") rp.xr_Down_Name.Text = rp.xr_Down_Name.Text + txt_Bring_TEL.Text.Trim();
            }
                        
            rp.xr_Ref_No.Text = txt_B_REF_No.Text.Trim();
            rp.xr_Print_Date.Text = Common.GetSystemDate().Substring(0, 4) + "-" + Common.GetSystemDate().Substring(4, 2) + "-" + Common.GetSystemDate().Substring(6, 2);

            // Trucker 체크 [2016.06.07 박정호]
            if (txt_Truck_PIC_Name.Text.Trim() == "" && txt_Truck_Name.Text.Trim() == "")
            {
                rp.xr_Trucker.Text = "";
            }
            else if (txt_Truck_Name.Text.Trim() == "")
            {
                rp.xr_Trucker.Text = txt_Truck_PIC_Name.Text.Trim();

            }
            else if (txt_Truck_PIC_Name.Text.Trim() == "")
            {
                rp.xr_Trucker.Text = txt_Truck_Name.Text.Trim();
            }
            else
            {
                rp.xr_Trucker.Text = txt_Truck_PIC_Name.Text.Trim() + " / " + txt_Truck_Name.Text.Trim();
            }

            sUser_Tel = Common.comVarUser_TEL;
            sUser_Fax = Common.comVarUser_Fax;

            if (sUser_Tel.Trim() == "" && sUser_Fax.Trim() == "")
                rp.xr_FM_CS_Name.Text = Common.comVarUser_K_Name;
            else if (sUser_Fax.Trim() == "")
                rp.xr_FM_CS_Name.Text = Common.comVarUser_K_Name + "    T." + Common.comVarUser_TEL;
            else if (sUser_Tel.Trim() == "")
                rp.xr_FM_CS_Name.Text = Common.comVarUser_K_Name + "    F." + Common.comVarUser_Fax;
            else
                rp.xr_FM_CS_Name.Text = Common.comVarUser_K_Name + "    T." + Common.comVarUser_TEL + "    F." + Common.comVarUser_Fax;

            //rp.xr_Pickup.Text = dtm_Pickup_TM.Text.Trim() + " " + txt_Pickup_Time.Text.Trim();

            // TEL, PIC 체크(담당자,연락처) [2016.06.07 박정호]
            if (txt_Place_PIC.Text.Trim() == "" && txt_Place_TEL.Text.Trim() == "")
            {
                sPickupTemp = "";
            }
            else if (txt_Place_TEL.Text.Trim() == "")
            {
                sPickupTemp = txt_Place_PIC.Text.Trim();
            }
            else if (txt_Place_PIC.Text.Trim() == "")
            {
                sPickupTemp = txt_Place_TEL.Text.Trim();
            }
            else
            {
                sPickupTemp = " \n" + txt_Place_PIC.Text.Trim() + " / " + txt_Place_TEL.Text.Trim();
            }

            rp.xr_Place.Text = txt_Place_Addr.Text.Trim() + sPickupTemp;

            rp.xr_Booking_No.Text = txt_Booking_No.Text.Trim();

            // Vsl & Voy 체크 [2016.06.07 박정호]
            if (txt_Vessel.Text.Trim() == "" && txt_Voyage.Text.Trim() == "")
            {
                rp.xr_Vsl_Voy.Text = "";
            }
            else if (txt_Voyage.Text.Trim() == "")
            {
                rp.xr_Vsl_Voy.Text = txt_Vessel.Text.Trim();
            }
            else if (txt_Vessel.Text.Trim() == "")
            {
                rp.xr_Vsl_Voy.Text = txt_Voyage.Text.Trim();
            }
            else
            {
                rp.xr_Vsl_Voy.Text = txt_Vessel.Text.Trim() + " / " + txt_Voyage.Text.Trim();
            }

            rp.xr_dtm_Cargo_C_TM.Text = dtm_Cargo_C_TM.Text.Trim() + " " + txt_Cargo_Close_Time.Text.Trim();
            rp.xr_Cust_Name.Text = txt_Cust_Name.Text.Trim();

            rp.xr_Remarks.Text = mom_Remark.Text.Trim();

            //rp.xr_Remarks.Text = txt_Remark_1.Text.Trim();
            //if (txt_Remark_2.Text.Trim() != "") rp.xr_Remarks.Text = rp.xr_Remarks.Text + "\n" + txt_Remark_2.Text.Trim();
            //if (txt_Remark_3.Text.Trim() != "") rp.xr_Remarks.Text = rp.xr_Remarks.Text + "\n" + txt_Remark_3.Text.Trim();
            //if (txt_Remark_4.Text.Trim() != "") rp.xr_Remarks.Text = rp.xr_Remarks.Text + "\n" + txt_Remark_4.Text.Trim();
            //if (txt_Remark_5.Text.Trim() != "") rp.xr_Remarks.Text = rp.xr_Remarks.Text + "\n" + txt_Remark_5.Text.Trim();
            
            
            //rp.xr_VIN.Text = "";
            //rp.xr_REMARKS.Text = txt_CNTR_QTY.Text;
            //XtraMessageBox.Show(txt_Work_List.Text+"Booking Referance-No exist...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            
            

            rp.ShowPreview();
        }

        private void cmd_CBM_Click(object sender, EventArgs e)
        {
            //=====
            frmBooking_DIM_SO _frm = new frmBooking_DIM_SO(this);
            _frm.txt_B_REF_No.Text = txt_B_REF_No.Text;
            _frm.lbl_ShipType.Text = "OUTBOUND";

            if (rad_Lock.Checked == true)
                _frm.lbl_Close.Text = "Close";
            else
                _frm.lbl_Close.Text = "";

            _frm.lbl_OP.Text = pop_FM_OP.Text;
            _frm.lbl_WriteBy.Text = txt_WriteBy.Text;
            _frm.ShowDialog();
        }

        private void cmd_Reason_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "";
            string sMBL_No_Text = "";
            string sHBL_No_Text = "";           
            string s_New_CIPL_File_Name = "", s_New_Customs_No_File_Name = "", s_New_Customs2_No_File_Name = "";
            string s_New_CIPLOnly_No_File_Name = "", s_New_MBLD_No_File_Name = "", s_New_MBLF_No_File_Name = "";
            string s_New_CIPLPartner_No_File_Name = "";

            //=====
            if (txt_B_REF_No.Text == "")
            {
                XtraMessageBox.Show("Booking Referance-No exist...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (mom_Reason.Text.Trim() == "")
            {
                XtraMessageBox.Show("Please enter Edit Reason...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();            

            if (txt_SR_File.Text.Trim() != "")
            {
                s_New_CIPL_File_Name = "CP_" + txt_SR_File.Text.Trim();
            }

            if (txt_Customs_File.Text.Trim() != "")
            {
                s_New_Customs_No_File_Name = "CU_" + txt_Customs_File.Text.Trim();
            }

            if (txt_Customs2_File.Text.Trim() != "")
            {
                s_New_Customs2_No_File_Name = "CU2_" + txt_Customs2_File.Text.Trim();
            }

            if (txt_CIPLOnly_File.Text.Trim() != "")
            {
                s_New_CIPLOnly_No_File_Name = "CIPL_" + txt_CIPLOnly_File.Text.Trim();
            }

            if (txt_CIPLPartner_File.Text.Trim() != "")
            {
                s_New_CIPLPartner_No_File_Name = "CIPLPT_" + txt_CIPLPartner_File.Text.Trim();
            }

            if (txt_MBLD_File.Text.Trim() != "")
            {
                s_New_MBLD_No_File_Name = "MBLD_" + txt_MBLD_File.Text.Trim();
            }

            if (txt_MBLF_File.Text.Trim() != "")
            {
                s_New_MBLF_No_File_Name = "MBLF_" + txt_MBLF_File.Text.Trim();
            }

            //===== Delete MBL No Table
            sResult = f_om_master_detail.delete_MBL_No(txt_B_REF_No.Text.Trim());
            Application.DoEvents();

            //===== Save MBL No Table
            for (int i = 0; i < cbo_MBL_No.Properties.Items.Count; i++)
            {
                sResult = f_om_master_detail.save_MBL_No(txt_B_REF_No.Text.Trim(), (i + 1).ToString("00"), cbo_MBL_No.Properties.Items[i].ToString());

                if (i == 0)
                {
                    sMBL_No_Text = cbo_MBL_No.Properties.Items[i].ToString();
                }
                else
                {
                    sMBL_No_Text = sMBL_No_Text + ", " + cbo_MBL_No.Properties.Items[i].ToString();
                }
            }

            //===== Delete HBL No Table
            sResult = f_om_booking.delete_HBL_No(txt_B_REF_No.Text.Trim());
            Application.DoEvents();

            //===== Save HBL No Table
            for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
            {
                sResult = f_om_booking.save_HBL_No(txt_B_REF_No.Text.Trim(), (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                if (i == 0)
                {
                    sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                }
                else
                {
                    sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                }
            }

            //===== 다시 저장 Save (Update)
            sResult = f_om_booking.update_Booking_SO(this, txt_B_REF_No.Text.Trim(), sMBL_No_Text, sHBL_No_Text, txt_WriteBy.Text.Trim());
            Application.DoEvents();

            //===== 업로드할 파일이 있는지 체크
            if (s_New_CIPL_File_Name != "" || s_New_Customs_No_File_Name != "" || s_New_Customs2_No_File_Name != "" ||
                s_New_CIPLOnly_No_File_Name != "" || s_New_CIPLPartner_No_File_Name != "" || s_New_MBLD_No_File_Name != "" || s_New_MBLF_No_File_Name != "")                                
            {
                saveDocument_Image(txt_B_REF_No.Text.Trim());
                Application.DoEvents();
            }

            //===== Save Booking Freight (Grid Table) 
            freight_Save(txt_B_REF_No.Text.Trim());
            Application.DoEvents();

            //===== 업무팀에 Notics 통보
            sResult = f_om_notics.get_Notics("BOOKING", txt_B_REF_No.Text.Trim());

            if (sResult == "NOT")
            {
                if (pop_FM_OP.Text.Trim() != "")
                    sResult = f_om_notics.save_Notics("BOOKING", txt_B_REF_No.Text.Trim(), Common.comVarUserID, pop_FM_OP.Text.Trim(), "", "");
            }

            //===== 재 Save 즉 Data 변경 사유 저장
            if (mom_Reason.Text != "")
            {
                f_om_booking_modi_reason.save_Booking_Modi_Reason(txt_B_REF_No.Text.Trim(), mom_Reason.Text.Trim());
            }

            //=====
            cmd_Search_Click(null, null);

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();

            XtraMessageBox.Show("Up-Date Completed...!   ", "[ Up-Date ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            txt_B_REF_No.Focus();
        }

        private void cmd_Copy_Check_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            if (txt_B_REF_No.Text.Trim() == "")
            {
                //=====
                string sSet_No = "";
                string sResult = "";
                string sMBL_No_Text = "";
                string sHBL_No_Text = "";
                string sCheck_Copy = "";

                //===== New Save
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to copy-save it...?   ", "[ Copy ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                /*---------------------------------------------------------------------------------
                1. MBL / HBL No           2. Customer PIC             3. Consignee
                4. POD Agent              5. Up Place                 6. Trucker
                7. Clearance              8. Insurance                9. Liner
               10. Co-Load               11. Booking No              12. POL / POD
               13. Vessel / Voyage       14. Down Place              15. PKG Q'TY
               16. Dimension             17. Gross W/T               18. Container Q'TY
               19. Item                  20. P/O Number              21. Invoice Number
               22. FORMAN PIC            23. Freight Charge          24. Customs
               25. Truck                 26. Insurance               27. Document
               28. Packing               29. CFS                     30. Booking Mail
               31. Pre-Alert Mail        32. SSR Mail
               -----------------------------------------------------------------------------------*/

                // 1. MBL / HBL No
                if (chk_COPY_MBL_HBL.Checked == true)
                {
                    sCheck_Copy += "Y";

                    lst_MBL_No.Items.Clear();
                    lst_MBL_No.Text = "";
                    cbo_MBL_No.Properties.Items.Clear();
                    cbo_MBL_No.Text = "";

                    lst_HBL_No.Items.Clear();
                    lst_HBL_No.Text = "";
                    cbo_HBL_No.Properties.Items.Clear();
                    cbo_HBL_No.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 2. Customser PIC
                if (chk_COPY_Customer.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_PIC_ID.Text = "";
                    txt_PIC_Name.Text = "";
                    txt_Cust_TEL.Text = "";
                    txt_Cust_FAX.Text = "";
                    txt_Cust_EMail.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 3. Consignee
                if (chk_COPY_Consignee.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_Cnee.Text = "";
                    txt_Cnee_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 4. POD Agent
                if (chk_COPY_POD_Agent.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_POD_Agent.Text = "";
                    txt_Agent_POD_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 5. UP Place
                if (chk_COPY_Up_Place.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_UP.Text = "";
                    txt_Up_Name.Text = "";
                    txt_Place_PIC.Text = "";
                    txt_Place_Seq.Text = "";
                    txt_Place_TEL.Text = "";
                    txt_Place_Addr.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 6. Trucker
                if (chk_COPY_Trucker.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_Truck.Text = "";
                    txt_Truck_Name.Text = "";
                    pop_Truck_PIC_ID.Text = "";
                    txt_Truck_PIC_Name.Text = "";
                    txt_Truck_PIC_Email.Text = "";

                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 7. Clearance
                if (chk_COPY_Clearance.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_Clearance.Text = "";
                    txt_Clearance_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 8. Insurance
                if (chk_COPY_Insurance.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_Insurance.Text = "";
                    txt_Insurance_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 9. Liner
                if (chk_COPY_Liner.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_Carr.Text = "";
                    txt_Carr_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 10. CO-Load
                if (chk_COPY_Co_Load.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_CoLoad.Text = "";
                    txt_CoLoad_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 11. Booking No
                if (chk_COPY_Booking_No.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_Booking_No.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 12. POL / POD
                if (chk_COPY_POL_POD.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_POL.Text = "";
                    txt_POL_Name.Text = "";

                    pop_POD.Text = "";
                    txt_POD_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 13. Vessel / Voyage 
                //     Document Closing Time
                //     Cargo Closing Time
                //     ETD
                //     ETA
                if (chk_COPY_Vessel_Voyage.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_Vessel.Text = "";
                    txt_Voyage.Text = "";
                    
                    dtm_DOCU_C_TM.Text = "";
                    dtm_DOCU_C_TM.EditValue = null;

                    dtm_Cargo_C_TM.Text = "";
                    dtm_Cargo_C_TM.EditValue = null;

                    dtm_Port_1_ETD.Text = "";
                    dtm_Port_1_ETD.EditValue = null;

                    dtm_Port_1_ETA.Text = "";
                    dtm_Port_1_ETA.EditValue = null;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 14. Down Place
                if (chk_COPY_Down_Place.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_Down.Text = "";
                    txt_Down_Name.Text = "";
                    txt_Bring_Seq.Text = "";
                    txt_Bring_PIC.Text = "";
                    txt_Bring_TEL.Text = "";
                    txt_Bring_Addr.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 15. PKG Q'TY
                if (chk_COPY_PKG_QTY.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_PKG_QTY.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 16. Dimension
                if (chk_COPY_Dimension.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_Dimension.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 17. Gross W/T
                if (chk_COPY_Gross_WT.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_G_WT.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 18. Container Q'TY
                if (chk_COPY_Container_QTY.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_CNTR_QTY.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 19. Item
                if (chk_COPY_Item.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_Item.Text = "";
                    txt_Item_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 20. P/O Number
                if (chk_COPY_PO_Number.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_PO_No.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 21. Invoice Number
                if (chk_COPY_Invoice_Number.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_Inv_Number.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 22. FORMAN PIC
                if (chk_COPY_FM.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_FM_Sales.Text = "";
                    txt_FM_Sales_Name.Text = "";

                    pop_FM_OP.Text = "";
                    txt_FM_OP_Name.Text = "";

                    pop_FM_CS.Text = "";
                    txt_FM_CS_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 23. Freight Charge
                if (chk_COPY_FRT_Charge.Checked == true)
                {
                    sCheck_Copy += "Y";

                    GridClear();
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 24. Customs
                if (chk_COPY_JOB_Customs.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Customs.Checked = false;
                    txt_Customs.Text = "";
                    cmd_Customs.Text = "Action";
                    cmd_Customs.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 25. Truck
                if (chk_COPY_JOB_Truck.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Truck_Arrangement.Checked = false;
                    txt_Truck_Arrangement.Text = "";
                    cmd_Truck_Arrangement.Text = "Action";
                    cmd_Truck_Arrangement.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 26. Insurance
                if (chk_COPY_JOB_Insurance.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Insu.Checked = false;
                    txt_Insu.Text = "";
                    cmd_Insu.Text = "Action";
                    cmd_Insu.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 27. Document
                if (chk_COPY_JOB_Document.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Doc.Checked = false;
                    cmd_Doc.Text = "Action";
                    cmd_Doc.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 28. Packing
                if (chk_COPY_JOB_Packing.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Packing.Checked = false;
                    txt_Packing.Text = "";
                    cmd_Packing.Text = "Action";
                    cmd_Packing.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 29. CFS
                if (chk_COPY_JOB_CFS.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_CFS.Checked = false;
                    txt_CFS.Text = "";
                    cmd_CFS.Text = "Action";
                    cmd_CFS.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 30. Booking Mail
                if (chk_COPY_JOB_Mail_0.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Mail_0.Checked = false;
                    txt_Mail_0.Text = "";
                    cmd_Mail_0.Text = "Action";
                    cmd_Mail_0.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 31. Pre-Alert Mail
                if (chk_COPY_JOB_Mail_1.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Mail_1.Checked = false;
                    txt_Mail_1.Text = "";
                    cmd_Mail_1.Text = "Action";
                    cmd_Mail_1.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 32. SSR Mail
                if (chk_COPY_JOB_Mail_4.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Mail_4.Checked = false;
                    txt_Mail_4.Text = "";
                    cmd_Mail_4.Text = "Action";
                    cmd_Mail_4.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                //-------------------------------------------------------------------------------------

                //===== Save MBL No Table
                //for (int i = 0; i < cbo_MBL_No.Properties.Items.Count; i++)
                //{
                //    sResult = f_om_master_detail.save_MBL_No(txt_B_REF_No.Text.Trim(), (i + 1).ToString("00"), cbo_MBL_No.Properties.Items[i].ToString());

                //    if (i == 0)
                //    {
                //        sMBL_No_Text = cbo_MBL_No.Properties.Items[i].ToString();
                //    }
                //    else
                //    {
                //        sMBL_No_Text = sMBL_No_Text + ", " + cbo_MBL_No.Properties.Items[i].ToString();
                //    }
                //}

                //===== Save HBL No Table
                //for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
                //{
                //    sResult = f_om_booking.save_HBL_No(sSet_No, (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                //    if (i == 0)
                //    {
                //        sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                //    }
                //    else
                //    {
                //        sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                //    }
                //}
                Application.DoEvents();

                //===== 새로운 Booking No 채번
                sSet_No = f_co_set_no.getSetNo("BOOKING");
                Application.DoEvents();

                //===== Copy Booking Main Table
                sResult = f_om_booking.copy_Booking_SO(this, sSet_No, sMBL_No_Text, sHBL_No_Text, Common.comVarUserID, "N");
                Application.DoEvents();

                if(sResult == "SAVE")
                {
                    sResult = f_om_booking.save_Booking_Log(sSet_No);
                }

                //===== Copy Booking Check 
                bool bChk_Cust_ID = f_om_booking_copy_check.NEW_exist_Booking_Copy_Check(pop_Cust_ID.Text.Trim(), "SO");
                if (bChk_Cust_ID == true)
                    sResult = f_om_booking_copy_check.NEW_update_Booking_Copy_Check(pop_Cust_ID.Text.Trim(), sCheck_Copy.Trim(), "SO");
                else
                    sResult = f_om_booking_copy_check.NEW_save_Booking_Copy_Check(pop_Cust_ID.Text.Trim(), "SO", sCheck_Copy.Trim());

                Application.DoEvents();

                //===== Save Booking Freight (Grid Table) 
                freight_Save(sSet_No);
                Application.DoEvents();

                //===== Job Process Check Save
                sResult = f_om_job_check.delete_Job_Check(sSet_No, pop_Cust_ID.Text.Trim());
                save_Job_Process_Check(sSet_No, pop_Cust_ID.Text.Trim());
                Application.DoEvents();

                 //=====
                txt_B_REF_No.Text = sSet_No;
                cmd_Search_Click(null, null);

                //===== 비즈톡 전송
                //cmd_Biz_Send_Click(null, null);

                //=====
                XtraMessageBox.Show("Copy-Save Completed...!   ", "[ Copy ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txt_B_REF_No.Focus();
                pnl_Copy.Visible = false;

            }
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close_Copy_Check_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Copy.Visible = false;
        }

        private void pnl_Copy_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Copy.Left += e.X - PanelMouseDownLocation.X;
                pnl_Copy.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void pnl_Copy_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void txt_Bring_Seq_Leave(object sender, EventArgs e)
        {
           
        }        

        private void cmd_Truck_EDI_Click(object sender, EventArgs e)
        {
            //=====
            if (pop_Truck.Text == "ABC008")
            {
                if (frmMain._frmTruck_Status == null) frmMain._frmTruck_Status = new frmTruck_Status();
                if (frmMain._frmTruck_Status.IsDisposed == true) frmMain._frmTruck_Status = new frmTruck_Status();

                if (Properties.Settings.Default.Multi_Window != "Y")
                {
                    if (Common.formIsExist(frmMain._frmTruck_Status.GetType(), frmMain._Main_Frm))
                    {
                        //=====
                        frmMain._frmTruck_Status = new frmTruck_Status();
                        frmMain._frmTruck_Status.MdiParent = this.MdiParent;
                        frmMain._frmTruck_Status.Show();

                        if (txt_B_REF_No.Text.Trim() != "")
                        {
                            frmMain._frmTruck_Status.txt_Booking_No.Text = txt_B_REF_No.Text.Trim();
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "ABC로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmMain._frmTruck_Status.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "ABC로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        frmMain._frmTruck_Status.MdiParent = this.MdiParent;
                        frmMain._frmTruck_Status.Show();

                        if (txt_B_REF_No.Text.Trim() != "")
                        {
                            frmMain._frmTruck_Status.txt_Booking_No.Text = txt_B_REF_No.Text.Trim();
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "ABC로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmMain._frmTruck_Status.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "ABC로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    //=====
                    frmTruck_Status _frm = new frmTruck_Status();
                    _frm.MdiParent = this.MdiParent;
                    _frm.Show();

                    if (txt_B_REF_No.Text.Trim() != "")
                    {
                        _frm.txt_Booking_No.Text = txt_B_REF_No.Text.Trim();
                        _frm.cbo_Truck_Code.Text = "ABC로지스";
                        _frm.cmd_Search_Click(null, null);
                    }
                    else
                    {
                        _frm.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                        _frm.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                        _frm.cbo_Truck_Code.Text = "ABC로지스";
                        _frm.cmd_Search_Click(null, null);
                    }
                }

            }
            else if (pop_Truck.Text == "WON189") //===== 원더로지스
            {
                if (frmMain._frmTruck_Status == null) frmMain._frmTruck_Status = new frmTruck_Status();
                if (frmMain._frmTruck_Status.IsDisposed == true) frmMain._frmTruck_Status = new frmTruck_Status();

                if (Properties.Settings.Default.Multi_Window != "Y")
                {
                    if (Common.formIsExist(frmMain._frmTruck_Status.GetType(), frmMain._Main_Frm))
                    {
                        //=====
                        frmMain._frmTruck_Status = new frmTruck_Status();
                        frmMain._frmTruck_Status.MdiParent = this.MdiParent;
                        frmMain._frmTruck_Status.Show();

                        if (txt_B_REF_No.Text.Trim() != "")
                        {
                            frmMain._frmTruck_Status.txt_Booking_No.Text = txt_B_REF_No.Text.Trim();
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "원더로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmMain._frmTruck_Status.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "원더로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        frmMain._frmTruck_Status.MdiParent = this.MdiParent;
                        frmMain._frmTruck_Status.Show();

                        if (txt_B_REF_No.Text.Trim() != "")
                        {
                            frmMain._frmTruck_Status.txt_Booking_No.Text = txt_B_REF_No.Text.Trim();
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "원더로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmMain._frmTruck_Status.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "원더로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    //=====
                    frmTruck_Status _frm = new frmTruck_Status();
                    _frm.MdiParent = this.MdiParent;
                    _frm.Show();

                    if (txt_B_REF_No.Text.Trim() != "")
                    {
                        _frm.txt_Booking_No.Text = txt_B_REF_No.Text.Trim();
                        _frm.cbo_Truck_Code.Text = "원더로지스";
                        _frm.cmd_Search_Click(null, null);
                    }
                    else
                    {
                        _frm.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                        _frm.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                        _frm.cbo_Truck_Code.Text = "원더로지스";
                        _frm.cmd_Search_Click(null, null);
                    }
                }

            }
            else
            {
                XtraMessageBox.Show("[ABC008] ABC Logis & [WON189] 원더로지스 업체 만 가능한 EDI 입니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }
        }

        private void cmd_HBL_No_List_Click(object sender, EventArgs e)
        {
            //=====
            DataTable dt_1 = new DataTable();

            txt_HBL_No.Text = "";
            lst_HBL_No.Text = "";
            lst_HBL_No.Items.Clear();

            pnl_HBL_No_List.Location = new Point(515, 60);
            pnl_HBL_No_List.Visible = true;

            if (txt_B_REF_No.Text.Trim() != "")
            {
                dt_1 = f_om_booking.get_House_Detail(txt_B_REF_No.Text.Trim());

                for (int i = 0; i < dt_1.Rows.Count; i++)
                {
                    lst_HBL_No.Items.Add(dt_1.Rows[i]["hbl_no"].ToString());
                }
            }
        }

        private void cmd_DB_Sync_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;

            //=====
            if (cmd_DB_Sync.Enabled == false)
                return;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            if (rad_Lock.Checked == true)
            {
                XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ Display Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                Cursor.Current = Cursors.Default;
                return;
            }
            {
                sResult = f_om_booking.get_Booking_Close(txt_B_REF_No.Text.Trim());
                if (sResult == "Y")
                {
                    XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ DB Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    Cursor.Current = Cursors.Default;
                    return;
                }
            }

            //=====
            if (txt_J_B_REF_No.Text.Trim() != "" && txt_J_CUST_ID.Text.Trim() != "")
            {
                //=====
                DialogResult sYesNo = XtraMessageBox.Show("Do you want to start database syncing...?   ", "[ Synchronization ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    Cursor.Current = Cursors.Default;
                    return;
                }

                //=====
                save_Job_Process_Check(txt_J_B_REF_No.Text.Trim(), txt_J_CUST_ID.Text.Trim());
                display_Job_Process_Check(txt_J_B_REF_No.Text.Trim(), txt_J_CUST_ID.Text.Trim());
            }

            //=====
            cmd_DB_Sync.Visible = false;

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Get_Customs_Click(object sender, EventArgs e)
        {
            //=====
            txt_Customs.Text = txt_Clearance_Name.Text.Trim();
        }

        private void cmd_Customs_Click(object sender, EventArgs e)
        {
            //=====
            if (cmd_Customs.Text == "Action")
            {
                cmd_Customs.Text = "Done";
                cmd_Customs.Image = OMS.Properties.Resources.blue_ball;
            }
            else
            {
                cmd_Customs.Text = "Action";
                cmd_Customs.Image = OMS.Properties.Resources.red_ball;
            }
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

       

        private void cmd_Get_Truck_Arrangement_Click(object sender, EventArgs e)
        {
            //=====
            txt_Truck_Arrangement.Text = txt_Truck_Name.Text.Trim();
        }

        private void cmd_Truck_Arrangement_Click(object sender, EventArgs e)
        {
            //=====
            if (cmd_Truck_Arrangement.Text == "Action")
            {
                cmd_Truck_Arrangement.Text = "Done";
                cmd_Truck_Arrangement.Image = OMS.Properties.Resources.blue_ball;
            }
            else
            {
                cmd_Truck_Arrangement.Text = "Action";
                cmd_Truck_Arrangement.Image = OMS.Properties.Resources.red_ball;
            }
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void tab_Process_Leave(object sender, EventArgs e)
        {
            //=====
            if (cmd_DB_Sync.Visible == true)
                cmd_DB_Sync_Click(null, null);
        }

        private void cmd_Get_Insu_Click(object sender, EventArgs e)
        {
            //=====
            txt_Insu.Text = txt_Insurance_Name.Text.Trim();
        }

        private void cmd_Insu_Click(object sender, EventArgs e)
        {
            //=====
            if (cmd_Insu.Text == "Action")
            {
                cmd_Insu.Text = "Done";
                cmd_Insu.Image = OMS.Properties.Resources.blue_ball;
            }
            else
            {
                cmd_Insu.Text = "Action";
                cmd_Insu.Image = OMS.Properties.Resources.red_ball;
            }
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_Doc_Click(object sender, EventArgs e)
        {
            //=====
            if (cmd_Doc.Text == "Action")
            {
                cmd_Doc.Text = "Done";
                cmd_Doc.Image = OMS.Properties.Resources.blue_ball;
            }
            else
            {
                cmd_Doc.Text = "Action";
                cmd_Doc.Image = OMS.Properties.Resources.red_ball;
            }
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_Packing_Click(object sender, EventArgs e)
        {
            //=====
            if (cmd_Packing.Text == "Action")
            {
                cmd_Packing.Text = "Done";
                cmd_Packing.Image = OMS.Properties.Resources.blue_ball;
            }
            else
            {
                cmd_Packing.Text = "Action";
                cmd_Packing.Image = OMS.Properties.Resources.red_ball;
            }
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_CFS_Click(object sender, EventArgs e)
        {
            //=====
            if (cmd_CFS.Text == "Action")
            {
                cmd_CFS.Text = "Done";
                cmd_CFS.Image = OMS.Properties.Resources.blue_ball;
            }
            else
            {
                cmd_CFS.Text = "Action";
                cmd_CFS.Image = OMS.Properties.Resources.red_ball;
            }
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_Mail_0_Click(object sender, EventArgs e)
        {
            //=====
            DataTable dt_1 = new DataTable();
            frmMail_Booking_Send_SO _frm_Booking = new frmMail_Booking_Send_SO(this);

            //=====
            string sREF_No = "", sCust_Name = "", sCust_ID = "";
            string sMail_Addr = "", sMail_Receiver = "";
            string sMail_CC = "", sSalesID = "";
            string sVessel = "", sVoyage = "";
            string sPOL = "", sPOD = "", sDilivery = "";
            string sLiner_Name = "", sCoload_Name = "", sCargo = "";
            string sDocu = "";
            string sUp_Place = "", sDown_Place = "", sPickUp_Place = "", sPickDown_Place = "";
            string sCntr_Qty = "", sBooking_NO = "", sPickUp_DT = "";
            string sPkg_Qty = "", sPkg_Unit = "", sG_WT = "", sC_WT = "";
            string sDimension = "";
            string sPickup_Pic = "", sPickup_Tel = "";
            string sPickDown_Pic = "", sPickDown_Tel = "";
            string sShip_Method = "";
            string sPORT_1_ETD = "", sPORT_1_ETA = "", sDeliver_ETA = "";
            string sCust_Nmae = "", sCust_Pic_Name = "";
            string sFCL_LCL = "";

            //=====
            sREF_No = txt_B_REF_No.Text.ToString().Trim();

            dt_1 = f_om_booking.NEW_get_Booking(sREF_No, "S", "O");
            if (dt_1.Rows.Count > 0)
            {
                sCust_ID = dt_1.Rows[0]["CUST_ID"].ToString().Trim();
                sShip_Method = dt_1.Rows[0]["SHIP_METHOD"].ToString().Trim();

                sCust_Nmae = dt_1.Rows[0]["CUST_NAME"].ToString().Trim();
                sCust_Pic_Name = dt_1.Rows[0]["CUST_PIC_NAME"].ToString().Trim();
                sPOL = dt_1.Rows[0]["POL_NAME"].ToString().Trim();
                sVessel = dt_1.Rows[0]["VESSEL"].ToString().Trim();
                sVoyage = dt_1.Rows[0]["VOYAGE"].ToString().Trim();
                sPOD = dt_1.Rows[0]["POD_NAME"].ToString().Trim();
                sDilivery = dt_1.Rows[0]["DELIVERY_PORT_NAME"].ToString().Trim();
                sPORT_1_ETD = dt_1.Rows[0]["PORT_1_ETD"].ToString().Trim();

                sPORT_1_ETA = dt_1.Rows[0]["PORT_1_ETA"].ToString().Trim();
                sDeliver_ETA = dt_1.Rows[0]["DLI_ETA"].ToString().Trim();
                sLiner_Name = dt_1.Rows[0]["CARRIER_NAME"].ToString().Trim();
                sCoload_Name = dt_1.Rows[0]["COLOAD_NAME"].ToString().Trim();

                sCargo = dt_1.Rows[0]["CARGO_C_TM"].ToString().Trim();
                sDocu = dt_1.Rows[0]["DOCU_C_TM"].ToString().Trim();
                sUp_Place = dt_1.Rows[0]["UP_PLACE"].ToString().Trim();
                sDown_Place = dt_1.Rows[0]["DOWN_PLACE"].ToString().Trim();

                sCntr_Qty = dt_1.Rows[0]["CNTR_QTY"].ToString().Trim();
                sBooking_NO = dt_1.Rows[0]["BOOKING_NO"].ToString().Trim();
                sPickUp_DT = dt_1.Rows[0]["PICKUP_TM"].ToString().Trim();

                sPickup_Pic = dt_1.Rows[0]["PICKUP_PIC"].ToString().Trim();
                sPickup_Tel = dt_1.Rows[0]["PICKUP_TEL"].ToString().Trim();
                sPickUp_Place = dt_1.Rows[0]["PICKUP_PLACE"].ToString().Trim();

                sPickDown_Pic = dt_1.Rows[0]["BRING_PIC"].ToString().Trim();
                sPickDown_Tel = dt_1.Rows[0]["BRING_TEL"].ToString().Trim();
                sPickDown_Place = dt_1.Rows[0]["BRING_PLACE"].ToString().Trim();

                sPkg_Qty = dt_1.Rows[0]["pkg_qty"].ToString().Trim();
                sPkg_Unit = dt_1.Rows[0]["pkg_unit"].ToString().Trim();
                if (sPkg_Unit != "") sPkg_Unit += "/";


                sG_WT = dt_1.Rows[0]["g_wt"].ToString().Trim();
                if (sG_WT != "") sG_WT += "KGS/";

                sC_WT = dt_1.Rows[0]["c_wt"].ToString().Trim();
                if (sC_WT != "") sC_WT += "KGS/";

                sDimension = dt_1.Rows[0]["dimension"].ToString().Trim();
                if (sDimension != "") sDimension += "CBM/";

            }

            dt_1.Dispose();

             //=====
            if (sCust_ID != "" && sCust_ID != null)
            {
                //===== 고객 전달 Mail 
                dt_1 = f_co_cust_1.get_CUST_1(sCust_ID);

                for (int i = 0; i < dt_1.Rows.Count; i++)
                {
                    sMail_Addr = dt_1.Rows[i]["PIC_MAIL"].ToString().Trim();
                    sMail_Receiver = dt_1.Rows[i]["PIC_NAME"].ToString().Trim();
                    if (sMail_Addr != "")
                        _frm_Booking.lst_Receiver.Items.Add("[" + sMail_Receiver + "] " + sMail_Addr);
                }
                dt_1.Dispose();

                //===== FORMAN 영업사운 mail
                dt_1 = f_co_customer.get_Customer(sCust_ID);
                if (dt_1.Rows.Count > 0)
                {
                    sCust_Name = dt_1.Rows[0]["CUST_ENAME"].ToString().Trim();
                    sSalesID = dt_1.Rows[0]["SALESMAN"].ToString().Trim();
                }
                dt_1.Dispose();

                dt_1 = f_co_user.Get_USER(sSalesID);
                if (dt_1.Rows.Count > 0)
                    sMail_CC = dt_1.Rows[0]["EMAIL"].ToString().Trim();

                dt_1.Dispose();

                if (Common.comVarUserEMail != "")
                    _frm_Booking.lst_CC.Items.Add("[" + Common.comVarUser_K_Name + "] " + Common.comVarUserEMail);

                if (sMail_CC != "" && sMail_CC != null)
                    _frm_Booking.lst_CC.Items.Add("[" + sSalesID + "] " + sMail_CC);


                //=====
                _frm_Booking.lbl_B_REF_No.Text = sREF_No;
                _frm_Booking.lbl_CUST_ID.Text = sCust_ID;
                _frm_Booking.lbl_CUST_Name.Text = sCust_Name;
                _frm_Booking.lbl_Mail_Type.Text = "Mail_0";
                _frm_Booking.lbl_Ship_Type.Text = sShip_Method;

                //=====
                _frm_Booking.txt_SHIPPER.Text = sCust_Nmae;
                _frm_Booking.txt_PIC.Text = sCust_Pic_Name;

                _frm_Booking.txt_POL_POD.Text = sPOL + " - " + sPOD;
                _frm_Booking.txt_Delivery.Text = sDilivery;
                _frm_Booking.txt_VESSEL_NAME.Text = sVessel + " / " + sVoyage;
                
                //===== LINER OR COLOAD DATA EXIST
                if (sLiner_Name.Trim() != "")
                {
                    _frm_Booking.txt_LINE.Text = sLiner_Name;
                }
                else if (sCoload_Name.Trim() != "")
                {
                    _frm_Booking.txt_LINE.Text = sCoload_Name;
                }
                else
                {
                    _frm_Booking.txt_LINE.Text = "";
                }

                if(rad_FCL.Checked==true)
                    sFCL_LCL = "FCL";
                else
                    sFCL_LCL = "LCL";

                _frm_Booking.txt_Subject.Text = "[포맨해운 / " + txt_Cust_Name.Text.Trim() + "] " + sPOL + " - " + sPOD + " " + sFCL_LCL + " " + txt_CNTR_QTY.Text.Trim() + " ETD:" + dtm_Port_1_ETD.Text;

                if (rad_FCL.Checked == true) _frm_Booking.txt_SIZE_QTY.Text = sCntr_Qty;
                else _frm_Booking.txt_SIZE_QTY.Text = sPkg_Qty + sPkg_Unit + sDimension + sG_WT + sC_WT;

                // 2016 - 06 - 23 김도연 Document Date Time, Cargo Date Time 수정
                if (sDocu.Length <= 8)
                    _frm_Booking.txt_DOC.Text = Common.convert_8_DateTime(sDocu);
                else
                    _frm_Booking.txt_DOC.Text = Common.convert_Full_DateTime(sDocu);

                if (sCargo.Length <= 8)
                    _frm_Booking.txt_CARGO.Text = Common.convert_8_DateTime(sCargo);
                else
                    _frm_Booking.txt_CARGO.Text = Common.convert_Full_DateTime(sCargo);
               
                _frm_Booking.txt_ETD.Text = Common.convert_8_DateTime(sPORT_1_ETD);
                _frm_Booking.txt_ETA.Text = Common.convert_8_DateTime(sPORT_1_ETA);
                _frm_Booking.txt_Custom_1.Text = Common.convert_8_DateTime(sDeliver_ETA);
                _frm_Booking.lab_Custom_1.Text = "DELIVERY ETA";
                _frm_Booking.lab_Custom_1.Visible = true;

                _frm_Booking.txt_BOOKING_NO.Text = sBooking_NO;

                // 2016 - 06 - 23 김도연 Pickup Date Time 수정
                if (sPickUp_DT.Length <= 8)
                    _frm_Booking.txt_DATE.Text = Common.convert_8_DateTime(sPickUp_DT);
                else
                    _frm_Booking.txt_DATE.Text = Common.convert_Full_DateTime(sPickUp_DT);

                _frm_Booking.txt_UP_PLACE.Text = sUp_Place;
                _frm_Booking.txt_Up_Addr.Text = sPickUp_Place;
                _frm_Booking.txt_Pick.Text = sPickup_Pic + "/" + sPickup_Tel;
                //_frm_Booking.txt_PLACE.Text = sPickUp_Place;

                _frm_Booking.txt_Custom_3.Text = sDown_Place;
                _frm_Booking.txt_Custom_2.Text = sPickDown_Place;
                _frm_Booking.txt_Custom_4.Text = sPickDown_Pic + "/" + sPickDown_Tel;
            }

            //=====
            _frm_Booking.Size = new System.Drawing.Size(677, 653);
            _frm_Booking.ShowDialog();
        }

        private void cmd_Mail_1_Click(object sender, EventArgs e)
        {
            //=====
            mail_send_main("Mail_1");
        }

        private void cmd_Mail_2_Click(object sender, EventArgs e)
        {
            //=====
            mail_send_main("Mail_2");
        }

        private void cmd_Mail_3_Click(object sender, EventArgs e)
        {
            //=====
            mail_send_main("Mail_3");
        }

        private void cmd_Mail_4_Click(object sender, EventArgs e)
        {
            //===== 임시로
            string sMail_DB_Result = "";

            XtraMessageBox.Show("SSR 관련 Mail 전송은 개발 중 입니다.  단지 SSR Mail 전송의 완료 기록은 저장이 됩니다...!   ", "[ Action / Done ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);

            if (txt_J_B_REF_No.Text.Trim() != "" && txt_J_CUST_ID.Text.Trim() != "")
            {
                sMail_DB_Result = f_om_job_check.update_Job_Check(txt_J_B_REF_No.Text, txt_J_CUST_ID.Text, "Mail_4");
                display_Job_Process_Check(txt_J_B_REF_No.Text, txt_J_CUST_ID.Text);
                cmd_DB_Sync.Visible = false;
            }
        }

        private void mail_send_main(string sArg_Mail_Type)
        {
            DataTable dt_1 = new DataTable();

            //=====
            string sREF_No = null;
            string sCust_Name = null;
            string sCust_ID = null;
            string sMail_Addr = null;
            string sMail_Receiver = null;
            string sMail_CC = null;
            string sSalesID = null;
            string sMBL_No = null, sDir_BL = null;
            string sHBL_No = null;
            string sVessel = null;
            string sVoyage = null;
            string sFLT_No = null;
            string sPOL = null;
            string sPOD = null;
            string sPORT_1_ETD = null;
            string sPORT_1_ETD_Time = null;
            string sPORT_1_ETA = null;
            string sPORT_1_ETA_Time = null;
            string sPKG_QTY = null;
            string sG_WT = null;
            string sDIMENSION = null;
            string sCargo_Detail = null;
            string sContents = null;
            string sCntr_Qty = null;

            //=====
            sREF_No = txt_B_REF_No.Text.ToString().Trim();

            dt_1 = f_om_booking.get_Booking(sREF_No);
            if (dt_1.Rows.Count > 0)
            {
                sCust_ID = dt_1.Rows[0]["CUST_ID"].ToString().Trim();
                sMBL_No = dt_1.Rows[0]["MBL_NO"].ToString().Trim();
                sDir_BL = dt_1.Rows[0]["DIRECT_BL"].ToString().Trim();
                sHBL_No = dt_1.Rows[0]["HBL_NO"].ToString().Trim();
                sPOL = dt_1.Rows[0]["POL_NAME"].ToString().Trim();
                sVessel = dt_1.Rows[0]["VESSEL"].ToString().Trim();
                sVoyage = dt_1.Rows[0]["VOYAGE"].ToString().Trim();
                sFLT_No = dt_1.Rows[0]["FLT_NO_1"].ToString().Trim();
                sPOD = dt_1.Rows[0]["POD_NAME"].ToString().Trim();
                sPORT_1_ETD = dt_1.Rows[0]["PORT_1_ETD"].ToString().Trim();
                sPORT_1_ETD_Time = dt_1.Rows[0]["PORT_1_ETD_TIME"].ToString().Trim();
                sPORT_1_ETA = dt_1.Rows[0]["PORT_1_ETA"].ToString().Trim();
                sPORT_1_ETA_Time = dt_1.Rows[0]["PORT_1_ETA_TIME"].ToString().Trim();

                sPKG_QTY = dt_1.Rows[0]["PKG_QTY"].ToString();
                if (sPKG_QTY != "") sPKG_QTY = string.Format("{0:#,###.##}", double.Parse(sPKG_QTY));

                sG_WT = dt_1.Rows[0]["G_WT"].ToString();
                if (sG_WT != "") sG_WT = string.Format("{0:#,###.##}", double.Parse(sG_WT));

                sDIMENSION = dt_1.Rows[0]["DIMENSION"].ToString();
                if (sDIMENSION != "") sDIMENSION = string.Format("{0:#,###.##}", double.Parse(sDIMENSION));


                //======
                sCntr_Qty = dt_1.Rows[0]["CNTR_QTY"].ToString().Trim();
                sCargo_Detail = sPKG_QTY + "CNT" + "/ " + sG_WT + "KG" + "/ " + sDIMENSION + "CBM";

                if (sArg_Mail_Type == "Mail_1")
                {
                    sContents = "상기 선적 건이 " + Common.convert_8_DateTime(sPORT_1_ETD) + " 에 On Board 및 출항 하였음을 통보 드립니다.";
                }

                if (sArg_Mail_Type == "Mail_2")
                {
                    sContents = "FOR THIS SHIPMENT, PLEASE BE INFORMED VESSEL ARRIVAL DATE " +
                                "해당 선적건의 실제 도착일을 통지해드리니 위 정보를 참고 부탁 드립니다.";
                }

                if (sArg_Mail_Type == "Mail_3")
                {
                    sCargo_Detail += "/ " + sCntr_Qty;
                    sContents = "상기 선적건 D/O Release 되었음을 통보 드립니다.";
                }
            }
            dt_1.Dispose();

            //=====
            if (sCust_ID != "" && sCust_ID != null)
            {
                //===== 

                frmMail_Send_SO _frm = new frmMail_Send_SO(this);

                _frm.lst_Receiver.Items.Clear();
                _frm.lst_CC.Items.Clear();

                //=====
                _frm.lbl_Mail_Type.Text = sArg_Mail_Type;

                //===== 고객 전달 Mail 
                dt_1 = f_co_cust_1.get_CUST_1(sCust_ID);

                for (int i = 0; i < dt_1.Rows.Count; i++)
                {
                    sMail_Addr = dt_1.Rows[i]["PIC_MAIL"].ToString().Trim();
                    sMail_Receiver = dt_1.Rows[i]["PIC_NAME"].ToString().Trim();
                    if (sMail_Addr != "")
                        _frm.lst_Receiver.Items.Add("[" + sMail_Receiver + "] " + sMail_Addr);
                }
                dt_1.Dispose();

                //===== FORMAN 영업사운 mail
                dt_1 = f_co_customer.get_Customer(sCust_ID);
                if (dt_1.Rows.Count > 0)
                {
                    sCust_Name = dt_1.Rows[0]["CUST_ENAME"].ToString().Trim();
                    sSalesID = dt_1.Rows[0]["SALESMAN"].ToString().Trim();
                }
                dt_1.Dispose();

                _frm.lbl_B_REF_No.Text = txt_J_B_REF_No.Text.Trim();
                _frm.lbl_CUST_ID.Text = sCust_ID;
                _frm.lbl_CUST_Name.Text = sCust_Name;

                dt_1 = f_co_user.Get_USER(sSalesID);
                if (dt_1.Rows.Count > 0)
                    sMail_CC = dt_1.Rows[0]["EMAIL"].ToString().Trim();

                dt_1.Dispose();

                if (Common.comVarUserEMail != "")
                    _frm.lst_CC.Items.Add("[" + Common.comVarUser_K_Name + "] " + Common.comVarUserEMail);

                if (sMail_CC != "" && sMail_CC != null)
                    _frm.lst_CC.Items.Add("[" + sSalesID + "] " + sMail_CC);

                // DIRECT B/L Check
                if (sDir_BL == "Y")
                {
                    _frm.lbl_MH_BL_NO.Text = "MASTER B/L NO";
                    _frm.txt_HBL_No.Text = sMBL_No;
                }
                else
                {
                    _frm.lbl_MH_BL_NO.Text = "HOUSE B/L NO";
                    _frm.txt_HBL_No.Text = sHBL_No;
                }

                if (sArg_Mail_Type == "Mail_1")
                {
                    //===== Subject
                    _frm.txt_Subject.Text = "[ FORMAN SHIPPING ] On Board Shipment Advice";
                    _frm.txt_Mail_Guide.Text = "[ DEPARTURE NOTICE ]";
                    _frm.txt_Mail_Guide_1.Text = "*** On Board Shipment Advice ***";
                    _frm.lbl_ATD_ATA.Text = "ATD";
                }

                if (sArg_Mail_Type == "Mail_2")
                {
                    //===== Subject
                    _frm.txt_Subject.Text = "[ FORMAN SHIPPING ] Shipment Arrival Advice";
                    _frm.txt_Mail_Guide.Text = "[ ARRIVAL NOTICE ]";
                    _frm.txt_Mail_Guide_1.Text = "*** Shipment Arrival Advice ***";
                    _frm.lbl_ATD_ATA.Text = "ATA";
                }

                if (sArg_Mail_Type == "Mail_3")
                {
                    //===== Subject
                    _frm.txt_Subject.Text = "[ FORMAN SHIPPING ] D/O Release";
                    _frm.txt_Mail_Guide.Text = "[ DELEVERY ORDER RELEASE ]";
                    _frm.txt_Mail_Guide_1.Text = "*** Shipment D/O Release ***";
                    _frm.lbl_ATD_ATA.Text = "ATA";
                }

                _frm.lbl_Vessel_FLT.Text = "Vessel Name";
                _frm.txt_VESSEL_FLTNo.Text = sVessel + " " + sVoyage;
                _frm.lbl_Ship_Type.Text = "OCEAN";

                if (sArg_Mail_Type == "Mail_1") _frm.txt_ATD_ATA.Text = Common.convert_8_DateTime(sPORT_1_ETD);
                if (sArg_Mail_Type == "Mail_2") _frm.txt_ATD_ATA.Text = Common.convert_8_DateTime(sPORT_1_ETA);

                _frm.txt_POL.Text = sPOL;
                _frm.txt_POD.Text = sPOD;
                _frm.txt_Cargo_Detail.Text = sCargo_Detail;

                _frm.mom_Contents.Text = sContents;
                //_frm.txt_Contents.Text = sContents;

                //=====
                _frm.Size = new System.Drawing.Size(677, 653);
                _frm.ShowDialog();

            }
        }

        private void txt_Customs_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void txt_Truck_Arrangement_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void txt_Insu_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void txt_Packing_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void txt_CFS_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_REASON_Exist_Click(object sender, EventArgs e)
        {
            //=====
            string sW_DT = null;
            string sM_Reason = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            frmBooking_M_Reason _frm = new frmBooking_M_Reason();
            _frm.Size = new System.Drawing.Size(654, 318);

            dr_1 = f_om_booking_modi_reason.get_Booking_Modi_Reason(txt_B_REF_No.Text.Trim());

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    sW_DT = dr_1["W_DT"].ToString().Trim();
                    sM_Reason = dr_1["M_REASON"].ToString().Trim();
                    sM_Reason = sM_Reason.Replace("\r\n", " ");

                    _frm.mom_Reason.Text += "[" + sW_DT.Substring(0, 4) + "-" + sW_DT.Substring(4, 2) + "-" + sW_DT.Substring(6, 2) + "]" + " " + sM_Reason + "\r\n";
                }
            }
            dr_1.Close();

            _frm.ShowDialog();

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Reason_Close_Click(object sender, EventArgs e)
        {
            //=====
            cmd_CIPL_Del.Visible = false;
        }

        private void cmd_HBL_No_Insert_Click(object sender, EventArgs e)
        {
            int sFlag = 0;

            if (txt_HBL_No.Text.Trim() != "")
            {
                for (int j = 0; j < lst_HBL_No.ItemCount; j++)
                {
                    if (txt_HBL_No.Text.Trim() == lst_HBL_No.Items[j].ToString().Trim())
                    {
                        sFlag = 1;
                    }
                }

                if (sFlag == 0)
                {
                    lst_HBL_No.Items.Add(txt_HBL_No.Text.Trim());
                    txt_HBL_No.Text = "";
                }
            }
            else
            {
                txt_HBL_No.Text = "";
            }
        }

        private void cmd_HBL_No_Delete_Click(object sender, EventArgs e)
        {
            lst_HBL_No.Items.Remove(lst_HBL_No.SelectedItem);
        }

        private void cmd_HBL_No_Save_Click(object sender, EventArgs e)
        {
            cbo_HBL_No.Text = "";
            cbo_HBL_No.Properties.Items.Clear();
            Boolean chkFirst = true;

            if (lst_HBL_No.Items.Count > 0)
            {
                for (int i = 0; i < lst_HBL_No.Items.Count; i++)
                {
                    if (lst_HBL_No.Items[i].ToString().Trim() != "")
                    {
                        cbo_HBL_No.Properties.Items.Add(lst_HBL_No.Items[i].ToString().Trim());

                        if (chkFirst == true)
                        {
                            cbo_HBL_No.Text = lst_HBL_No.Items[i].ToString();
                            chkFirst = false;
                        }
                    }
                }

                pnl_HBL_No_List.Visible = false;
            }
            else
            {
                //XtraMessageBox.Show("HBL No not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pnl_HBL_No_List.Visible = false;
            }
        }

        private void cmd_HBL_No_Close_Click(object sender, EventArgs e)
        {
            pnl_HBL_No_List.Visible = false;
        }

        private void chk_Customs_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Customs.Checked == true)
                pnl_Customs.Visible = true;
            else
                pnl_Customs.Visible = false;

            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_Truck_Arrangement_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Truck_Arrangement.Checked == true)
                pnl_Truck_Arrangement.Visible = true;
            else
                pnl_Truck_Arrangement.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_Insu_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Insu.Checked == true)
                pnl_Insu.Visible = true;
            else
                pnl_Insu.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_Doc_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Doc.Checked == true)
                pnl_Doc.Visible = true;
            else
                pnl_Doc.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_Packing_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Packing.Checked == true)
                pnl_Packing.Visible = true;
            else
                pnl_Packing.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_CFS_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_CFS.Checked == true)
                pnl_CFS.Visible = true;
            else
                pnl_CFS.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_Mail_0_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Mail_0.Checked == true)
                pnl_Booking.Visible = true;
            else
                pnl_Booking.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_Mail_1_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Mail_1.Checked == true)
                pnl_Mail_1.Visible = true;
            else
                pnl_Mail_1.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_Mail_4_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Mail_4.Checked == true)
                pnl_Mail_4.Visible = true;
            else
                pnl_Mail_4.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_Work_List_Input_Click(object sender, EventArgs e)
        {
            //=====
            if (mem_Work_List.Text.Trim() != "")
            {
                mem_Work_List.Text = txt_Work_List.Text;
            }
            else
            {
                mem_Work_List.Text = dtm_Pickup_TM.Text.Trim() + " " + txt_Pickup_Time.Text.Trim() + " / " + txt_CNTR_QTY.Text.Trim();
            }
            
            pnl_Work_List.Location = new Point(887, 388);
            txt_Work_List.Properties.ReadOnly = true;
            txt_Work_List.BackColor = Color.FromArgb(224, 224, 224);
            pnl_Work_List.Visible = true;
        }

        private void cmd_Work_List_Quit_Click(object sender, EventArgs e)
        {
            //=====
            txt_Work_List.Text = mem_Work_List.Text;
            txt_Work_List.Properties.ReadOnly = false;
            txt_Work_List.BackColor = Color.White;
            pnl_Work_List.Visible = false;
        }

        private void cmd_MBL_No_List_Click(object sender, EventArgs e)
        {
            //=====
            DataTable dt_1 = new DataTable();

            txt_MBL_No.Text = "";
            lst_MBL_No.Text = "";
            lst_MBL_No.Items.Clear();

            pnl_MBL_No_List.Location = new Point(515, 60);
            pnl_MBL_No_List.Visible = true;

            if (txt_B_REF_No.Text.Trim() != "")
            {
                dt_1 = f_om_master_detail.get_Master_Detail(txt_B_REF_No.Text.Trim());

                for (int i = 0; i < dt_1.Rows.Count; i++)
                {
                    lst_MBL_No.Items.Add(dt_1.Rows[i]["mbl_no"].ToString());
                }
            }
        }

        private void cmd_MBL_No_Insert_Click(object sender, EventArgs e)
        {
            int sFlag = 0;

            if (txt_MBL_No.Text.Trim() != "")
            {
                for (int j = 0; j < lst_MBL_No.ItemCount; j++)
                {
                    if (txt_MBL_No.Text.Trim() == lst_MBL_No.Items[j].ToString().Trim())
                    {
                        sFlag = 1;
                    }
                }

                if (sFlag == 0)
                {
                    lst_MBL_No.Items.Add(txt_MBL_No.Text.Trim());
                    txt_MBL_No.Text = "";
                }
            }
            else
            {
                txt_MBL_No.Text = "";
            }
        }

        private void cmd_MBL_No_Delete_Click(object sender, EventArgs e)
        {
            lst_MBL_No.Items.Remove(lst_MBL_No.SelectedItem);
        }

        private void cmd_MBL_No_Save_Click(object sender, EventArgs e)
        {
            cbo_MBL_No.Text = "";
            cbo_MBL_No.Properties.Items.Clear();
            Boolean chkFirst = true;

            if (lst_MBL_No.Items.Count > 0)
            {
                for (int i = 0; i < lst_MBL_No.Items.Count; i++)
                {
                    if (lst_MBL_No.Items[i].ToString().Trim() != "")
                    {
                        cbo_MBL_No.Properties.Items.Add(lst_MBL_No.Items[i].ToString().Trim());

                        if (chkFirst == true)
                        {
                            cbo_MBL_No.Text = lst_MBL_No.Items[i].ToString();
                            chkFirst = false;
                        }
                    }
                }

                pnl_MBL_No_List.Visible = false;
            }
            else
            {
                //XtraMessageBox.Show("HBL No not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pnl_MBL_No_List.Visible = false;
            }
        }

        private void cmd_MBL_No_Close_Click(object sender, EventArgs e)
        {
            pnl_MBL_No_List.Visible = false;
        }

        private void txt_Place_Seq_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_Place_Seq.Text == "")
            {
                return;
            }

            //=====
            dt_POPUP = f_co_cust_3.get_Full_CUST3(pop_Cust_ID.Text.Trim(), txt_Place_Seq.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Place_TEL.Text = dt_POPUP.Rows[0]["PIC_TEL"].ToString().Trim();
                txt_Place_PIC.Text = dt_POPUP.Rows[0]["PIC_NAME"].ToString().Trim();
                txt_Place_Addr.Text = dt_POPUP.Rows[0]["PICKUP_PLACE"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("PIC Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                //txt_Place_Seq.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        private void dtm_Pickup_TM_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Pickup_TM.Text != "")
            {
                if (dtm_Pickup_TM.Text.Substring(0, 1) == "0" || dtm_Pickup_TM.Text.Substring(0, 1) == "_") dtm_Pickup_TM.EditValue = null;
            }
        }

        private void dtm_DOCU_C_TM_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_DOCU_C_TM.Text != "")
            {
                if (dtm_DOCU_C_TM.Text.Substring(0, 1) == "0" || dtm_DOCU_C_TM.Text.Substring(0, 1) == "_") dtm_DOCU_C_TM.EditValue = null;
            }
        }

        private void dtm_Cargo_C_TM_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Cargo_C_TM.Text != "")
            {
                if (dtm_Cargo_C_TM.Text.Substring(0, 1) == "0" || dtm_Cargo_C_TM.Text.Substring(0, 1) == "_") dtm_Cargo_C_TM.EditValue = null;
            }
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
                case Keys.F6:
                    if ((keyData) != 0)
                    {
                        cmd_Delete_Click(null, null);
                        return true;
                    }
                    break;
                case Keys.F5:
                    if ((keyData) != 0)
                    {
                        frmBooking_Clear();
                    }
                    break;
            }

            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void txt_Cust_Name_Leave(object sender, EventArgs e)
        {
            //=====
            pop_PIC_ID.Focus();
        }

        private void dtm_Port_1_ETD_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Port_1_ETD.Text != "")
            {
                if (dtm_Port_1_ETD.Text.Substring(0, 1) == "0" || dtm_Port_1_ETD.Text.Substring(0, 1) == "_") dtm_Port_1_ETD.EditValue = null;
            }
        }

        private void dtm_Port_1_ETA_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Port_1_ETA.Text != "")
            {
                if (dtm_Port_1_ETA.Text.Substring(0, 1) == "0" || dtm_Port_1_ETA.Text.Substring(0, 1) == "_") dtm_Port_1_ETA.EditValue = null;
            }
        }

        private void cmd_Caution_Click(object sender, EventArgs e)
        {
            //=====
            dr_1 = f_co_sop.get_SOP(pop_Cust_ID.Text.Trim());

            if (dr_1.HasRows)
            {
                frmCustomer _frm = new frmCustomer();
                _frm.txt_Customer_ID.Text = pop_Cust_ID.Text.Trim();
                _frm.cmdSearch_Click(null, null);
                _frm.Size = new System.Drawing.Size(1280, 850);
                _frm.StartPosition = FormStartPosition.CenterScreen;
                _frm.Show();
                _frm.tabMain.SelectedTabPage = _frm.page_SOP_Basic;
            }
            else
            {
                cmd_Caution.Visible = false;
            }

            dr_1.Close();
        }

        private void lst_HBL_No_KeyDown(object sender, KeyEventArgs e)
        {
            string sItems = "";

            if (e.Modifiers == Keys.Control)
            {
                switch (e.KeyCode)
                {
                    case Keys.C:
                        for (int i = 0; i < lst_HBL_No.Items.Count; i++)
                        {
                            sItems += lst_HBL_No.SelectedItems[i].ToString().Trim() + "\r\n";
                        }
                        Clipboard.SetText(sItems.Trim());

                        break;
                }
            }
        }

        private void lst_MBL_No_KeyDown(object sender, KeyEventArgs e)
        {
            string sItems = "";

            if (e.Modifiers == Keys.Control)
            {
                switch (e.KeyCode)
                {
                    case Keys.C:
                        for (int i = 0; i < lst_MBL_No.Items.Count; i++)
                        {
                            sItems += lst_MBL_No.SelectedItems[i].ToString().Trim() + "\r\n";
                        }
                        Clipboard.SetText(sItems.Trim());

                        break;
                }
            }
        }

        private void tg_JOB_ON_OFF_Toggled(object sender, EventArgs e)
        {
            if (tg_JOB_ON_OFF.IsOn)
            {
                chk_Customs.Checked = false;
                chk_Truck_Arrangement.Checked = false;
                chk_Insu.Checked = false;
                chk_Doc.Checked = false;
                chk_Packing.Checked = false;
                chk_CFS.Checked = false;
                chk_Mail_0.Checked = false;
                chk_Mail_1.Checked = false;
                chk_Mail_4.Checked = false;
            }
            else
            {
                chk_Customs.Checked = true;
                chk_Truck_Arrangement.Checked = true;
                chk_Insu.Checked = true;
                chk_Doc.Checked = true;
                chk_Packing.Checked = true;
                chk_CFS.Checked = true;
                chk_Mail_0.Checked = true;
                chk_Mail_1.Checked = true;
                chk_Mail_4.Checked = true;
            }
        }

        private void pop_Dli_Port_Code_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Dli_Port_Code.Properties.PopupControl = pop_Help1;
        }

        private void pop_Dli_Port_Code_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Dli_Port_Code.Text == "") { txt_Dli_Port_Name.Text = ""; return; }

            if (pop_Dli_Port_Code.Text == "ILAND")
            {
                txt_Dli_Port_Name.Properties.ReadOnly = false;
                txt_Dli_Port_Name.Focus();
                return;
            }
            else txt_Dli_Port_Name.Properties.ReadOnly = true;

            dt_POPUP = f_co_sea_port.get_SEA_Port(pop_Dli_Port_Code.Text.Trim());

            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Dli_Port_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Dli_Port_Code.Text = "";
                txt_Dli_Port_Name.Text = "";
                //pop_POD.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_Dli_Port_Code_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ DELIVERY SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_Dli_Port_Code.Text.Trim() != "")
            {
                txt_DESC.Text = pop_Dli_Port_Code.Text.Trim();
            }
        }

        private void txt_Dli_Port_Name_Leave(object sender, EventArgs e)
        {
            //=====
            txt_Vessel.Focus();
        }       

        private void txt_PKG_QTY_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_G_WT_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_Dimension_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void cbo_MBL_No_SelectedIndexChanged(object sender, EventArgs e)
        {
            if(txt_B_REF_No.Text.Trim() != "")
            {
                cbo_HBL_No.Text = "";
                cbo_HBL_No.Properties.Items.Clear();

                SqlDataReader dr_house_list=null;

                dr_house_list = f_om_booking.get_House_Detail(txt_B_REF_No.Text.Trim(), cbo_MBL_No.Text.Trim(), "S");
                if (dr_house_list.HasRows)
                {
                    while (dr_house_list.Read())
                    {
                        if (cbo_HBL_No.Text == "") cbo_HBL_No.Text = dr_house_list["HBL_NO"].ToString().Trim();
                        cbo_HBL_No.Properties.Items.Add(dr_house_list["HBL_NO"].ToString().Trim());
                    }
                }
                dr_house_list.Close();
            }
        }

        private void cmd_Biz_Send_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCust_Name, sSales_Man_Name = "", sURL, sMobile_No = "", sBiz_Talk = "", sBooking_No = "";
            string sShip_Method = "", sShip_Type = "", sPOL = "", sETD = "", sPOD = "", sETA = "", sCNTR_Qty = "", sFCL_LCL = "";
            string sContens = "", sPosition_ID = "", sPosition_Name = "";

            string sHHK_Name = "황해경", sHHK_Mobile = "01057375991";   //== 예외처리

            //=====
            if (txt_B_REF_No.Text.Trim() == "" || txt_Cust_Name.Text.Trim() == "" || pop_FM_Sales.Text.Trim() == "")
                return;

            //=====
            SqlDataReader dr_1;

            //=====                           
            sBooking_No = txt_B_REF_No.Text.Trim(); //===== OMS No

            sCust_Name = txt_Cust_Name.Text.Trim();

            //===== 이미 전송 Check
            dr_1 = f_web_biz_send.get_Web_Biz_Send(sBooking_No);
            if (dr_1.HasRows)
            {
                dr_1.Close();
                return;
            }
            dr_1.Close();

            //=====
            dr_1 = f_co_user.get_USER(pop_FM_Sales.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                sMobile_No = dr_1["MOBILE"].ToString().Trim().Replace("-", "");
                sBiz_Talk = dr_1["BIZ_TALK"].ToString().Trim().Replace("-", "");
                sSales_Man_Name = dr_1["USER_KNAME"].ToString().Trim().Replace("-", "");
            }
            dr_1.Close();

            //=====
            dr_1 = f_om_booking.get_Booking_1(sBooking_No);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                sShip_Method = dr_1["SHIP_METHOD"].ToString().Trim().Replace("-", "");
                switch (sShip_Method)
                {
                    case "S": { sShip_Method = "SEA"; break; }
                    case "A": { sShip_Method = "AIR"; break; }
                    default: { sShip_Method = ""; break; }
                }

                sShip_Type = dr_1["SHIP_TYPE"].ToString().Trim().Replace("-", "");
                switch (sShip_Type)
                {
                    case "O": { sShip_Type = "Outbound"; break; }
                    case "I": { sShip_Type = "Inbound"; break; }
                    default: { sShip_Type = ""; break; }
                }

                sPOL = dr_1["POL_NAME"].ToString().Trim().Replace("-", "");
                sPOD = dr_1["POD_NAME"].ToString().Trim().Replace("-", "");
                
                sETD = dr_1["PORT_1_ETD"].ToString().Trim().Replace("-", "");
                if (sETD != "") sETD = Common.convert_8_DateTime(sETD);

                sETA = dr_1["PORT_1_ETA"].ToString().Trim().Replace("-", "");
                if (sETA != "") sETA = Common.convert_8_DateTime(sETA);

                sCNTR_Qty = dr_1["CNTR_QTY"].ToString().Trim();
                sFCL_LCL = dr_1["FCL_LCL"].ToString().Trim();
            }
            dr_1.Close();

            //== 실제
            sURL = "F*MOLS 바로가기^WL^" +
                   "http://61.33.194.130:8900/";
                   
            ////== Test
            //sURL = "F*MOLS Web^WL^" +
            //       "http://61.33.194.130:8900/" + sURL_Customer + "/QuickView_param.html?formname=Work\\form_SeaInformation.xfdl&gv_Cust_Code=" + pop_CNEE_Code.Text.Trim() +
            //       "&gv_Cust_Name=" + txt_Cust_Name.Text.Trim() + "&gv_Search_Data=" + txt_HBL_No.Text.Trim() + "&gv_Bound=I" +
            //       "^" +
            //       "http://61.33.194.130:8900/" + sURL_Customer + "/QuickView_param.html?formname=Work\\form_SeaInformation.xfdl&gv_Cust_Code=" + pop_CNEE_Code.Text.Trim() +
            //       "&gv_Cust_Name=" + txt_Cust_Name.Text.Trim() + "&gv_Search_Data=" + txt_HBL_No.Text.Trim() + "&gv_Bound=I" +
            //       "|" +
            //       "F*MOLS Mobile^AL^" +
            //       "http://61.33.194.130:8910//mfmols/QuickView_param.html?formname=Frame\\frmKakao.xfdl&gv_Cust_Code=" + pop_CNEE_Code.Text.Trim() +
            //       "&gv_Cust_Name=" + txt_Cust_Name.Text.Trim() + "&gv_Search_Data=" + txt_HBL_No.Text.Trim() + "&gv_Bound=I" +
            //       "^" +
            //       "http://61.33.194.130:8910//mfmols/QuickView_param.html?formname=Frame\\frmKakao.xfdl&gv_Cust_Code=" + pop_CNEE_Code.Text.Trim() +
            //       "&gv_Cust_Name=" + txt_Cust_Name.Text.Trim() + "&gv_Search_Data=" + txt_HBL_No.Text.Trim() + "&gv_Bound=I";

            //=====
            if (sMobile_No != "" && sBiz_Talk == "Y")
            {
                //===== 포맨 영업사원에게 발송하는 부분 (부킹 등록 내용으로 변경)
                //===== 로그인 정보 가져오기
                dr_1 = f_co_user.get_USER(Common.comVarUserID);
                if (dr_1.HasRows)
                {
                    dr_1.Read();                   
                    sSales_Man_Name = dr_1["USER_KNAME"].ToString().Trim().Replace("-", "");
                    sPosition_ID = dr_1["POSITION_ID"].ToString().Trim().Replace("-", "");
                }
                dr_1.Close();

                dr_1 = f_co_position.get_Position_1(sPosition_ID);
                if (dr_1.HasRows)
                {
                    dr_1.Read();
                    sPosition_Name = dr_1["POSITION_NAME"].ToString().Trim().Replace("-", "").Replace(" ", "");
                }
                dr_1.Close();


                sContens = "안녕하세요. \n";
                sContens = sContens + "포맨해운항공(주) / " + sSales_Man_Name + " " + sPosition_Name + "입니다.\n";
                sContens = sContens + "귀사의 부킹을 하기와 같이 접수하였으니 참고 바랍니다.\n";
                sContens = sContens + "문의 사항은 담당자에게 유선 및 이메일로 전달해주세요.\n\n";
                sContens = sContens + " ▶ OMS NO : " + sBooking_No + "\n";
                if (txt_Booking_No.Text.Trim()!="")
                { 
                    sContens = sContens + " ▶ BOOKING NO \n";
                    sContens = sContens + "   ☞ " + txt_Booking_No.Text.Trim() + " \n";
                }
                sContens = sContens + " ▶ SHIPPER : " + txt_Cust_Name.Text.Trim() + " \n";
                sContens = sContens + " ▶ VESSEL : " + txt_Vessel.Text.Trim() + " \n";
                sContens = sContens + " ▶ VOYAGE : " + txt_Voyage.Text.Trim() + " \n";
                sContens = sContens + " ▶ POL : " + txt_POL_Name.Text.Trim() + " \n";
                sContens = sContens + " ▶ ETD : " + dtm_Port_1_ETD.Text.Trim() + " \n";
                sContens = sContens + " ▶ POD : " + txt_POD_Name.Text.Trim() + " \n";
                sContens = sContens + " ▶ ETA : " + dtm_Port_1_ETA.Text.Trim() + " \n";
                sContens = sContens + " ▶ CUT-OFF \n";
                sContens = sContens + "   - DOC : " + dtm_DOCU_C_TM.Text.Trim() + " " + txt_Doc_Close_Time.Text.Trim() + " \n";
                sContens = sContens + "   - CARGO : " + dtm_Cargo_C_TM.Text.Trim() + " " + txt_Cargo_Close_Time.Text.Trim() + " \n";

                dt_POPUP = f_co_shed.get_Full_Shed(pop_Down.Text);
                if (dt_POPUP.Rows.Count > 0)
                    sContens = sContens + " ▶ 반입지 : " + dt_POPUP.Rows[0]["SHED_NAME"].ToString() + "\n";
                else
                    sContens = sContens + " ▶ 반입지 : \n";

                sContens = sContens + " ▶ CARGO TYPE\n";

                if (rad_FCL.Checked == true)
                    sContens = sContens + "   - CONTAINER TYPE : FCL \n";
                else
                    sContens = sContens + "   - CONTAINER TYPE : LCL \n";

                if (txt_PKG_QTY.Text.Trim() != "")
                    sContens = sContens + "   - PKGS : " + txt_PKG_QTY.Text.Trim() + " " + cbo_UNIT.Text.Trim() + "\n";
                if (txt_G_WT.Text.Trim() != "")
                    sContens = sContens + "   - WEIGHT : " + txt_G_WT.Text.Trim() + " KGS \n";
                if (txt_Dimension.Text.Trim() != "")
                    sContens = sContens + "   - CBM : " + txt_Dimension.Text.Trim() + " \n";

                if (txt_CNTR_QTY.Text.Trim() != "" && rad_FCL.Checked == true)
                    sContens = sContens + "   - SIZE : " + txt_CNTR_QTY.Text.Trim() + " \n\n";
                else
                    sContens = sContens + "\n";                

                sResult = f_kakaotalk.save_KaKaoTalk_OMS_SEA_Out_Customer_2(sMobile_No, sContens, "82");

                //sResult = f_kakaotalk.save_KaKaoTalk_OMS_SEA_Out(sSales_Man_Name, sBooking_No, sCust_Name, sMobile_No, sURL, sShip_Method, sShip_Type, sPOL, sETD, sPOD, sETA, sFCL_LCL, sCNTR_Qty);
                Application.DoEvents();

                sResult = f_web_biz_send.save_Web_Biz_Send(sBooking_No, "등록");

                //===== 예외사항 DAE140 (디와이엠솔루션)  TAI001 (대한방직) GWA003 (광동제약) 일 경우 황해경이사 에게 전송
                if ((pop_Cust_ID.Text.Trim() == "DAE140" || pop_Cust_ID.Text.Trim() == "TAI001" || pop_Cust_ID.Text.Trim() == "GWA003") && sSales_Man_Name != sHHK_Name)
                {
                    sResult = f_kakaotalk.save_KaKaoTalk_OMS_SEA_Out_Customer_2(sHHK_Mobile, sContens, "82");
                    
                    //sResult = f_kakaotalk.save_KaKaoTalk_OMS_SEA_Out(sHHK_Name, sBooking_No, sCust_Name, sHHK_Mobile, sURL, sShip_Method, sShip_Type, sPOL, sETD, sPOD, sETA, sFCL_LCL, sCNTR_Qty);
                    Application.DoEvents();
                }
            }
        }

        private void pop_Cust_ID_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                DataTable dt = new DataTable();
                string sResult = "", sCust_ID = "";

                //=====
                if (pop_Cust_ID.Text == "") { txt_Cust_Name.Text = ""; return; }

                //=====
                sCust_ID = pop_Cust_ID.Text.Trim();

                //=====
                cmd_Caution.Visible = false;

                if (pop_Cust_ID.Text == "TEMPSHIP")
                {
                    txt_Cust_Name.Text = "등록전 코드";
                    txt_Cust_Name.Properties.ReadOnly = false;
                    txt_Cust_Name.Focus();

                    txt_PIC_Name.Properties.ReadOnly = false;
                    return;
                }
                else
                {
                    txt_Cust_Name.Properties.ReadOnly = true;

                    txt_PIC_Name.Properties.ReadOnly = false;
                }

                //=====
                dt_POPUP = f_co_customer.get_Customer(sCust_ID);

                if (dt_POPUP.Rows.Count > 0)
                {
                    //=====
                    txt_Cust_Name.Text = dt_POPUP.Rows[0]["CUST_KNAME"].ToString().Trim();

                    //===== UP PLACE NAME 추가
                    txt_Up_Name.Text = txt_Cust_Name.Text.Trim();

                    pop_FM_Sales.Text = dt_POPUP.Rows[0]["SALESMAN"].ToString().Trim();
                    pop_FM_Sales_Leave(null, null);

                    //=====
                    dt = f_co_cust_1.get_CUST_1(sCust_ID);

                    if (dt.Rows.Count > 0)
                    {
                        pop_PIC_ID.Text = dt.Rows[0]["SEQ"].ToString().Trim();
                        txt_PIC_Name.Text = dt.Rows[0]["PIC_NAME"].ToString().Trim();
                        txt_Cust_TEL.Text = dt.Rows[0]["PIC_TEL"].ToString().Trim();
                        txt_Cust_FAX.Text = dt.Rows[0]["PIC_FAX"].ToString().Trim();
                        txt_Cust_EMail.Text = dt.Rows[0]["PIC_MAIL"].ToString().Trim();

                        dt = f_co_cust_3.get_Full_CUST3(sCust_ID, "01");

                        if (dt.Rows.Count > 0)
                        {
                            txt_Place_Seq.Text = "01";
                            txt_Place_TEL.Text = dt.Rows[0]["PIC_TEL"].ToString().Trim();
                            txt_Place_PIC.Text = dt.Rows[0]["PIC_NAME"].ToString().Trim();
                            txt_Place_Addr.Text = dt.Rows[0]["PICKUP_PLACE"].ToString().Trim();
                        }
                        else
                        {
                            if (txt_Place_Seq.Text.Trim() == "") txt_Place_Seq.Text = "";
                            if (txt_Place_TEL.Text.Trim() == "") txt_Place_TEL.Text = "";
                            if (txt_Place_PIC.Text.Trim() == "") txt_Place_PIC.Text = "";
                            if (txt_Place_Addr.Text.Trim() == "") txt_Place_Addr.Text = "";
                        }
                        dt.Dispose();
                    }

                    //===== TRUCK , CLEARANCE, INSURANCE 표시
                    dr_1 = f_co_cust_4.get_CUST_4(sCust_ID);

                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        pop_Truck.Text = dr_1["TRUCK"].ToString().Trim();
                        txt_Truck_Name.Text = dr_1["TRUCK_COMP"].ToString().Trim();

                        pop_Clearance.Text = dr_1["CUSTOMS"].ToString().Trim();
                        txt_Clearance_Name.Text = dr_1["CUSTOMS_COMP"].ToString().Trim();

                        pop_Insurance.Text = dr_1["INSU"].ToString().Trim();
                        txt_Insurance_Name.Text = dr_1["INSU_COMP"].ToString().Trim();
                    }
                    dr_1.Close();

                    // TRUCK PIC 정보 표시
                    dt = f_co_cust_1.get_CUST_1(pop_Truck.Text.Trim());

                    if (dt.Rows.Count > 0)
                    {
                        pop_Truck_PIC_ID.Text = dt.Rows[0]["SEQ"].ToString().Trim();
                        txt_Truck_PIC_Name.Text = dt.Rows[0]["PIC_NAME"].ToString().Trim();
                        txt_Truck_PIC_Email.Text = dt.Rows[0]["PIC_MAIL"].ToString().Trim();
                    }

                    // Caution 표시
                    sResult = f_co_cust_5.get_Cust5(sCust_ID);

                    if (sResult == "Y") cmd_Caution.Visible = true;

                    //pop_PIC_ID.Focus();

                    // JOB PROCESS 표시
                    DialogResult sYesNo = XtraMessageBox.Show("Would you like to New job Process it...?   ", "[ New job Process ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                    {
                        return;
                    }
                    else
                    {
                        display_1_Job_Process_Check(pop_Cust_ID.Text.Trim());
                        cmd_DB_Sync.Visible = false;

                        txt_J_CUST_ID.Text = pop_Cust_ID.Text.Trim();
                        txt_J_CUST_Name.Text = txt_Cust_Name.Text;
                    }

                }
                else
                {
                    XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_Cust_Name.Text = "";
                    txt_Cust_TEL.Text = "";
                    txt_Cust_FAX.Text = "";
                    txt_Cust_EMail.Text = "";

                    txt_Place_Seq.Text = "";
                    txt_Place_TEL.Text = "";
                    txt_Place_PIC.Text = "";
                    txt_Place_Addr.Text = "";
                }
                dt_POPUP.Dispose();
            }
        }

        private void cmd_Img_All_DEL_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCIPL_DIR = "", sCIPL_F_Name = "", sCustoms_DIR = "", sCustoms_F_Name = "", sCustoms2_DIR = "", sCustoms2_F_Name = "";
            string sCIPLOnly_DIR = "", sCIPLOnly_F_Name = "", sCIPLPartner_DIR = "", sCIPLPartner_F_Name = "", sMBLD_DIR = "", sMBLD_F_Name = "", sMBLF_DIR = "", sMBLF_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sCIPL_DIR = dr_1["CIPL_DIR"].ToString().Trim();
                    sCIPL_F_Name = dr_1["CIPL_F_NAME"].ToString().Trim();
                    sCustoms_DIR = dr_1["CUSTOMS_DIR"].ToString().Trim();
                    sCustoms_F_Name = dr_1["CUSTOMS_F_NAME"].ToString().Trim();
                    sCustoms2_DIR = dr_1["CUSTOMS2_DIR"].ToString().Trim();
                    sCustoms2_F_Name = dr_1["CUSTOMS2_F_NAME"].ToString().Trim();

                    sCIPLOnly_DIR = dr_1["CIPLONLY_DIR"].ToString().Trim();
                    sCIPLOnly_F_Name = dr_1["CIPLONLY_F_NAME"].ToString().Trim();
                    sCIPLPartner_DIR = dr_1["CIPLPartner_DIR"].ToString().Trim();
                    sCIPLPartner_F_Name = dr_1["CIPLPartner_F_NAME"].ToString().Trim();
                    sMBLD_DIR = dr_1["MBLD_DIR"].ToString().Trim();
                    sMBLD_F_Name = dr_1["MBLD_F_NAME"].ToString().Trim();
                    sMBLF_DIR = dr_1["MBLF_DIR"].ToString().Trim();
                    sMBLF_F_Name = dr_1["MBLF_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sCIPL_DIR != "" && sCIPL_F_Name != "")
            {
                //=====                
                if (File.Exists(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CP"); Application.DoEvents();

                //=====                
            }

            //=====
            if (sCustoms_DIR != "" && sCustoms_F_Name != "")
            {
                //=====                
                if (File.Exists(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CU"); Application.DoEvents();                
            }

            //=====
            if (sCustoms2_DIR != "" && sCustoms2_F_Name != "")
            {
                //=====                
                if (File.Exists(sDocument_Path + sCustoms2_DIR + @"\" + sCustoms2_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sCustoms2_DIR + @"\" + sCustoms2_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CU2"); Application.DoEvents();
            }

            //=====
            if (sCIPLOnly_DIR != "" && sCIPLOnly_F_Name != "")
            {
                //=====                
                if (File.Exists(sDocument_Path + sCIPLOnly_DIR + @"\" + sCIPLOnly_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sCIPLOnly_DIR + @"\" + sCIPLOnly_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CIPLOnly"); Application.DoEvents();
            }

            //=====
            if (sCIPLPartner_DIR != "" && sCIPLPartner_F_Name != "")
            {
                //=====                
                if (File.Exists(sDocument_Path + sCIPLPartner_DIR + @"\" + sCIPLPartner_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sCIPLPartner_DIR + @"\" + sCIPLPartner_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CIPLPartner"); Application.DoEvents();
            }

            //=====
            if (sMBLD_DIR != "" && sMBLD_F_Name != "")
            {
                //=====                
                if (File.Exists(sDocument_Path + sMBLD_DIR + @"\" + sMBLD_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sMBLD_DIR + @"\" + sMBLD_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "MBLD"); Application.DoEvents();
            }

            //=====
            if (sMBLF_DIR != "" && sMBLF_F_Name != "")
            {
                //=====                
                if (File.Exists(sDocument_Path + sMBLF_DIR + @"\" + sMBLF_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sMBLF_DIR + @"\" + sMBLF_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "MBLF"); Application.DoEvents();
            }    
        }

        //===== Vietnam 직원 카톡 메시지 발송
        private void cmd_vietnam_Biz_Send_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sUser_EName = "", sURL, sMobile_No = "", sBooking_No = "", sUser_ID = "", sContry_Code = "";               
            string sGetDate = "", sGetTime = "";
            string sSR_Date = "";

            DateTime now;
            now = DateTime.Now;
            string sDayofWeek = now.DayOfWeek.ToString().Trim();
            int iHour = now.Hour;

            //===== 토요일, 일요일에는 알림톡을 발송하지 않습니다.
            if (sDayofWeek == "Saturday" || sDayofWeek == "Sunday")
                return;           

            //===== 10시부터 17시까지만 알림톡 수신
            if (iHour < 10 || iHour > 16)
                return;           

            //=====
            if (txt_B_REF_No.Text.Trim() == "")
                return;

            //=====
            SqlDataReader dr_1;

            //=====
            sBooking_No = txt_B_REF_No.Text.Trim();           

            //===== 이미 전송 Check
            dr_1 = f_web_biz_send_vietnam.get_Web_Biz_Send(sBooking_No);
            if (dr_1.HasRows)
            {
                dr_1.Close();
                return;
            }
            dr_1.Close();

            //===== CI/PL 업로드된 건만 발송
            dr_1 = f_om_booking.get_Booking_1(sBooking_No);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                if (dr_1["CIPL_DATE"].ToString().Trim() == "" || dr_1["CIPL_DATE"].ToString().Trim() == null)
                {
                    dr_1.Close();
                    return;
                }
                else
                {                 
                    sSR_Date = Common.convert_Full_DateTime(dr_1["CIPL_DATE"].ToString().Trim());
                }
            }
            dr_1.Close();            

            //===== Backup Office 국내 직원에게 알림톡 발송            
            dr_1 = f_co_user.Get_USER_Sales("61");                        
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    sGetDate = Common.GetSystemDate_2().Substring(0, 4) + "-" + Common.GetSystemDate_2().Substring(4, 2) + "-" + Common.GetSystemDate_2().Substring(6, 2);
                    sGetTime = Common.GetSystemDate_2().Substring(8, 2) + ":" + Common.GetSystemDate_2().Substring(10, 2) + ":" + Common.GetSystemDate_2().Substring(12, 2);
                    sUser_ID = dr_1["USER_ID"].ToString().Trim();
                    sMobile_No = dr_1["MOBILE"].ToString().Trim().Replace("-", "");
                    sUser_EName = dr_1["USER_ENAME"].ToString().Trim().Replace("-", "");
                    //== 실제
                    sURL = "F*MOLS 바로가기^WL^" +
                           "http://61.33.194.130:8900/";
                    //=====
                    if (sMobile_No != "")
                    {
                        
                        sContry_Code = "82";
                        sResult = f_kakaotalk.save_KaKaoTalk_OMS_vietnam(sUser_EName, sBooking_No, sMobile_No, sURL, "SEA Outbound", sGetDate, sGetTime, sContry_Code, sSR_Date);
                        Application.DoEvents();                        
                    }
                }
                sResult = f_web_biz_send_vietnam.save_Web_Biz_Send(sBooking_No, "등록");

            }
            dr_1.Close();
                                
        }

        private void cmd_Katalk_Send_Click(object sender, EventArgs e)
        {
            string sResult = "", sMobile_No = "", sMobile_No_Customer = "", sContens = "", sSend_Check = "", sBooking_No = "", sBiz_Talk = "", sSales_Man_Name = "", sPosition_ID = "", sPosition_Name = "";
            string sBiztalk_Single = "N", sCountry_Customer = "82";

            SqlDataReader dr_CUST1;
            
           
            sBooking_No = txt_B_REF_No.Text.Trim(); //===== OMS No            

            if (txt_B_REF_No.Text.Trim() == "")
            {
                XtraMessageBox.Show("Booking number is required.... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            //===== 이미 전송되었는지 Check
            dr_1 = f_web_biz_send_customer.get_Web_Biz_Send_Customer(sBooking_No);
            if (dr_1.HasRows)
            {
                dr_1.Close();
                //XtraMessageBox.Show("You have already been sent..... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return; //==== 이미 발송된 건은 처리하지 않음
            }
            dr_1.Close();

            //DialogResult sYesNo = XtraMessageBox.Show("부킹 정보 알림톡을 고객에게 전송하시겠습니까?   ", "[ Send ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            //if (sYesNo.ToString() == "Cancel")
            //    return;                                  

            if (pop_Cust_ID.Text.Trim() != "")
            {
                //===== 로그인 정보 가져오기
                dr_1 = f_co_user.get_USER(Common.comVarUserID);
                if (dr_1.HasRows)
                {
                    dr_1.Read();
                    sMobile_No = dr_1["MOBILE"].ToString().Trim().Replace("-", "");
                    sBiz_Talk = dr_1["BIZ_TALK"].ToString().Trim().Replace("-", "");
                    sSales_Man_Name = dr_1["USER_KNAME"].ToString().Trim().Replace("-", "");
                    sPosition_ID = dr_1["POSITION_ID"].ToString().Trim().Replace("-", "");
                }
                dr_1.Close();

                dr_1 = f_co_position.get_Position_1(sPosition_ID);
                if (dr_1.HasRows)
                {
                    dr_1.Read();
                    sPosition_Name = dr_1["POSITION_NAME"].ToString().Trim().Replace("-", "").Replace(" ", "");
                }
                dr_1.Close();

                //===== 알림톡 Single 여부 체크 & 알림톡 사용안함 체크
                dr_CUST1 = f_co_customer.get_Customer_1(pop_Cust_ID.Text.Trim());
                if (dr_CUST1.HasRows)
                {
                    dr_CUST1.Read();
                    sBiztalk_Single = dr_CUST1["BIZTALK_SINGLE"].ToString().Trim();

                    if (dr_CUST1["BIZTALK_NOTUSED"].ToString().Trim() == "Y")
                    {
                        dr_CUST1.Close();
                        return;
                    }
                }
                dr_CUST1.Close();



                //===== 고객에게 발송
                if (sBiztalk_Single=="Y")
                    dr_CUST1 = f_co_cust_1.get_CUST1_DR(pop_Cust_ID.Text.Trim(), pop_PIC_ID.Text.Trim());
                else
                    dr_CUST1 = f_co_cust_1.get_CUST1_DR(pop_Cust_ID.Text.Trim());
                if (dr_CUST1.HasRows)
                {
                    while (dr_CUST1.Read())
                    {
                        //===== Sea Outbound = Y && 알림톡 = Y && Cell Phone 존재
                        if (dr_CUST1["P_SO"].ToString().Trim() == "Y" && dr_CUST1["P_KATALK"].ToString().Trim() == "Y" && dr_CUST1["PIC_CELL_PHONE"].ToString().Trim() != "")
                        {
                            sSend_Check = "Y"; //===== 고객에게 발송

                            sMobile_No_Customer = dr_CUST1["PIC_CELL_PHONE"].ToString().Trim().Replace("-", "").Replace(" ", "");
                            if (dr_CUST1["PIC_COUNTRY"].ToString().Trim() != "")
                                sCountry_Customer = dr_CUST1["PIC_COUNTRY"].ToString().Trim();
                            else
                                sCountry_Customer = "82";

                            sContens = "안녕하세요. \n";
                            sContens = sContens + "포맨해운항공(주) / " + sSales_Man_Name + " " + sPosition_Name + "입니다.\n";
                            sContens = sContens + "귀사의 부킹을 하기와 같이 접수하였으니 참고 바랍니다.\n";
                            sContens = sContens + "문의 사항은 담당자에게 유선 및 이메일로 전달해주세요.\n\n";
                            sContens = sContens + " ▶ OMS NO : " + sBooking_No + "\n";
                            if (txt_Booking_No.Text.Trim() != "")
                            {
                                sContens = sContens + " ▶ BOOKING NO \n";
                                sContens = sContens + "   ☞ " + txt_Booking_No.Text.Trim() + " \n";
                            }
                            sContens = sContens + " ▶ SHIPPER : " + txt_Cust_Name.Text.Trim() + " \n";
                            sContens = sContens + " ▶ VESSEL : " + txt_Vessel.Text.Trim() + " \n";
                            sContens = sContens + " ▶ VOYAGE : " + txt_Voyage.Text.Trim() + " \n";
                            sContens = sContens + " ▶ POL : " + txt_POL_Name.Text.Trim() + " \n";
                            sContens = sContens + " ▶ ETD : " + dtm_Port_1_ETD.Text.Trim() + " \n";
                            sContens = sContens + " ▶ POD : " + txt_POD_Name.Text.Trim() + " \n";
                            sContens = sContens + " ▶ ETA : " + dtm_Port_1_ETA.Text.Trim() + " \n";
                            sContens = sContens + " ▶ CUT-OFF \n";
                            sContens = sContens + "   - DOC : " + dtm_DOCU_C_TM.Text.Trim() + " " + txt_Doc_Close_Time.Text.Trim() + " \n";
                            sContens = sContens + "   - CARGO : " + dtm_Cargo_C_TM.Text.Trim() + " " + txt_Cargo_Close_Time.Text.Trim() + " \n";

                            dt_POPUP = f_co_shed.get_Full_Shed(pop_Down.Text);
                            if (dt_POPUP.Rows.Count > 0)
                                sContens = sContens + " ▶ 반입지 : " + dt_POPUP.Rows[0]["SHED_NAME"].ToString() + "\n";
                            else
                                sContens = sContens + " ▶ 반입지 : \n";

                            sContens = sContens + " ▶ CARGO TYPE\n";

                            if (rad_FCL.Checked == true)
                                sContens = sContens + "   - CONTAINER TYPE : FCL \n";
                            else
                                sContens = sContens + "   - CONTAINER TYPE : LCL \n";

                            if (txt_PKG_QTY.Text.Trim() != "")
                                sContens = sContens + "   - PKGS : " + txt_PKG_QTY.Text.Trim() + " " + cbo_UNIT.Text.Trim() + "\n";
                            if (txt_G_WT.Text.Trim() != "")
                                sContens = sContens + "   - WEIGHT : " + txt_G_WT.Text.Trim() + " KGS \n";
                            if (txt_Dimension.Text.Trim() != "")
                                sContens = sContens + "   - CBM : " + txt_Dimension.Text.Trim() + " \n";

                            if (txt_CNTR_QTY.Text.Trim() != "" && rad_FCL.Checked == true)
                                sContens = sContens + "   - SIZE : " + txt_CNTR_QTY.Text.Trim() + " \n\n";
                            else
                                sContens = sContens + "\n";

                            sResult = f_kakaotalk.save_KaKaoTalk_OMS_SEA_Out_Customer_2(sMobile_No_Customer, sContens, sCountry_Customer);

                            Application.DoEvents();

                        }
                    }
                }
                dr_CUST1.Close();


                if (sBiz_Talk == "Y" && sMobile_No != "" && sSend_Check == "Y")
                {
                    //===== 업무 담당자에게 발송 (업무 담당자는 모두 한국인이라 가정 country code = 82 )          
                    sResult = f_kakaotalk.save_KaKaoTalk_OMS_SEA_Out_Customer_2(sMobile_No, sContens, "82");
                    Application.DoEvents();
                }
               
            }
           

            if (sSend_Check=="Y")
            {
                sResult = f_web_biz_send_customer.save_Web_Biz_Send_Customer(sBooking_No, "등록");
                XtraMessageBox.Show("알림톡이 고객에게 발송되었습니다...!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else 
            {
                XtraMessageBox.Show("알림톡 발송 가능한 고객이 설정되지 않았습니다... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
                        
        }        

        private void txt_Truck_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Truck_Title.Text.Trim())
                {                    
                    case "[ TRUCKER PIC CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", "", txt_Truck_DESC.Text.Trim(), "TWO"); break; }                   
                    default: { break; }
                }
            }

            if (e.KeyCode == Keys.Down)
            {
                grd_Help2_View.Focus();
            }
        }

        private void grd_Help2_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sCode = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_Help2_View.FocusedRowHandle;
            if (rowHandle >= 0)
                sCode = grd_Help2_View.GetRowCellValue(rowHandle, col_CODE2).ToString().Trim();

            //=====
            switch (lbl_Truck_Title.Text.Trim())
            {
                case "[ TRUCKER PIC CODE ]": { pop_Truck_PIC_ID.Text = sCode; break; }               
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void grd_Help2_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help2_DoubleClick(null, null);
        }

        private void simpleButton1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.ClosePopup();
            pop_Truck.ClosePopup();
            pop_Truck_PIC_ID.ClosePopup();
            pop_Clearance.ClosePopup();
            pop_Insurance.ClosePopup();

            pop_POL.ClosePopup();
            pop_POD.ClosePopup();
            pop_Carr.ClosePopup();
            pop_CoLoad.ClosePopup();
            pop_POD_Agent.ClosePopup();
            pop_Dli_Port_Code.ClosePopup();

            pop_Item.ClosePopup();
            pop_FM_Sales.ClosePopup();
            pop_FM_OP.ClosePopup();
            pop_FM_CS.ClosePopup();
            pop_UP.ClosePopup();

            pop_Down.ClosePopup();
            pop_PIC_ID.ClosePopup();
            pop_Cnee.ClosePopup();
            pop_Customs_Office.ClosePopup();

            //=====
            dt_POPUP.Dispose();
        }

        private void cmd_Truck_Order_Click(object sender, EventArgs e)
        {
            string sqlText = "", sContens = "", sETA = "", sATA = "", sResult = "", sSubject = "";
            string sStart_Area = "", sEnd_Area = "";

            //===== Truck Order Web Site ID 발급 업체
            if (pop_Truck.Text != "HAN708" && pop_Truck.Text != "SAM309" && pop_Truck.Text != "YSLO01" && pop_Truck.Text != "DHCO01" && pop_Truck.Text != "DUG001" 
                && pop_Truck.Text != "HILO01" && pop_Truck.Text != "SOZL01" && pop_Truck.Text != "SOZL02"
                && pop_Truck.Text != "SUGL04" && pop_Truck.Text != "WOGL02" && pop_Truck.Text != "MRCO01"
                )
            {
                XtraMessageBox.Show("한트럭, 삼익물류, 와이에스엘로지텍, 디에이치엘컨시스, 덕원종합물류, 하이로지스틱스, \n성지지엘에스, 우주글로벌, 물류시대  \n 업체만 [Truck Order]를 통해 오더전송이 가능합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //===== 트럭업체로 픽업 요청 메일 발송
            dr_1 = f_co_cust_1.get_CUST1_Truck_Order(pop_Truck.Text.Trim());
            if (!dr_1.HasRows)
            {
                if (txt_Truck_PIC_Email.Text == "")
                {
                    dr_1.Close();
                    XtraMessageBox.Show("Trucker e*Mail이 존재하지 않습니다.   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            dr_1.Close();

            if (dtm_Pickup_TM.Text.Replace("-", "").Replace("_", "").Replace(" ", "") == "")
            {
                XtraMessageBox.Show("픽업 요청일이 없습니다.   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }


            //===== Booking Data 저장
            Save_Before_TruckOrder();


            DialogResult sYesNo = XtraMessageBox.Show("트럭업체로 픽업 요청 메일을 발송할까요 ?   ", "[ Send ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            sSubject = "[" + txt_B_REF_No.Text.Trim() + " / 포맨, " + txt_Truck_Name.Text.Trim() + "] " + dtm_Pickup_TM.Text + " 픽업 / ";
            
            if (txt_Place_Addr.Text.Trim() != "")
            {
                sStart_Area = txt_Place_Addr.Text.Substring(0, txt_Place_Addr.Text.IndexOf(" ") - 1);
            }
            else
            {
                sStart_Area = pop_UP.Text.Trim();
            }

            if (txt_Bring_Addr.Text.Trim() != "")
            {
                sEnd_Area = txt_Bring_Addr.Text.Substring(0, txt_Bring_Addr.Text.IndexOf(" ") - 1);
            }
            else
            {
                sEnd_Area = pop_Down.Text.Trim();
            }

            sSubject = sSubject + sStart_Area + " - " + sEnd_Area + " 배차 / ";

            if (rad_FCL.Checked == true)
                sSubject = sSubject + "FCL / ";
            else
                sSubject = sSubject + "LCL / ";

            sSubject = sSubject + txt_Cust_Name.Text.Trim() + " / ";

            sSubject = sSubject + "POD : " + txt_POD_Name.Text.Trim() + " / ";

            sSubject = sSubject + "ETD : " + dtm_Port_1_ETD.Text.Trim();


                //=====
                sContens = "<font size=2 face=Tahoma>";
            sContens = sContens + " 안녕하십니까? <br/> 포맨해운항공 " + txt_FM_CS_Name.Text + "입니다. <br/><br/>";
            sContens = sContens + " 아래 픽업 요청 정보를 확인해주세요. <br/><br/>";

            

            sContens = sContens + " ▶ 픽업 요청일 : " + dtm_Pickup_TM.Text + " " + txt_Pickup_Time.Text + "<br/><br/>";

            sContens = sContens + " ▶ 픽업지 정보 <br/>";
            sContens = sContens + "  - 업체명 : " + txt_Up_Name.Text + "<br/>";
            sContens = sContens + "  - 주소 : " + txt_Place_Addr.Text + "<br/>";
            sContens = sContens + "  - 담당자명 : " + txt_Place_PIC.Text + "<br/>";
            sContens = sContens + "  - 담당자 연락처 : " + txt_Place_TEL.Text + "<br/><br/>";

            sContens = sContens + " ▶ 하차지 정보 <br/>";
            sContens = sContens + "  - 업체명 : " + txt_Down_Name.Text + "<br/>";
            sContens = sContens + "  - 주소 : " + txt_Bring_Addr.Text + "<br/>";
            sContens = sContens + "  - 담당자명 : " + txt_Bring_PIC.Text + "<br/>";
            sContens = sContens + "  - 담당자 연락처 : " + txt_Bring_TEL.Text + "<br/><br/>";

            sContens = sContens + " ▶ 화물 정보 <br/>";
            sContens = sContens + "  - 화주명 : " + txt_Cust_Name.Text + "<br/>";
            sContens = sContens + "  - 선사 : " + txt_Carr_Name.Text + "<br/>";
            sContens = sContens + "  - 부킹넘버 : " + txt_Booking_No.Text.Trim() + "<br/>";
            sContens = sContens + "  - POL/POD : " + txt_POL_Name.Text.Trim() + " / " + txt_POD_Name.Text.Trim() + "<br/>";
            sContens = sContens + "  - Vessel/Voyage : " + txt_Vessel.Text.Trim() + " / " + txt_Voyage.Text.Trim() + "<br/>";           
            sContens = sContens + "  - ETD : " + dtm_Port_1_ETD.Text.Trim() + "<br/>";
            if (rad_FCL.Checked == true)
                sContens = sContens + "  - 규격/수량 : " + txt_CNTR_QTY.Text + "<br/>";
            else
                sContens = sContens + "  - 규격/수량 : " + txt_PKG_QTY.Text + " " + cbo_UNIT.Text + "<br/>";
            sContens = sContens + "  - 중량 : " + txt_G_WT.Text + " KGS<br/>";
            sContens = sContens + "  - Remark <br/>";
            sContens = sContens + " " + mom_Remark.Text.Replace("\r\n", "<br/> ");

           


            sContens = sContens + "<br/><br/>" + " 운송 정보는 Truck 운송 정보 등록 사이트에 등록해주세요.";
            sContens = sContens + "<br/> Truck 운송 정보 등록 사이트 URL : <a href='http://fmols.co.kr/truck' target='_blank'>http://fmols.co.kr/truck</a>";
            sContens = sContens + "<br/><br/>감사합니다. ";
            sContens = sContens + "</font>";

            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();
            
           
            //===== Customer Management에 Truck 업체 오더 메일이 선택되어 있다면 해당 정보를 사용하고 아닌 경우 설정되어 있는 메일 주소로 발송
            dr_1 = f_co_cust_1.get_CUST1_Truck_Order(pop_Truck.Text.Trim());
            if (dr_1.HasRows)
            {
                //===== Customer Management 에 트럭 오더 정보가 등록되어 있는경우 다중 발송 진행
                while(dr_1.Read())
                {
                    if(dr_1["pic_mail"].ToString().Trim()!="")
                        sResult = Mail_Send_Truck_Order(dr_1["pic_mail"].ToString().Trim(), sContens, sSubject, txt_B_REF_No.Text);
                }               
            }
            else
            {
                //===== 기재되어 있는 메일 주소로 1명 발송
                sResult = Mail_Send_Truck_Order(txt_Truck_PIC_Email.Text, sContens, sSubject, txt_B_REF_No.Text);
            }
            dr_1.Close();

            //===== 담당자에게 발송 (확인 메일)
            //if (Common.comVarUserEMail != "")
            //    sResult = Mail_Send_Truck_Order(Common.comVarUserEMail, sContens, sSubject, txt_B_REF_No.Text);



            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();
           
            if (sResult=="OK")
            {           
                XtraMessageBox.Show("메일 발송 완료 !!!   ", "[ Send ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                cmd_Search_Click(null, null);                
            }
            else
            {
                XtraMessageBox.Show("메일 발송 실패 !!!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            
        }

        public static string Mail_Send_Truck_Order(string sMailAddress, string sOutlook_Body, string sSubject, string sB_REF_No)
        {
            string sResult, sFromName;
            MailMessage mail = new MailMessage();
           
            if (Common.comVarUser_E_Name != "")
                sFromName = Common.comVarUser_E_Name;
            else
                sFromName = "FORMAN SYSTEM";

            //===== 메일 송신자
            if (Common.comVarUserEMail != "")
                mail.From = new MailAddress(Common.comVarUserEMail, sFromName, System.Text.Encoding.UTF8);
            else
                mail.From = new MailAddress("FORMAN_SYSTEM@iforman.co.kr", sFromName, System.Text.Encoding.UTF8);

            //===== 메일 수신자
            mail.To.Add(sMailAddress);
            if (Common.comVarUserEMail != "")
                mail.CC.Add(Common.comVarUserEMail);

            //===== 메일 제목
            mail.Subject = sSubject;

            mail.IsBodyHtml = true;

            mail.Body = sOutlook_Body;

            mail.BodyEncoding = System.Text.Encoding.UTF8;
            mail.SubjectEncoding = System.Text.Encoding.UTF8;

            //====[2020.10.26 메일플러그 측에서 설정 확인한 내용] - 로그인 정보 없이 전송
            SmtpClient SmtpServer = new SmtpClient("MA35.mailplug.co.kr", 25);
            SmtpServer.DeliveryMethod = SmtpDeliveryMethod.Network;
            //SmtpServer.Credentials = new System.Net.NetworkCredential("FORMAN_SYSTEM@iforman.co.kr", "!FORMAN_SYS");

            try
            {
                //=====
                SmtpServer.Send(mail);

                //===== 픽업 오더 발송 날짜 저장
                sResult = f_om_booking.update_Truck_Order_Date(sB_REF_No.Trim());

                return "OK";
            }
            catch (SmtpException)
            {
                //=====                                
                return "ERROR";
            }
            finally
            {
                mail.Dispose();
            }

        }

        //===== 이미지 열기
        private void view_Image(string sFlag, string sArg_No)
        {
            //=====
            string sCIPL_DOC_Dir = "", sCIPL_DOC_Name = "";
            string sCustoms_DOC_Dir = "", sCustoms_DOC_Name = "";
            string sCustoms2_DOC_Dir = "", sCustoms2_DOC_Name = "";

            string sCIPLOnly_DOC_Dir = "", sCIPLOnly_DOC_Name = "";
            string sCIPLPartner_DOC_Dir = "", sCIPLPartner_DOC_Name = "";
            string sMBLD_DOC_Dir = "", sMBLD_DOC_Name = "";
            string sMBLF_DOC_Dir = "", sMBLF_DOC_Name = "";


            string sDocument_Dir = "";


            //===== 웹으로 가져오기   
            //string sDocument_Web_Path = @"http://203.242.219.180:8100/document/";

            //=====
            SqlDataReader dr_1 = null;
            dr_1 = f_om_booking.get_Booking_1(sArg_No);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                sCIPL_DOC_Dir = dr_1["cipl_dir"].ToString();
                sCIPL_DOC_Name = dr_1["cipl_f_name"].ToString();
                sCustoms_DOC_Dir = dr_1["customs_dir"].ToString();
                sCustoms_DOC_Name = dr_1["customs_f_name"].ToString();
                sCustoms2_DOC_Dir = dr_1["customs2_dir"].ToString();
                sCustoms2_DOC_Name = dr_1["customs2_f_name"].ToString();

                sCIPLOnly_DOC_Dir = dr_1["ciplonly_dir"].ToString();
                sCIPLOnly_DOC_Name = dr_1["ciplonly_f_name"].ToString();
                sCIPLPartner_DOC_Dir = dr_1["ciplpartner_dir"].ToString();
                sCIPLPartner_DOC_Name = dr_1["ciplpartner_f_name"].ToString();
                sMBLD_DOC_Dir = dr_1["mbld_dir"].ToString();
                sMBLD_DOC_Name = dr_1["mbld_f_name"].ToString();
                sMBLF_DOC_Dir = dr_1["mblf_dir"].ToString();
                sMBLF_DOC_Name = dr_1["mblf_f_name"].ToString();
            }
            dr_1.Close();

            //===== Document View 화면 Call

            if (sFlag == "S/R")
            {
                //===== 네트워크 접속으로 가져오기
                sDocument_Dir = sDocument_Path + sCIPL_DOC_Dir + @"\";
                if (File.Exists(sDocument_Dir + sCIPL_DOC_Name) == true)
                {
                    //=====
                    System.Diagnostics.Process.Start(sDocument_Dir + sCIPL_DOC_Name);
                }

                //===== 웹으로 가져오기                
                //sDocument_Dir = sDocument_Web_Path + sCIPL_DOC_Dir + @"/";
                //System.Diagnostics.Process.Start(sDocument_Dir + sCIPL_DOC_Name);
            }
            else if (sFlag == "CUSTOMS")
            {
                //===== 네트워크 접속으로 가져오기
                sDocument_Dir = sDocument_Path + sCustoms_DOC_Dir + @"\";
                if (File.Exists(sDocument_Dir + sCustoms_DOC_Name) == true)
                {
                    //=====
                    System.Diagnostics.Process.Start(sDocument_Dir + sCustoms_DOC_Name);
                }
                //===== 웹으로 가져오기                
                //sDocument_Dir = sDocument_Web_Path + sCustoms_DOC_Dir + @"/";
                //System.Diagnostics.Process.Start(sDocument_Dir + sCustoms_DOC_Name);
            }
            else if (sFlag == "CUSTOMS2")
            {
                //===== 네트워크 접속으로 가져오기
                sDocument_Dir = sDocument_Path + sCustoms2_DOC_Dir + @"\";
                if (File.Exists(sDocument_Dir + sCustoms2_DOC_Name) == true)
                {
                    //=====
                    System.Diagnostics.Process.Start(sDocument_Dir + sCustoms2_DOC_Name);
                }
                //===== 웹으로 가져오기                
                //sDocument_Dir = sDocument_Web_Path + sCustoms_DOC_Dir + @"/";
                //System.Diagnostics.Process.Start(sDocument_Dir + sCustoms_DOC_Name);
            }

            if (sFlag == "CI/PL")
            {
                //===== 네트워크 접속으로 가져오기
                sDocument_Dir = sDocument_Path + sCIPLOnly_DOC_Dir + @"\";
                if (File.Exists(sDocument_Dir + sCIPLOnly_DOC_Name) == true)
                {
                    //=====
                    System.Diagnostics.Process.Start(sDocument_Dir + sCIPLOnly_DOC_Name);
                }                
            }

            if (sFlag == "CIPLPartner")
            {
                //===== 네트워크 접속으로 가져오기
                sDocument_Dir = sDocument_Path + sCIPLPartner_DOC_Dir + @"\";
                if (File.Exists(sDocument_Dir + sCIPLPartner_DOC_Name) == true)
                {
                    //=====
                    System.Diagnostics.Process.Start(sDocument_Dir + sCIPLPartner_DOC_Name);
                }
            }

            if (sFlag == "MBLD")
            {
                //===== 네트워크 접속으로 가져오기
                sDocument_Dir = sDocument_Path + sMBLD_DOC_Dir + @"\";
                if (File.Exists(sDocument_Dir + sMBLD_DOC_Name) == true)
                {
                    //=====
                    System.Diagnostics.Process.Start(sDocument_Dir + sMBLD_DOC_Name);
                }
            }

            if (sFlag == "MBLF")
            {
                //===== 네트워크 접속으로 가져오기
                sDocument_Dir = sDocument_Path + sMBLF_DOC_Dir + @"\";
                if (File.Exists(sDocument_Dir + sMBLF_DOC_Name) == true)
                {
                    //=====
                    System.Diagnostics.Process.Start(sDocument_Dir + sMBLF_DOC_Name);
                }
            }
                       
        }

        private void txt_Customs2_File_DoubleClick(object sender, EventArgs e)
        {
            if (txt_Customs2_File.Text.Trim() != "" && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("CUSTOMS2", txt_B_REF_No.Text.Trim());
            }
        }


        private void cmd_Folder_Dialog_Click(object sender, EventArgs e)
        {
            txtPath.Text = OpenFolderDialog(txtPath.Text);   
        }

        //===== 폴더 선택 다이얼로그
        private string OpenFolderDialog(string defaultPath)
        {
            //===== NuGet 패키지 관리자에 패키지 추가 (폴더 선택 다이얼로그)
            //      WindowsAPICodePack-Core
            //      WindowsAPICodePack-Shell

            CommonOpenFileDialog dialog = new CommonOpenFileDialog();
            dialog.IsFolderPicker = true;

            if (dialog.ShowDialog() == CommonFileDialogResult.Ok)
            {
                return dialog.FileName;
            }

            return defaultPath;
        }

        private void cmd_Apply_Click(object sender, EventArgs e)
        {
            string sResult;

            //===== 파일 위치 정보 초기화
            listView1.Items.Clear();
            treeView1.Nodes.Clear();
            
            //===== 파일 위치 정보 가져오기
            if (txtPath.Text != "")
                ListDirectory(treeView1, txtPath.Text);

            if (txtPath2.Text != "")
                ListDirectory(treeView1, txtPath2.Text);

            if (txtPath3.Text != "")
                ListDirectory(treeView1, txtPath3.Text);

            //===== 정상적인 폴더라면 User Table 에 저장 합니다.
            if (txtPath.Text != "")
            {
                var rootDirectoryInfo = new DirectoryInfo(txtPath.Text);
                if (rootDirectoryInfo.Exists == true)
                {
                    sResult = f_co_user.update_User_OMS_Url1(Common.comVarUserID, txtPath.Text);
                }
            }

            if (txtPath2.Text != "")
            {
                var rootDirectoryInfo2 = new DirectoryInfo(txtPath2.Text);
                if (rootDirectoryInfo2.Exists == true)
                {
                    sResult = f_co_user.update_User_OMS_Url2(Common.comVarUserID, txtPath2.Text);
                }
            }

            if (txtPath3.Text != "")
            {
                var rootDirectoryInfo3 = new DirectoryInfo(txtPath3.Text);
                if (rootDirectoryInfo3.Exists == true)
                {
                    sResult = f_co_user.update_User_OMS_Url3(Common.comVarUserID, txtPath3.Text);
                }
            }                        

        }

        private void cmd_Folder_Dialog2_Click(object sender, EventArgs e)
        {
            txtPath2.Text = OpenFolderDialog(txtPath2.Text);
        }

        private void cmd_Folder_Dialog3_Click(object sender, EventArgs e)
        {
            txtPath3.Text = OpenFolderDialog(txtPath3.Text);
        }

        private void ListDirectory(TreeView treeView, string path)
        {
            int iForlder_Root_Index;
            string sFolder_Name;

            var rootDirectoryInfo = new DirectoryInfo(path);

            //===== 폴더 선택 여부 체크
            iForlder_Root_Index = txtPath.Text.LastIndexOf(@"\");
            sFolder_Name = txtPath.Text.Substring(iForlder_Root_Index + 1);
            if (sFolder_Name != "")
            {
                if (rootDirectoryInfo.Exists == true)
                {
                    treeView.Nodes.Add(CreateDirectoryNode(rootDirectoryInfo));                    
                }
                else
                {
                    XtraMessageBox.Show("폴더가 존재하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                }
            }
            else
            {
                XtraMessageBox.Show("폴더를 선택해야 합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }

        }

        private static TreeNode CreateDirectoryNode(DirectoryInfo directoryInfo)
        {
            var directoryNode = new TreeNode(directoryInfo.Name);
            foreach (var directory in directoryInfo.GetDirectories())
                directoryNode.Nodes.Add(CreateDirectoryNode(directory));
            //foreach (var file in directoryInfo.GetFiles())
            //    directoryNode.Nodes.Add(new TreeNode(file.Name));
            return directoryNode;
        }

        private void listView1_ItemDrag(object sender, ItemDragEventArgs e)
        {
            Server_listView_CIPLOnly.SelectedItems.Clear();
            Server_listView_CIPLPartner.SelectedItems.Clear();
            Server_listView_MBLD.SelectedItems.Clear();
            Server_listView_MBLF.SelectedItems.Clear();
            Server_listView_SR.SelectedItems.Clear();
            Server_listView_Customs.SelectedItems.Clear();
            Server_listView_Customs2.SelectedItems.Clear();
            DoDragDrop(e.Item, DragDropEffects.Copy);
        }

        private void treeView1_AfterSelect(object sender, TreeViewEventArgs e)
        {
            //=====
            TreeNode current = e.Node;
            string path = current.FullPath;
            string sFolder_Root = "";
            int iForlder_Root_Index;
            string sPath_Num = "1";

            try
            {
                listView1.Items.Clear();

                //===== 디렉토리 목록 표시
                //string[] directories = Directory.GetDirectories(@"D:\" + path);
                //foreach (string directory in directories)
                //{
                //    DirectoryInfo info = new DirectoryInfo(directory);
                //    listView1.Items.Add(info.Name, 4);
                //}

                //===== 파일 목록 표시 (루트 구분)                             
                // 5개 레벨까지 폴더 위치 구분
                if (treeView1.SelectedNode.Level.ToString() == "0")
                    sPath_Num = treeView1.SelectedNode.Index.ToString();
                else if (treeView1.SelectedNode.Level.ToString() == "1")
                    sPath_Num = treeView1.SelectedNode.Parent.Index.ToString();
                else if (treeView1.SelectedNode.Level.ToString() == "2")
                    sPath_Num = treeView1.SelectedNode.Parent.Parent.Index.ToString();
                else if (treeView1.SelectedNode.Level.ToString() == "3")
                    sPath_Num = treeView1.SelectedNode.Parent.Parent.Parent.Index.ToString();
                else if (treeView1.SelectedNode.Level.ToString() == "4")
                    sPath_Num = treeView1.SelectedNode.Parent.Parent.Parent.Parent.Index.ToString();
                else if (treeView1.SelectedNode.Level.ToString() == "5")
                    sPath_Num = treeView1.SelectedNode.Parent.Parent.Parent.Parent.Parent.Index.ToString();

                //===== 3가지 폴더 위치 분류
                if (sPath_Num == "0")
                {
                    iForlder_Root_Index = txtPath.Text.LastIndexOf(@"\");
                    sFolder_Root = txtPath.Text.Substring(0, iForlder_Root_Index + 1);
                }
                else if (sPath_Num == "1")
                {
                    iForlder_Root_Index = txtPath2.Text.LastIndexOf(@"\");
                    sFolder_Root = txtPath2.Text.Substring(0, iForlder_Root_Index + 1);
                }
                else if (sPath_Num == "2")
                {
                    iForlder_Root_Index = txtPath3.Text.LastIndexOf(@"\");
                    sFolder_Root = txtPath3.Text.Substring(0, iForlder_Root_Index + 1);
                }


                //===== 실제 저장된 위치
                txt_Temp_Address.Text = sFolder_Root + path;

                string[] files = Directory.GetFiles(sFolder_Root + path);

                foreach (string file in files)
                {
                    FileInfo info = new FileInfo(file);
                    string sFile_Ext = info.Extension.ToString();

                    if (!info.Attributes.HasFlag(FileAttributes.Hidden))
                    {
                        switch (sFile_Ext)
                        {
                            case ".pdf":
                                {
                                    ListViewItem item = new ListViewItem(info.Name);
                                    item.SubItems.Add(info.LastWriteTime.ToString());
                                    item.SubItems.Add(info.Extension.ToString().Substring(1));
                                    if (info.Length > 1024 * 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}GB", info.Length / 1024 / 1024 / 1024));
                                    else if (info.Length > 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}MB", info.Length / 1024 / 1024));
                                    else if (info.Length > 1024)
                                        item.SubItems.Add(String.Format("{0}KB", info.Length / 1024));
                                    else
                                        item.SubItems.Add(String.Format("{0}KB", 1));
                                    item.ImageIndex = 0;
                                    listView1.Items.Add(item);
                                    break;
                                }
                            case ".PDF":
                                {
                                    ListViewItem item = new ListViewItem(info.Name);
                                    item.SubItems.Add(info.LastWriteTime.ToString());
                                    item.SubItems.Add(info.Extension.ToString().Substring(1));
                                    if (info.Length > 1024 * 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}GB", info.Length / 1024 / 1024 / 1024));
                                    else if (info.Length > 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}MB", info.Length / 1024 / 1024));
                                    else if (info.Length > 1024)
                                        item.SubItems.Add(String.Format("{0}KB", info.Length / 1024));
                                    else
                                        item.SubItems.Add(String.Format("{0}KB", 1));
                                    item.ImageIndex = 0;
                                    listView1.Items.Add(item);
                                    break;
                                }
                            case ".xdw":
                                {
                                    ListViewItem item = new ListViewItem(info.Name);
                                    item.SubItems.Add(info.LastWriteTime.ToString());
                                    item.SubItems.Add(info.Extension.ToString().Substring(1));
                                    if (info.Length > 1024 * 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}GB", info.Length / 1024 / 1024 / 1024));
                                    else if (info.Length > 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}MB", info.Length / 1024 / 1024));
                                    else if (info.Length > 1024)
                                        item.SubItems.Add(String.Format("{0}KB", info.Length / 1024));
                                    else
                                        item.SubItems.Add(String.Format("{0}KB", 1));
                                    item.ImageIndex = 1;
                                    listView1.Items.Add(item);
                                    break;
                                }
                            case ".xlsx":
                                {
                                    ListViewItem item = new ListViewItem(info.Name);
                                    item.SubItems.Add(info.LastWriteTime.ToString());
                                    item.SubItems.Add(info.Extension.ToString().Substring(1));
                                    if (info.Length > 1024 * 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}GB", info.Length / 1024 / 1024 / 1024));
                                    else if (info.Length > 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}MB", info.Length / 1024 / 1024));
                                    else if (info.Length > 1024)
                                        item.SubItems.Add(String.Format("{0}KB", info.Length / 1024));
                                    else
                                        item.SubItems.Add(String.Format("{0}KB", 1));
                                    item.ImageIndex = 2;
                                    listView1.Items.Add(item);
                                    break;
                                }
                            case ".xls":
                                {
                                    ListViewItem item = new ListViewItem(info.Name);
                                    item.SubItems.Add(info.LastWriteTime.ToString());
                                    item.SubItems.Add(info.Extension.ToString().Substring(1));
                                    if (info.Length > 1024 * 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}GB", info.Length / 1024 / 1024 / 1024));
                                    else if (info.Length > 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}MB", info.Length / 1024 / 1024));
                                    else if (info.Length > 1024)
                                        item.SubItems.Add(String.Format("{0}KB", info.Length / 1024));
                                    else
                                        item.SubItems.Add(String.Format("{0}KB", 1));
                                    item.ImageIndex = 2;
                                    listView1.Items.Add(item);
                                    break;
                                }

                            default:
                                {
                                    ListViewItem item = new ListViewItem(info.Name);
                                    item.SubItems.Add(info.LastWriteTime.ToString());
                                    item.SubItems.Add(info.Extension.ToString().Substring(1));
                                    if (info.Length > 1024 * 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}GB", info.Length / 1024 / 1024 / 1024));
                                    else if (info.Length > 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}MB", info.Length / 1024 / 1024));
                                    else if (info.Length > 1024)
                                        item.SubItems.Add(String.Format("{0}KB", info.Length / 1024));
                                    else
                                        item.SubItems.Add(String.Format("{0}KB", 1));
                                    item.ImageIndex = 3;
                                    listView1.Items.Add(item);
                                    break;
                                }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void cmd_List_Click(object sender, EventArgs e)
        {
            listView1.View = View.Details;                       

            Server_listView_SR.View = View.List;
            Server_listView_Customs.View = View.List;
            Server_listView_Customs2.View = View.List;
            Server_listView_CIPLOnly.View = View.List;
            Server_listView_CIPLPartner.View = View.List;
            Server_listView_MBLD.View = View.List;
            Server_listView_MBLF.View = View.List;
        }

        private void cmd_Icon_Click(object sender, EventArgs e)
        {
            listView1.View = View.LargeIcon;           

            Server_listView_SR.View = View.LargeIcon;
            Server_listView_Customs.View = View.LargeIcon;
            Server_listView_Customs2.View = View.LargeIcon;
            Server_listView_CIPLOnly.View = View.LargeIcon;
            Server_listView_CIPLPartner.View = View.LargeIcon;
            Server_listView_MBLD.View = View.LargeIcon;
            Server_listView_MBLF.View = View.LargeIcon;
        }                       

        private void chk_Booking_CheckedChanged(object sender, EventArgs e)
        {
            
            if (chk_Booking.Checked == true || chk_CIPL.Checked == true || chk_MBLD.Checked == true || chk_MBLF.Checked == true || chk_Add1.Checked == true || chk_Add2.Checked == true)
                cmd_SR_Creation.Enabled = true;
            else
                cmd_SR_Creation.Enabled = false;
            
        }

        private void chk_CIPL_CheckedChanged(object sender, EventArgs e)
        {
            
            if (chk_Booking.Checked == true || chk_CIPL.Checked == true || chk_MBLD.Checked == true || chk_MBLF.Checked == true || chk_Add1.Checked == true || chk_Add2.Checked == true)
                cmd_SR_Creation.Enabled = true;
            else
                cmd_SR_Creation.Enabled = false;
           
        }

        private void chk_MBLD_CheckedChanged(object sender, EventArgs e)
        {
           
            if (chk_Booking.Checked == true || chk_CIPL.Checked == true || chk_MBLD.Checked == true || chk_MBLF.Checked == true || chk_Add1.Checked == true || chk_Add2.Checked == true)
                cmd_SR_Creation.Enabled = true;
            else
                cmd_SR_Creation.Enabled = false;
           
        }

        private void chk_MBLF_CheckedChanged(object sender, EventArgs e)
        {
            
            if (chk_Booking.Checked == true || chk_CIPL.Checked == true || chk_MBLD.Checked == true || chk_MBLF.Checked == true || chk_Add1.Checked == true || chk_Add2.Checked == true)
                cmd_SR_Creation.Enabled = true;
            else
                cmd_SR_Creation.Enabled = false;
            
        }

        private void chk_Add1_CheckedChanged(object sender, EventArgs e)
        {
            
            if (chk_Booking.Checked == true || chk_CIPL.Checked == true || chk_MBLD.Checked == true || chk_MBLF.Checked == true || chk_Add1.Checked == true || chk_Add2.Checked == true)
                cmd_SR_Creation.Enabled = true;
            else
                cmd_SR_Creation.Enabled = false;
           
        }

        private void chk_Add2_CheckedChanged(object sender, EventArgs e)
        {
           
            if (chk_Booking.Checked == true || chk_CIPL.Checked == true || chk_MBLD.Checked == true || chk_MBLF.Checked == true || chk_Add1.Checked == true || chk_Add2.Checked == true)
                cmd_SR_Creation.Enabled = true;
            else
                cmd_SR_Creation.Enabled = false;
           
        }

        private void cmd_SR_Creation_Click(object sender, EventArgs e)
        {
            DialogResult sYesNo = XtraMessageBox.Show("Create S/R document?...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {               
                return;
            }
            
            string sResult;
            string sCIPL_DIR, s_New_CIPL_File_Name, sSourceFile, sDestFile;
            int iFile_Number;

            string sCIPL_DOC_Dir = "", sCIPL_DOC_Name = "";
            string sCustoms_DOC_Dir = "", sCustoms_DOC_Name = "";
            string sCustoms2_DOC_Dir = "", sCustoms2_DOC_Name = "";

            string sCIPLOnly_DOC_Dir = "", sCIPLOnly_DOC_Name = "";
            string sMBLD_DOC_Dir = "", sMBLD_DOC_Name = "";
            string sMBLF_DOC_Dir = "", sMBLF_DOC_Name = "";

            string sDocument_Dir = "";

            //=====
            if (txt_B_REF_No.Text == "" || txt_Cust_Name.Text == "") return;

            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents(); 

 
            PdfDocument outputDocument = new PdfDocument();

            //=====
            SqlDataReader dr_1 = null;
            dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                sCIPL_DOC_Dir = dr_1["cipl_dir"].ToString();
                sCIPL_DOC_Name = dr_1["cipl_f_name"].ToString();
                sCIPLOnly_DOC_Dir = dr_1["ciplonly_dir"].ToString();
                sCIPLOnly_DOC_Name = dr_1["ciplonly_f_name"].ToString();
                sMBLD_DOC_Dir = dr_1["mbld_dir"].ToString();
                sMBLD_DOC_Name = dr_1["mbld_f_name"].ToString();
                sMBLF_DOC_Dir = dr_1["mblf_dir"].ToString();
                sMBLF_DOC_Name = dr_1["mblf_f_name"].ToString();
                sCustoms_DOC_Dir = dr_1["customs_dir"].ToString();
                sCustoms_DOC_Name = dr_1["customs_f_name"].ToString();
                sCustoms2_DOC_Dir = dr_1["customs2_dir"].ToString();
                sCustoms2_DOC_Name = dr_1["customs2_f_name"].ToString();
            }
            dr_1.Close();

            //===== SR문서가 존재하면 삭제 후 진행
            if (sCIPL_DOC_Dir != "" && sCIPL_DOC_Name != "")
            {
                //=====                
                if (File.Exists(sDocument_Path + sCIPL_DOC_Dir + @"\" + sCIPL_DOC_Name) == true)
                {
                    File.Delete(sDocument_Path + sCIPL_DOC_Dir + @"\" + sCIPL_DOC_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CP"); Application.DoEvents();                              
            }


            if (chk_Booking.Checked == true)
            {
                make_Print_PDF("PDF_Merge");               
                PdfDocument inputDocument1 = PdfReader.Open("C:/OMS/TEMP/Booking_Temp.pdf", PdfDocumentOpenMode.Import);
                CopyPages(inputDocument1, outputDocument);
            }

            if (chk_CIPL.Checked == true)
            {
                sDocument_Dir = sDocument_Path + sCIPLOnly_DOC_Dir + @"\";
                PdfDocument inputDocument2 = PdfReader.Open(sDocument_Dir + sCIPLOnly_DOC_Name, PdfDocumentOpenMode.Import);
                CopyPages(inputDocument2, outputDocument);
            }

            if (chk_MBLD.Checked == true)
            {
                sDocument_Dir = sDocument_Path + sMBLD_DOC_Dir + @"\";
                PdfDocument inputDocument3 = PdfReader.Open(sDocument_Dir + sMBLD_DOC_Name, PdfDocumentOpenMode.Import);
                CopyPages(inputDocument3, outputDocument);
            }

            if (chk_MBLF.Checked == true)
            {
                sDocument_Dir = sDocument_Path + sMBLF_DOC_Dir + @"\";
                PdfDocument inputDocument4 = PdfReader.Open(sDocument_Dir + sMBLF_DOC_Name, PdfDocumentOpenMode.Import);
                CopyPages(inputDocument4, outputDocument);
            }

            if (chk_Add1.Checked == true)
            {
                sDocument_Dir = sDocument_Path + sCustoms_DOC_Dir + @"\";
                PdfDocument inputDocument5 = PdfReader.Open(sDocument_Dir + sCustoms_DOC_Name, PdfDocumentOpenMode.Import);
                CopyPages(inputDocument5, outputDocument);
            }

            if (chk_Add2.Checked == true)
            {
                sDocument_Dir = sDocument_Path + sCustoms2_DOC_Dir + @"\";
                PdfDocument inputDocument6 = PdfReader.Open(sDocument_Dir + sCustoms2_DOC_Name, PdfDocumentOpenMode.Import);
                CopyPages(inputDocument6, outputDocument);
            }

            //===== 병합된 파일 생성
            const string filename = "C:/OMS/TEMP/SR_Temp.pdf";
            outputDocument.Save(filename);

            //===== 병합된 파일 서버에 업로드 [ S/R ]                        
            sCIPL_DIR = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
            s_New_CIPL_File_Name = "SR_" + txt_B_REF_No.Text.Trim() + ".pdf";
            sSourceFile = "C:/OMS/TEMP/SR_Temp.pdf";
            sDocument_Dir = sDocument_Path + sCIPL_DIR;
            sDestFile = sDocument_Dir + @"\" + s_New_CIPL_File_Name;

            //===== 중복 파일명인 경우 파일명 수정
            iFile_Number = 1;
            while (File.Exists(sDestFile))
            {
                sDestFile = sDocument_Dir + @"\" + "SR_" + iFile_Number.ToString() + txt_B_REF_No.Text.Trim() + ".pdf";
                s_New_CIPL_File_Name = "SR_" + iFile_Number.ToString() + txt_B_REF_No.Text.Trim() + ".pdf";
                iFile_Number++;
            }

            File.Copy(sSourceFile, sDestFile, true);

            //===== Save Booking CIPL
            sResult = f_om_booking.update_Booking_CIPL(txt_B_REF_No.Text.Trim(), sCIPL_DIR, s_New_CIPL_File_Name);

            //===== Backup Office 직원에게 비즈톡 전송
            if (chk_Back_Office_Input.Checked == true)
                cmd_vietnam_Biz_Send_Click(null, null);

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();
            
            //=====
            cmd_Search_Click(null, null);
                       
        }

        protected void CopyPages(PdfDocument from, PdfDocument to)
        {
            for (int i = 0; i < from.PageCount; i++)
            {
                to.AddPage(from.Pages[i]);
            }
        }

        private void cmd_Server_CIPLOnly_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCIPLOnly_DIR = "", sCIPLOnly_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sCIPLOnly_DIR = dr_1["CIPLONLY_DIR"].ToString().Trim();
                    sCIPLOnly_F_Name = dr_1["CIPLONLY_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sCIPLOnly_DIR != "" && sCIPLOnly_F_Name != "")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...? \n " + sCIPLOnly_F_Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }
                else
                {
                    //=====                
                    if (File.Exists(sDocument_Path + sCIPLOnly_DIR + @"\" + sCIPLOnly_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCIPLOnly_DIR + @"\" + sCIPLOnly_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CIPLOnly"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);
                }
            }
        }

        private void cmd_Server_CIPLPartner_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCIPLPartner_DIR = "", sCIPLPartner_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sCIPLPartner_DIR = dr_1["CIPLPARTNER_DIR"].ToString().Trim();
                    sCIPLPartner_F_Name = dr_1["CIPLPARTNER_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sCIPLPartner_DIR != "" && sCIPLPartner_F_Name != "")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...? \n " + sCIPLPartner_F_Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }
                else
                {
                    //=====                
                    if (File.Exists(sDocument_Path + sCIPLPartner_DIR + @"\" + sCIPLPartner_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCIPLPartner_DIR + @"\" + sCIPLPartner_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CIPLPartner"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);
                }
            }
        }

        private void cmd_Server_MBLD_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sMBLD_DIR = "", sMBLD_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sMBLD_DIR = dr_1["MBLD_DIR"].ToString().Trim();
                    sMBLD_F_Name = dr_1["MBLD_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sMBLD_DIR != "" && sMBLD_F_Name != "")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...? \n " + sMBLD_F_Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }
                else
                {
                    //=====                
                    if (File.Exists(sDocument_Path + sMBLD_DIR + @"\" + sMBLD_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sMBLD_DIR + @"\" + sMBLD_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "MBLD"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);
                }
            }
        }

        private void cmd_Server_MBLF_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sMBLF_DIR = "", sMBLF_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sMBLF_DIR = dr_1["MBLF_DIR"].ToString().Trim();
                    sMBLF_F_Name = dr_1["MBLF_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sMBLF_DIR != "" && sMBLF_F_Name != "")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...? \n " + sMBLF_F_Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }
                else
                {
                    //=====                
                    if (File.Exists(sDocument_Path + sMBLF_DIR + @"\" + sMBLF_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sMBLF_DIR + @"\" + sMBLF_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "MBLF"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);
                }
            }
        }

        private void cmd_Server_SR_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCIPL_DIR = "", sCIPL_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sCIPL_DIR = dr_1["CIPL_DIR"].ToString().Trim();
                    sCIPL_F_Name = dr_1["CIPL_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sCIPL_DIR != "" && sCIPL_F_Name != "")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...? \n " + sCIPL_F_Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }
                else
                {
                    //=====                
                    if (File.Exists(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CP"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);
                }
            }
        }

        private void cmd_Server_Customs_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCustoms_DIR = "", sCustoms_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sCustoms_DIR = dr_1["CUSTOMS_DIR"].ToString().Trim();
                    sCustoms_F_Name = dr_1["CUSTOMS_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sCustoms_DIR != "" && sCustoms_F_Name != "")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...? \n " + sCustoms_F_Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }
                else
                {
                    //=====               
                    if (File.Exists(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CU"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);
                }
            }
        }

        private void cmd_Server_Customs2_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCustoms2_DIR = "", sCustoms2_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sCustoms2_DIR = dr_1["CUSTOMS2_DIR"].ToString().Trim();
                    sCustoms2_F_Name = dr_1["CUSTOMS2_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sCustoms2_DIR != "" && sCustoms2_F_Name != "")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...? \n " + sCustoms2_F_Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }
                else
                {
                    //=====               
                    if (File.Exists(sDocument_Path + sCustoms2_DIR + @"\" + sCustoms2_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCustoms2_DIR + @"\" + sCustoms2_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CU2"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);
                }
            }
        }

        private void Server_listView_CIPLOnly_DoubleClick(object sender, EventArgs e)
        {
            if (Server_listView_CIPLOnly.Items.Count > 0 && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("CI/PL", txt_B_REF_No.Text.Trim());
            }
        }

        private void Server_listView_MBLD_DoubleClick(object sender, EventArgs e)
        {           
            if (Server_listView_MBLD.Items.Count > 0 && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("MBLD", txt_B_REF_No.Text.Trim());
            }
        }

        private void Server_listView_MBLF_DoubleClick(object sender, EventArgs e)
        {
            if (Server_listView_MBLF.Items.Count > 0 && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("MBLF", txt_B_REF_No.Text.Trim());
            }
        }

        private void Server_listView_SR_DoubleClick(object sender, EventArgs e)
        {
            if (Server_listView_SR.Items.Count > 0 && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("S/R", txt_B_REF_No.Text.Trim());
            }
        }

        private void Server_listView_Customs_DoubleClick(object sender, EventArgs e)
        {
            if (Server_listView_Customs.Items.Count > 0 && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("CUSTOMS", txt_B_REF_No.Text.Trim());
            }
        }

        private void Server_listView_Customs2_DoubleClick(object sender, EventArgs e)
        {
            if (Server_listView_Customs2.Items.Count > 0 && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("CUSTOMS2", txt_B_REF_No.Text.Trim());
            }
        }

        private void Server_listView_CIPLPartner_DoubleClick(object sender, EventArgs e)
        {
            if (Server_listView_CIPLPartner.Items.Count > 0 && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("CIPLPartner", txt_B_REF_No.Text.Trim());
            }
        }

        private void Server_listView_CIPLOnly_ItemDrag(object sender, ItemDragEventArgs e)
        {
            listView1.SelectedItems.Clear();
            Server_listView_CIPLPartner.SelectedItems.Clear();
            Server_listView_MBLD.SelectedItems.Clear();
            Server_listView_MBLF.SelectedItems.Clear();
            Server_listView_SR.SelectedItems.Clear();
            Server_listView_Customs.SelectedItems.Clear();
            Server_listView_Customs2.SelectedItems.Clear();
            DoDragDrop(e.Item, DragDropEffects.Copy);

        }

        private void Server_listView_MBLD_ItemDrag(object sender, ItemDragEventArgs e)
        {
            listView1.SelectedItems.Clear();
            Server_listView_CIPLOnly.SelectedItems.Clear();
            Server_listView_CIPLPartner.SelectedItems.Clear();
            Server_listView_MBLF.SelectedItems.Clear();
            Server_listView_SR.SelectedItems.Clear();
            Server_listView_Customs.SelectedItems.Clear();
            Server_listView_Customs2.SelectedItems.Clear();
            DoDragDrop(e.Item, DragDropEffects.Copy);
        }

        private void Server_listView_MBLF_ItemDrag(object sender, ItemDragEventArgs e)
        {
            listView1.SelectedItems.Clear();
            Server_listView_CIPLOnly.SelectedItems.Clear();
            Server_listView_CIPLPartner.SelectedItems.Clear();
            Server_listView_MBLD.SelectedItems.Clear();
            Server_listView_SR.SelectedItems.Clear();
            Server_listView_Customs.SelectedItems.Clear();
            Server_listView_Customs2.SelectedItems.Clear();
            DoDragDrop(e.Item, DragDropEffects.Copy);
        }

        private void Server_listView_SR_ItemDrag(object sender, ItemDragEventArgs e)
        {
            listView1.SelectedItems.Clear();
            Server_listView_CIPLOnly.SelectedItems.Clear();
            Server_listView_CIPLPartner.SelectedItems.Clear();
            Server_listView_MBLD.SelectedItems.Clear();
            Server_listView_MBLF.SelectedItems.Clear();
            Server_listView_Customs.SelectedItems.Clear();
            Server_listView_Customs2.SelectedItems.Clear();
            DoDragDrop(e.Item, DragDropEffects.Copy);
        }

        private void Server_listView_Customs_ItemDrag(object sender, ItemDragEventArgs e)
        {
            listView1.SelectedItems.Clear();
            Server_listView_CIPLOnly.SelectedItems.Clear();
            Server_listView_CIPLPartner.SelectedItems.Clear();
            Server_listView_MBLD.SelectedItems.Clear();
            Server_listView_MBLF.SelectedItems.Clear();
            Server_listView_SR.SelectedItems.Clear();
            Server_listView_Customs2.SelectedItems.Clear();
            DoDragDrop(e.Item, DragDropEffects.Copy);
        }

        private void Server_listView_Customs2_ItemDrag(object sender, ItemDragEventArgs e)
        {
            listView1.SelectedItems.Clear();
            Server_listView_CIPLOnly.SelectedItems.Clear();
            Server_listView_CIPLPartner.SelectedItems.Clear();
            Server_listView_MBLD.SelectedItems.Clear();
            Server_listView_MBLF.SelectedItems.Clear();
            Server_listView_SR.SelectedItems.Clear();
            Server_listView_Customs.SelectedItems.Clear();
            DoDragDrop(e.Item, DragDropEffects.Copy);
        }

        private void Server_listView_CIPLPartner_ItemDrag(object sender, ItemDragEventArgs e)
        {
            listView1.SelectedItems.Clear();
            Server_listView_CIPLOnly.SelectedItems.Clear();            
            Server_listView_MBLD.SelectedItems.Clear();
            Server_listView_MBLF.SelectedItems.Clear();
            Server_listView_SR.SelectedItems.Clear();
            Server_listView_Customs.SelectedItems.Clear();
            Server_listView_Customs2.SelectedItems.Clear();
            DoDragDrop(e.Item, DragDropEffects.Copy);
        }

        private void listView_Clear_DragDrop(object sender, DragEventArgs e)
        {            
            if (Server_listView_CIPLOnly.SelectedItems.Count != 0)
            {
                //=====
                string sResult, sCIPLOnly_DIR = "", sCIPLOnly_F_Name = "";

                //=====
                if (txt_B_REF_No.Text.Trim() != "")
                {
                    dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        sCIPLOnly_DIR = dr_1["CIPLONLY_DIR"].ToString().Trim();
                        sCIPLOnly_F_Name = dr_1["CIPLONLY_F_NAME"].ToString().Trim();
                    }
                    dr_1.Close();
                }

                //=====
                if (sCIPLOnly_DIR != "" && sCIPLOnly_F_Name != "")
                {                   
                    //=====                
                    if (File.Exists(sDocument_Path + sCIPLOnly_DIR + @"\" + sCIPLOnly_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCIPLOnly_DIR + @"\" + sCIPLOnly_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CIPLOnly"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);                   
                }
            }

            if (Server_listView_CIPLPartner.SelectedItems.Count != 0)
            {
                //=====
                string sResult, sCIPLPartner_DIR = "", sCIPLPartner_F_Name = "";

                //=====
                if (txt_B_REF_No.Text.Trim() != "")
                {
                    dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        sCIPLPartner_DIR = dr_1["CIPLPARTNER_DIR"].ToString().Trim();
                        sCIPLPartner_F_Name = dr_1["CIPLPARTNER_F_NAME"].ToString().Trim();
                    }
                    dr_1.Close();
                }

                //=====
                if (sCIPLPartner_DIR != "" && sCIPLPartner_F_Name != "")
                {                    
                    //=====                
                    if (File.Exists(sDocument_Path + sCIPLPartner_DIR + @"\" + sCIPLPartner_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCIPLPartner_DIR + @"\" + sCIPLPartner_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CIPLPartner"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);                   
                }
            }

            if (Server_listView_MBLD.SelectedItems.Count != 0)
            {
                //=====
                string sResult, sMBLD_DIR = "", sMBLD_F_Name = "";

                //=====
                if (txt_B_REF_No.Text.Trim() != "")
                {
                    dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        sMBLD_DIR = dr_1["MBLD_DIR"].ToString().Trim();
                        sMBLD_F_Name = dr_1["MBLD_F_NAME"].ToString().Trim();
                    }
                    dr_1.Close();
                }

                //=====
                if (sMBLD_DIR != "" && sMBLD_F_Name != "")
                {                    
                    //=====                
                    if (File.Exists(sDocument_Path + sMBLD_DIR + @"\" + sMBLD_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sMBLD_DIR + @"\" + sMBLD_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "MBLD"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);                    
                }
            }

            if (Server_listView_MBLF.SelectedItems.Count != 0)
            {
                //=====
                string sResult, sMBLF_DIR = "", sMBLF_F_Name = "";

                //=====
                if (txt_B_REF_No.Text.Trim() != "")
                {
                    dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        sMBLF_DIR = dr_1["MBLF_DIR"].ToString().Trim();
                        sMBLF_F_Name = dr_1["MBLF_F_NAME"].ToString().Trim();
                    }
                    dr_1.Close();
                }

                //=====
                if (sMBLF_DIR != "" && sMBLF_F_Name != "")
                {                    
                    //=====                
                    if (File.Exists(sDocument_Path + sMBLF_DIR + @"\" + sMBLF_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sMBLF_DIR + @"\" + sMBLF_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "MBLF"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);                    
                }
            }

            if (Server_listView_SR.SelectedItems.Count != 0)
            {
                //=====
                string sResult, sCIPL_DIR = "", sCIPL_F_Name = "";

                //=====
                if (txt_B_REF_No.Text.Trim() != "")
                {
                    dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        sCIPL_DIR = dr_1["CIPL_DIR"].ToString().Trim();
                        sCIPL_F_Name = dr_1["CIPL_F_NAME"].ToString().Trim();
                    }
                    dr_1.Close();
                }

                //=====
                if (sCIPL_DIR != "" && sCIPL_F_Name != "")
                {                    
                    //=====                
                    if (File.Exists(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CP"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);                    
                }
            }

            if (Server_listView_Customs.SelectedItems.Count != 0)
            {
                //=====
                string sResult, sCustoms_DIR = "", sCustoms_F_Name = "";

                //=====
                if (txt_B_REF_No.Text.Trim() != "")
                {
                    dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        sCustoms_DIR = dr_1["CUSTOMS_DIR"].ToString().Trim();
                        sCustoms_F_Name = dr_1["CUSTOMS_F_NAME"].ToString().Trim();
                    }
                    dr_1.Close();
                }

                //=====
                if (sCustoms_DIR != "" && sCustoms_F_Name != "")
                {                    
                    //=====               
                    if (File.Exists(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CU"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);                    
                }
            }

            if (Server_listView_Customs2.SelectedItems.Count != 0)
            {
                //=====
                string sResult, sCustoms2_DIR = "", sCustoms2_F_Name = "";

                //=====
                if (txt_B_REF_No.Text.Trim() != "")
                {
                    dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        sCustoms2_DIR = dr_1["CUSTOMS2_DIR"].ToString().Trim();
                        sCustoms2_F_Name = dr_1["CUSTOMS2_F_NAME"].ToString().Trim();
                    }
                    dr_1.Close();
                }

                //=====
                if (sCustoms2_DIR != "" && sCustoms2_F_Name != "")
                {                    
                    //=====               
                    if (File.Exists(sDocument_Path + sCustoms2_DIR + @"\" + sCustoms2_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCustoms2_DIR + @"\" + sCustoms2_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CU2"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);                    
                }
            }


            //===== 탐색기에서 선택된 파일 삭제
           
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string sDelete_File;
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files.Length >= 1)
                {
                    foreach (string file in files)
                    {
                        FileInfo fi = new FileInfo(file);                        
                        sDelete_File = fi.DirectoryName + @"\" + fi.Name;

                        //=====
                        DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...? \n " + fi.Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                        if (sYesNo.ToString() == "Cancel")
                        {                            
                            return;
                        }
                        else
                        {
                            //===== 파일 삭제
                            if (File.Exists(sDelete_File) == true)
                            {
                                File.Delete(sDelete_File); 
                                Application.DoEvents();
                            }

                            //===== 파일 리스트 다시 가져오기
                            listView1.Items.Clear();
                            string[] files2 = Directory.GetFiles(fi.DirectoryName);
                            foreach (string file2 in files2)
                            {
                                FileInfo info = new FileInfo(file2);
                                string sFile_Ext = info.Extension.ToString();

                                if (!info.Attributes.HasFlag(FileAttributes.Hidden))
                                {
                                    switch (sFile_Ext)
                                    {
                                        case ".pdf": { listView1.Items.Add(info.Name, 0); break; }
                                        case ".PDF": { listView1.Items.Add(info.Name, 0); break; }
                                        case ".xdw": { listView1.Items.Add(info.Name, 1); break; }
                                        case ".xlsx": { listView1.Items.Add(info.Name, 2); break; }
                                        case ".xls": { listView1.Items.Add(info.Name, 2); break; }

                                        default:
                                            {
                                                listView1.Items.Add(info.Name, 3);
                                                break;
                                            }
                                    }
                                }
                            }
                        }
                    }
                }
            }
            else
            {                
                if (listView1.SelectedItems.Count != 0)
                {
                    string sDelete_File;
                    string file = listView1.Items[listView1.FocusedItem.Index].SubItems[0].Text;
                    FileInfo fi = new FileInfo(file);
                    sDelete_File = txt_Temp_Address.Text + @"\" + fi.Name;

                    //=====
                    DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...?   \n" + fi.Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                    {
                        return;
                    }
                    else
                    {
                        //===== 파일 삭제
                        if (File.Exists(sDelete_File) == true)
                        {
                            File.Delete(sDelete_File);
                            Application.DoEvents();
                        }

                        //===== 파일 리스트 다시 가져오기
                        listView1.Items.Clear();
                        string[] files2 = Directory.GetFiles(txt_Temp_Address.Text);
                        foreach (string file2 in files2)
                        {
                            FileInfo info = new FileInfo(file2);
                            string sFile_Ext = info.Extension.ToString();

                            if (!info.Attributes.HasFlag(FileAttributes.Hidden))
                            {
                                switch (sFile_Ext)
                                {
                                    case ".pdf": { listView1.Items.Add(info.Name, 0); break; }
                                    case ".PDF": { listView1.Items.Add(info.Name, 0); break; }
                                    case ".xdw": { listView1.Items.Add(info.Name, 1); break; }
                                    case ".xlsx": { listView1.Items.Add(info.Name, 2); break; }
                                    case ".xls": { listView1.Items.Add(info.Name, 2); break; }

                                    default:
                                        {
                                            listView1.Items.Add(info.Name, 3);
                                            break;
                                        }
                                }
                            }
                        }

                    }
                }
            }
            

        }

        private void listView_Clear_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = DragDropEffects.Copy;
        }

        private void Server_listView_CIPLOnly_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = DragDropEffects.Copy;
        }

        private void Server_listView_MBLD_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = DragDropEffects.Copy;
        }

        private void Server_listView_MBLF_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = DragDropEffects.Copy;
        }

        private void Server_listView_SR_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = DragDropEffects.Copy;
        }

        private void Server_listView_Customs_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = DragDropEffects.Copy;
        }

        private void Server_listView_Customs2_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = DragDropEffects.Copy;
        }

        private void Server_listView_CIPLPartner_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = DragDropEffects.Copy;
        }

        private void Server_listView_CIPLOnly_DragDrop(object sender, DragEventArgs e)
        {
            if (Server_listView_CIPLOnly.Items.Count == 0)
            {                
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (files.Length >= 1)
                    {
                        foreach (string file in files)
                        {
                            FileInfo fi = new FileInfo(file);
                            txt_CIPLOnly_F_Name.Text = fi.Name;
                            txt_CIPLOnly_File.Text = fi.DirectoryName + @"\" + fi.Name;
                           
                            //===== Image Upload
                            saveDocument_Image(txt_B_REF_No.Text.Trim());
                            //=====
                            cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    if (listView1.SelectedItems.Count != 0)
                    {
                        string file = listView1.Items[listView1.FocusedItem.Index].SubItems[0].Text;

                        FileInfo fi = new FileInfo(file);
                        txt_CIPLOnly_File.Text = txt_Temp_Address.Text + @"\" + fi.Name;
                        txt_CIPLOnly_F_Name.Text = fi.Name;
                       
                        //===== Image Upload
                        saveDocument_Image(txt_B_REF_No.Text.Trim());
                        //=====
                        cmd_Search_Click(null, null);
                    }
                }                               
            }
            else
            {
                XtraMessageBox.Show("등록된 문서가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void Server_listView_MBLD_DragDrop(object sender, DragEventArgs e)
        {
            if (Server_listView_MBLD.Items.Count == 0)
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (files.Length >= 1)
                    {
                        foreach (string file in files)
                        {
                            FileInfo fi = new FileInfo(file);
                            txt_MBLD_F_Name.Text = fi.Name;
                            txt_MBLD_File.Text = fi.DirectoryName + @"\" + fi.Name;

                            //===== Image Upload
                            saveDocument_Image(txt_B_REF_No.Text.Trim());
                            //=====
                            cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    if (listView1.SelectedItems.Count != 0)
                    {
                        string file = listView1.Items[listView1.FocusedItem.Index].SubItems[0].Text;

                        FileInfo fi = new FileInfo(file);
                        txt_MBLD_File.Text = txt_Temp_Address.Text + @"\" + fi.Name;
                        txt_MBLD_F_Name.Text = fi.Name;

                        //===== Image Upload
                        saveDocument_Image(txt_B_REF_No.Text.Trim());
                        //=====
                        cmd_Search_Click(null, null);
                    }
                }
            }
            else
            {
                XtraMessageBox.Show("등록된 문서가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void Server_listView_MBLF_DragDrop(object sender, DragEventArgs e)
        {
            if (Server_listView_MBLF.Items.Count == 0)
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (files.Length >= 1)
                    {
                        foreach (string file in files)
                        {
                            FileInfo fi = new FileInfo(file);
                            txt_MBLF_F_Name.Text = fi.Name;
                            txt_MBLF_File.Text = fi.DirectoryName + @"\" + fi.Name;

                            //===== Image Upload
                            saveDocument_Image(txt_B_REF_No.Text.Trim());
                            //=====
                            cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    if (listView1.SelectedItems.Count != 0)
                    {
                        string file = listView1.Items[listView1.FocusedItem.Index].SubItems[0].Text;

                        FileInfo fi = new FileInfo(file);
                        txt_MBLF_File.Text = txt_Temp_Address.Text + @"\" + fi.Name;
                        txt_MBLF_F_Name.Text = fi.Name;

                        //===== Image Upload
                        saveDocument_Image(txt_B_REF_No.Text.Trim());
                        //=====
                        cmd_Search_Click(null, null);
                    }
                }
            }
            else
            {
                XtraMessageBox.Show("등록된 문서가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void Server_listView_SR_DragDrop(object sender, DragEventArgs e)
        {
            if (Server_listView_SR.Items.Count == 0)
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (files.Length >= 1)
                    {
                        foreach (string file in files)
                        {
                            FileInfo fi = new FileInfo(file);
                            txt_SR_F_Name.Text = fi.Name;
                            txt_SR_File.Text = fi.DirectoryName + @"\" + fi.Name;

                            //===== Image Upload
                            saveDocument_Image(txt_B_REF_No.Text.Trim());

                            //===== Backup Office 직원에게 비즈톡 전송
                            if (chk_Back_Office_Input.Checked == true)
                                cmd_vietnam_Biz_Send_Click(null, null);

                            //=====
                            cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    if (listView1.SelectedItems.Count != 0)
                    {
                        string file = listView1.Items[listView1.FocusedItem.Index].SubItems[0].Text;

                        FileInfo fi = new FileInfo(file);
                        txt_SR_File.Text = txt_Temp_Address.Text + @"\" + fi.Name;
                        txt_SR_F_Name.Text = fi.Name;

                        //===== Image Upload
                        saveDocument_Image(txt_B_REF_No.Text.Trim());

                        //===== Backup Office 직원에게 비즈톡 전송
                        if (chk_Back_Office_Input.Checked == true)
                            cmd_vietnam_Biz_Send_Click(null, null);

                        //=====
                        cmd_Search_Click(null, null);
                    }
                }
            }
            else
            {
                XtraMessageBox.Show("등록된 문서가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void Server_listView_Customs_DragDrop(object sender, DragEventArgs e)
        {
            if (Server_listView_Customs.Items.Count == 0)
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (files.Length >= 1)
                    {
                        foreach (string file in files)
                        {
                            FileInfo fi = new FileInfo(file);
                            txt_Customs_F_Name.Text = fi.Name;
                            txt_Customs_File.Text = fi.DirectoryName + @"\" + fi.Name;

                            //===== Image Upload
                            saveDocument_Image(txt_B_REF_No.Text.Trim());
                            //=====
                            cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    if (listView1.SelectedItems.Count != 0)
                    {
                        string file = listView1.Items[listView1.FocusedItem.Index].SubItems[0].Text;

                        FileInfo fi = new FileInfo(file);
                        txt_Customs_File.Text = txt_Temp_Address.Text + @"\" + fi.Name;
                        txt_Customs_F_Name.Text = fi.Name;

                        //===== Image Upload
                        saveDocument_Image(txt_B_REF_No.Text.Trim());
                        //=====
                        cmd_Search_Click(null, null);
                    }
                }
            }
            else
            {
                XtraMessageBox.Show("등록된 문서가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void Server_listView_Customs2_DragDrop(object sender, DragEventArgs e)
        {
            if (Server_listView_Customs2.Items.Count == 0)
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (files.Length >= 1)
                    {
                        foreach (string file in files)
                        {
                            FileInfo fi = new FileInfo(file);
                            txt_Customs2_F_Name.Text = fi.Name;
                            txt_Customs2_File.Text = fi.DirectoryName + @"\" + fi.Name;

                            //===== Image Upload
                            saveDocument_Image(txt_B_REF_No.Text.Trim());
                            //=====
                            cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    if (listView1.SelectedItems.Count != 0)
                    {
                        string file = listView1.Items[listView1.FocusedItem.Index].SubItems[0].Text;

                        FileInfo fi = new FileInfo(file);
                        txt_Customs2_File.Text = txt_Temp_Address.Text + @"\" + fi.Name;
                        txt_Customs2_F_Name.Text = fi.Name;

                        //===== Image Upload
                        saveDocument_Image(txt_B_REF_No.Text.Trim());
                        //=====
                        cmd_Search_Click(null, null);
                    }
                }
            }
            else
            {
                XtraMessageBox.Show("등록된 문서가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void Server_listView_CIPLPartner_DragDrop(object sender, DragEventArgs e)
        {
            if (Server_listView_CIPLPartner.Items.Count == 0)
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (files.Length >= 1)
                    {
                        foreach (string file in files)
                        {
                            FileInfo fi = new FileInfo(file);
                            txt_CIPLPartner_F_Name.Text = fi.Name;
                            txt_CIPLPartner_File.Text = fi.DirectoryName + @"\" + fi.Name;

                            //===== Image Upload
                            saveDocument_Image(txt_B_REF_No.Text.Trim());
                            //=====
                            cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    if (listView1.SelectedItems.Count != 0)
                    {
                        string file = listView1.Items[listView1.FocusedItem.Index].SubItems[0].Text;

                        FileInfo fi = new FileInfo(file);
                        txt_CIPLPartner_File.Text = txt_Temp_Address.Text + @"\" + fi.Name;
                        txt_CIPLPartner_F_Name.Text = fi.Name;

                        //===== Image Upload
                        saveDocument_Image(txt_B_REF_No.Text.Trim());
                        //=====
                        cmd_Search_Click(null, null);
                    }
                }
            }
            else
            {
                XtraMessageBox.Show("등록된 문서가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_CNTR_Insert_Click(object sender, EventArgs e)
        {
            grd_CNTR_View.AddNewRow();
        }

        private void cmd_Truck_Data_Click(object sender, EventArgs e)
        {
            int iRowHandle;
            string sT_W;

            //=====
            GridClear();

            //===== 컨테이너 정보 - 웹 트럭 정보에서 가져오기
            dr_1 = f_web_truck_trans_info.get_Truck_Trans(txt_B_REF_No.Text.Trim());
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    grd_CNTR_View.AddNewRow();
                    iRowHandle = grd_CNTR_View.GetRowHandle(grd_CNTR_View.DataRowCount);

                    sT_W = dr_1["T_W"].ToString().Trim();
                    if (sT_W != "")
                    {
                        if (char.IsDigit(sT_W, 0))
                            sT_W = string.Format("{0:#,##0.##}", double.Parse(sT_W));
                    }
                    grd_CNTR_View.SetRowCellValue(iRowHandle, grd_CNTR_View.Columns["cntr_no"], dr_1["CNTR_NO"].ToString().Trim());
                    grd_CNTR_View.SetRowCellValue(iRowHandle, grd_CNTR_View.Columns["seal_no"], dr_1["SEAL_NO"].ToString().Trim());
                    grd_CNTR_View.SetRowCellValue(iRowHandle, grd_CNTR_View.Columns["t_w"], sT_W);
                    grd_CNTR_View.SetRowCellValue(iRowHandle, grd_CNTR_View.Columns["color"], "red");
                }
            }
            dr_1.Close();
            grd_CNTR_View.RefreshData();
            Application.DoEvents();
        }

        private void grd_CNTR_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            string sFont_Color_Check;

            //=====
            sFont_Color_Check = grd_CNTR_View.GetRowCellDisplayText(e.RowHandle, "color").Trim();
            if (sFont_Color_Check == "red")
            {
                e.Appearance.ForeColor = Color.FromArgb(192, 0, 0);
            }
            else            
            {
                e.Appearance.ForeColor = Color.FromArgb(32, 31, 53);
            }
        }

        private void cmd_CIPLOnly_Img_Click(object sender, EventArgs e)
        {
            view_Image("CI/PL", txt_B_REF_No.Text.Trim());
        }

        private void cmd_CIPLPartner_Img_Click(object sender, EventArgs e)
        {
            view_Image("CIPLPartner", txt_B_REF_No.Text.Trim());
        }

        private void cmd_MBLD_Img_Click(object sender, EventArgs e)
        {
            view_Image("MBLD", txt_B_REF_No.Text.Trim());
        }

        private void cmd_MBLF_Img_Click(object sender, EventArgs e)
        {
            view_Image("MBLF", txt_B_REF_No.Text.Trim());
        }

        private void cmd_SR_Img_Click(object sender, EventArgs e)
        {
            view_Image("S/R", txt_B_REF_No.Text.Trim());
        }

        private void cmd_Customs_Img_Click(object sender, EventArgs e)
        {
            view_Image("CUSTOMS", txt_B_REF_No.Text.Trim());
        }

        private void cmd_Customs2_Img_Click(object sender, EventArgs e)
        {
            view_Image("CUSTOMS2", txt_B_REF_No.Text.Trim());
        }

        private void cmd_SR_Creation_Img_Click(object sender, EventArgs e)
        {
            DialogResult sYesNo = XtraMessageBox.Show("Create S/R document?...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            string sResult;
            string sCIPL_DIR, s_New_CIPL_File_Name, sSourceFile, sDestFile;
            int iFile_Number;

            string sCIPL_DOC_Dir = "", sCIPL_DOC_Name = "";
            string sCustoms_DOC_Dir = "", sCustoms_DOC_Name = "";
            string sCustoms2_DOC_Dir = "", sCustoms2_DOC_Name = "";

            string sCIPLOnly_DOC_Dir = "", sCIPLOnly_DOC_Name = "";
            string sMBLD_DOC_Dir = "", sMBLD_DOC_Name = "";
            string sMBLF_DOC_Dir = "", sMBLF_DOC_Name = "";

            string sDocument_Dir = "";

            //=====
            if (txt_B_REF_No.Text == "" || txt_Cust_Name.Text == "") return;

            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();


            PdfDocument outputDocument = new PdfDocument();

            //=====
            SqlDataReader dr_1 = null;
            dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                sCIPL_DOC_Dir = dr_1["cipl_dir"].ToString();
                sCIPL_DOC_Name = dr_1["cipl_f_name"].ToString();
                sCIPLOnly_DOC_Dir = dr_1["ciplonly_dir"].ToString();
                sCIPLOnly_DOC_Name = dr_1["ciplonly_f_name"].ToString();
                sMBLD_DOC_Dir = dr_1["mbld_dir"].ToString();
                sMBLD_DOC_Name = dr_1["mbld_f_name"].ToString();
                sMBLF_DOC_Dir = dr_1["mblf_dir"].ToString();
                sMBLF_DOC_Name = dr_1["mblf_f_name"].ToString();
                sCustoms_DOC_Dir = dr_1["customs_dir"].ToString();
                sCustoms_DOC_Name = dr_1["customs_f_name"].ToString();
                sCustoms2_DOC_Dir = dr_1["customs2_dir"].ToString();
                sCustoms2_DOC_Name = dr_1["customs2_f_name"].ToString();
            }
            dr_1.Close();

            //===== SR문서가 존재하면 삭제 후 진행
            if (sCIPL_DOC_Dir != "" && sCIPL_DOC_Name != "")
            {
                //=====                
                if (File.Exists(sDocument_Path + sCIPL_DOC_Dir + @"\" + sCIPL_DOC_Name) == true)
                {
                    File.Delete(sDocument_Path + sCIPL_DOC_Dir + @"\" + sCIPL_DOC_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CP"); Application.DoEvents();
            }


            if (chk_Booking_Img.Checked == true)
            {
                make_Print_PDF("PDF_Merge");
                PdfDocument inputDocument1 = PdfReader.Open("C:/OMS/TEMP/Booking_Temp.pdf", PdfDocumentOpenMode.Import);
                CopyPages(inputDocument1, outputDocument);
            }

            if (chk_CIPLOnly_Img.Checked == true)
            {
                sDocument_Dir = sDocument_Path + sCIPLOnly_DOC_Dir + @"\";

                try
                {
                    PdfDocument inputDocument2 = PdfReader.Open(sDocument_Dir + sCIPLOnly_DOC_Name, PdfDocumentOpenMode.Import);
                    CopyPages(inputDocument2, outputDocument);
                }
                catch (Exception)
                {
                    SplashScreenManager.CloseForm(false);
                    Cursor.Current = Cursors.Default; Application.DoEvents();
                    XtraMessageBox.Show("CI/PL 문서에 이상이 있어 SR문서 생성 불가.\nCI/PL문서를 PDF인쇄기능으로 다시 만들어\n업로드 한 후 SR문서를 생성하세요!  ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                                
                
            }

            if (chk_MBLD_Img.Checked == true)
            {
                sDocument_Dir = sDocument_Path + sMBLD_DOC_Dir + @"\";
                PdfDocument inputDocument3 = PdfReader.Open(sDocument_Dir + sMBLD_DOC_Name, PdfDocumentOpenMode.Import);
                CopyPages(inputDocument3, outputDocument);
            }

            if (chk_MBLF_Img.Checked == true)
            {
                sDocument_Dir = sDocument_Path + sMBLF_DOC_Dir + @"\";
                PdfDocument inputDocument4 = PdfReader.Open(sDocument_Dir + sMBLF_DOC_Name, PdfDocumentOpenMode.Import);
                CopyPages(inputDocument4, outputDocument);
            }

            if (chk_Customs_Img.Checked == true)
            {
                sDocument_Dir = sDocument_Path + sCustoms_DOC_Dir + @"\";
                PdfDocument inputDocument5 = PdfReader.Open(sDocument_Dir + sCustoms_DOC_Name, PdfDocumentOpenMode.Import);
                CopyPages(inputDocument5, outputDocument);
            }

            if (chk_Customs2_Img.Checked == true)
            {
                sDocument_Dir = sDocument_Path + sCustoms2_DOC_Dir + @"\";
                PdfDocument inputDocument6 = PdfReader.Open(sDocument_Dir + sCustoms2_DOC_Name, PdfDocumentOpenMode.Import);
                CopyPages(inputDocument6, outputDocument);
            }

            //===== 병합된 파일 생성
            const string filename = "C:/OMS/TEMP/SR_Temp.pdf";
            outputDocument.Save(filename);

            //===== 병합된 파일 서버에 업로드 [ S/R ]                        
            sCIPL_DIR = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
            s_New_CIPL_File_Name = "SR_" + txt_B_REF_No.Text.Trim() + ".pdf";
            sSourceFile = "C:/OMS/TEMP/SR_Temp.pdf";
            sDocument_Dir = sDocument_Path + sCIPL_DIR;
            sDestFile = sDocument_Dir + @"\" + s_New_CIPL_File_Name;

            //===== 중복 파일명인 경우 파일명 수정
            iFile_Number = 1;
            while (File.Exists(sDestFile))
            {
                sDestFile = sDocument_Dir + @"\" + "SR_" + iFile_Number.ToString() + txt_B_REF_No.Text.Trim() + ".pdf";
                s_New_CIPL_File_Name = "SR_" + iFile_Number.ToString() + txt_B_REF_No.Text.Trim() + ".pdf";
                iFile_Number++;
            }

            File.Copy(sSourceFile, sDestFile, true);

            //===== Save Booking CIPL
            sResult = f_om_booking.update_Booking_CIPL(txt_B_REF_No.Text.Trim(), sCIPL_DIR, s_New_CIPL_File_Name);

            //===== Backup Office 직원에게 비즈톡 전송
            if (chk_Back_Office_Input.Checked == true)
                cmd_vietnam_Biz_Send_Click(null, null);

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();

            //=====
            cmd_Search_Click(null, null);
        }

        private void chk_CIPLOnly_Img_CheckedChanged(object sender, EventArgs e)
        {
            if (chk_Booking_Img.Checked == true || chk_CIPLOnly_Img.Checked == true || chk_MBLD_Img.Checked == true || chk_MBLF_Img.Checked == true || chk_Customs_Img.Checked == true || chk_Customs2_Img.Checked == true)
                cmd_SR_Creation_Img.Enabled = true;
            else
                cmd_SR_Creation_Img.Enabled = false;
        }

        private void chk_MBLD_Img_CheckedChanged(object sender, EventArgs e)
        {
            if (chk_Booking_Img.Checked == true || chk_CIPLOnly_Img.Checked == true || chk_MBLD_Img.Checked == true || chk_MBLF_Img.Checked == true || chk_Customs_Img.Checked == true || chk_Customs2_Img.Checked == true)
                cmd_SR_Creation_Img.Enabled = true;
            else
                cmd_SR_Creation_Img.Enabled = false;
        }

        private void chk_MBLF_Img_CheckedChanged(object sender, EventArgs e)
        {
            if (chk_Booking_Img.Checked == true || chk_CIPLOnly_Img.Checked == true || chk_MBLD_Img.Checked == true || chk_MBLF_Img.Checked == true || chk_Customs_Img.Checked == true || chk_Customs2_Img.Checked == true)
                cmd_SR_Creation_Img.Enabled = true;
            else
                cmd_SR_Creation_Img.Enabled = false;
        }

        private void chk_Customs_Img_CheckedChanged(object sender, EventArgs e)
        {
            if (chk_Booking_Img.Checked == true || chk_CIPLOnly_Img.Checked == true || chk_MBLD_Img.Checked == true || chk_MBLF_Img.Checked == true || chk_Customs_Img.Checked == true || chk_Customs2_Img.Checked == true)
                cmd_SR_Creation_Img.Enabled = true;
            else
                cmd_SR_Creation_Img.Enabled = false;
        }

        private void chk_Customs2_Img_CheckedChanged(object sender, EventArgs e)
        {
            if (chk_Booking_Img.Checked == true || chk_CIPLOnly_Img.Checked == true || chk_MBLD_Img.Checked == true || chk_MBLF_Img.Checked == true || chk_Customs_Img.Checked == true || chk_Customs2_Img.Checked == true)
                cmd_SR_Creation_Img.Enabled = true;
            else
                cmd_SR_Creation_Img.Enabled = false;
        }

        private void chk_Booking_Img_CheckedChanged(object sender, EventArgs e)
        {
            if (chk_Booking_Img.Checked == true || chk_CIPLOnly_Img.Checked == true || chk_MBLD_Img.Checked == true || chk_MBLF_Img.Checked == true || chk_Customs_Img.Checked == true || chk_Customs2_Img.Checked == true)
                cmd_SR_Creation_Img.Enabled = true;
            else
                cmd_SR_Creation_Img.Enabled = false;
        }

        private void listView1_ColumnClick(object sender, ColumnClickEventArgs e)
        {
            //using ListViewColumSortDLL; 
            //참조 추가 Service References 폴더 : ListViewColumSortDLL.dll

            //if (e.Column == 0)
            //{ // 0번 칼럼: 숫자 정렬

            //    ItemSort.sort(listView1, e, true);
            //}
            //else if (e.Column == 1)
            //{ // 1번 칼럼: 문자 정렬
            //    ItemSort.sort(listView1, e, false);
            //}
            //else
            //{ // 그 외 칼럼: 문자 정렬
            //    ItemSort.sort(listView1, e, false);
            //}

            ItemSort.sort(listView1, e, false);
        }

        private void cmd_Truck_Order_BizTalk_Click(object sender, EventArgs e)
        {
            string sqlText = "", sContens = "", sETA = "", sATA = "", sResult = "", sSubject = "";
            string sStart_Area = "", sEnd_Area = "", sURL = "";           

            //===== 트럭업체로 픽업 요청 메일 발송
           
            if (txt_Truck_PIC_Mobile.Text == "")
            {
                dr_1.Close();
                XtraMessageBox.Show("Trucker 휴대폰 번호가 존재하지 않습니다.   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }                      
          
            sSubject = "[" + txt_B_REF_No.Text.Trim() + " / 포맨, " + txt_Truck_Name.Text.Trim() + "] " + dtm_Pickup_TM.Text + " 픽업 / ";

            if (txt_Place_Addr.Text.Trim() != "")
            {
                sStart_Area = txt_Place_Addr.Text.Substring(0, txt_Place_Addr.Text.IndexOf(" ") - 1);
            }
            else
            {
                sStart_Area = pop_UP.Text.Trim();
            }

            if (txt_Bring_Addr.Text.Trim() != "")
            {
                sEnd_Area = txt_Bring_Addr.Text.Substring(0, txt_Bring_Addr.Text.IndexOf(" ") - 1);
            }
            else
            {
                sEnd_Area = pop_Down.Text.Trim();
            }

            sSubject = sSubject + sStart_Area + " - " + sEnd_Area + " 배차 / ";

            if (rad_FCL.Checked == true)
                sSubject = sSubject + "FCL / ";
            else
                sSubject = sSubject + "LCL / ";

            sSubject = sSubject + txt_Cust_Name.Text.Trim() + " / ";

            sSubject = sSubject + "POD : " + txt_POD_Name.Text.Trim() + " / ";

            sSubject = sSubject + "ETD : " + dtm_Port_1_ETD.Text.Trim();


            //=====          
            sContens = sContens + " 안녕하십니까? \n 포맨해운항공 " + txt_FM_CS_Name.Text + "입니다. \n\n";
            sContens = sContens + " 아래 픽업 요청 정보를 확인해주세요. \n\n";



            sContens = sContens + " ▶ 픽업 요청일 : " + dtm_Pickup_TM.Text + " " + txt_Pickup_Time.Text + "\n\n";

            sContens = sContens + " ▶ 픽업지 정보 \n";
            sContens = sContens + "  - 업체명 : " + txt_Up_Name.Text + "\n";
            sContens = sContens + "  - 주소 : " + txt_Place_Addr.Text + "\n";
            sContens = sContens + "  - 담당자명 : " + txt_Place_PIC.Text + "\n";
            sContens = sContens + "  - 담당자 연락처 : " + txt_Place_TEL.Text + "\n";

            sContens = sContens + " ▶ 하차지 정보 \n";
            sContens = sContens + "  - 업체명 : " + txt_Down_Name.Text + "\n";
            sContens = sContens + "  - 주소 : " + txt_Bring_Addr.Text + "\n";
            sContens = sContens + "  - 담당자명 : " + txt_Bring_PIC.Text + "\n";
            sContens = sContens + "  - 담당자 연락처 : " + txt_Bring_TEL.Text + "\n\n";

            sContens = sContens + " ▶ 화물 정보 \n";
            sContens = sContens + "  - 화주명 : " + txt_Cust_Name.Text + "\n";
            sContens = sContens + "  - 선사 : " + txt_Carr_Name.Text + "\n";
            sContens = sContens + "  - 부킹넘버 : " + txt_Booking_No.Text.Trim() + "\n";
            sContens = sContens + "  - POL/POD : " + txt_POL_Name.Text.Trim() + " / " + txt_POD_Name.Text.Trim() + "\n";
            sContens = sContens + "  - Vessel/Voyage : " + txt_Vessel.Text.Trim() + " / " + txt_Voyage.Text.Trim() + "\n";
            sContens = sContens + "  - ETD : " + dtm_Port_1_ETD.Text.Trim() + "\n";
            if (rad_FCL.Checked == true)
                sContens = sContens + "  - 규격/수량 : " + txt_CNTR_QTY.Text + "\n";
            else
                sContens = sContens + "  - 규격/수량 : " + txt_PKG_QTY.Text + " " + cbo_UNIT.Text + "\n";
            sContens = sContens + "  - 중량 : " + txt_G_WT.Text + " KGS\n";
            sContens = sContens + "  - Remark \n";
            sContens = sContens + " " + mom_Remark.Text.Replace("\r\n", "\n ");

            sContens = sContens + "\n\n내용 확인 하신 후 아래 [픽업정보확인] 버튼을 눌러주세요.";
            sContens = sContens + "\n감사합니다. ";


            //== 실제 (New Network) ======= 넥사크로 글로벌 변수 설정에 오류가 있어 기존 글로벌 변수를 그대로 사용 (gv_Search_Data, gv_Cust_Name, gv_Bound)
            sURL = "픽업 정보 확인^WL^" +
                   "http://M.FMOLS.CO.KR//QuickView_param.html?formname=Frame\\frmKakao_BizTalk.xfdl&gv_Search_Data=" + txt_B_REF_No.Text.Trim() +
                   "&gv_Cust_Name=" + txt_Truck_Name.Text.Trim().Replace(" ", "") + "&gv_Bound=" + Common.comVarUser_Mobile.Replace("-","") +
                   "^" +
                   "http://M.FMOLS.CO.KR//QuickView_param.html?formname=Frame\\frmKakao_BizTalk.xfdl&gv_Search_Data=" + txt_B_REF_No.Text.Trim() +
                   "&gv_Cust_Name=" + txt_Truck_Name.Text.Trim().Replace(" ", "") + "&gv_Bound=" + Common.comVarUser_Mobile.Replace("-", "");


            //sURL = "픽업 정보 확인^WL^" +
            //       "http://M.FMOLS.CO.KR//QuickView_param.html?formname=Frame\\frmKakao_BizTalk.xfdl&gv_Search_Data=" + txt_B_REF_No.Text.Trim() +
            //       "&gv_Cust_Name=" + txt_Truck_Name.Text.Trim().Replace(" ","") + "&gv_Bound=01030298669" +
            //       "^" +
            //       "http://M.FMOLS.CO.KR//QuickView_param.html?formname=Frame\\frmKakao_BizTalk.xfdl&gv_Search_Data=" + txt_B_REF_No.Text.Trim() +
            //       "&gv_Cust_Name=" + txt_Truck_Name.Text.Trim().Replace(" ", "") + "&gv_Bound=01030298669";
                  


            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

            sResult = f_kakaotalk.save_KaKaoTalk_TruckOrder(txt_Truck_PIC_Mobile.Text.Trim().Replace("-",""), sContens, sURL,  "82");


            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();

          
        }




        // ## 소켓통신 start
        private void btn_push_Click(object sender, EventArgs e)
        {
            ConnectToServer();
            SendMessage();
        }


        private async void ConnectToServer()
        {
            tcpClient = new TcpClient();

            try
            {
                tcpClient.Connect("127.0.0.1", 8686); // 203.242.219.180 127.0.0.1
                Console.WriteLine("Connected to server.");

              //  await ReceiveMessages();
                

            }
            catch (Exception ex)
            {
                Console.WriteLine("Error connecting to server: " + ex.Message);
            }
        }
        private async Task ReceiveMessages()
        {
            try
            {
                //Console.WriteLine("Common.comVarUserDEPT = " + Common.comVarUserDEPT);
                if (Common.comVarUserDEPT != "71")
                {
                    return;
                }
                NetworkStream serverStream = tcpClient.GetStream();
                byte[] message = new byte[4096];
                int bytesRead;

                while (true)
                {
                    bytesRead = serverStream.Read(message, 0, 4096);

                    if (bytesRead == 0)
                        break;

                    string serverMessage = Encoding.UTF8.GetString(message, 0, bytesRead);

                    // UI 업데이트를 Invoke를 사용하여 UI 스레드에서 수행
                    this.Invoke((MethodInvoker)delegate
                    {
                        //Console.WriteLine("Received from server: " + serverMessage);
                    });
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error receiving message from server: " + ex.Message);
            }
        }


        private void SendMessage()
        {
            if (txt_B_REF_No.Text.ToString().Trim() == "")
            {
                return;
            }
            string sResult = "";
            if (tcpClient == null || !tcpClient.Connected)
            {
                Console.WriteLine("Not connected to server.");
                return;
            }

            try
            {
                NetworkStream clientStream = tcpClient.GetStream();
                byte[] message = Encoding.UTF8.GetBytes("PUSH:" + Common.comVarUserID + ":SO:" + txt_B_REF_No.Text.ToString().Trim());
                clientStream.Write(message, 0, message.Length);
                sResult = f_om_sales_sop.PushADD("PUSH:" + Common.comVarUserID + ":SO:" + txt_B_REF_No.Text.ToString().Trim());
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error sending message to server: " + ex.Message);
            }
        }

        private void frmClient_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (tcpClient != null && tcpClient.Connected)
                tcpClient.Close();
        }

       
        // ## 소켓통신 end
        

        


        


    }
}