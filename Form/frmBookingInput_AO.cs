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
using DevExpress.XtraSplashScreen;
using OMS.SQL;
using F_LOGIS_CODE.CommonA;
using OMS.Report;
using DevExpress.XtraReports.UI;
using DevExpress.XtraGrid.Columns;
using F_LOGIS_CODE.Form;
using System.IO;
using System.Net.Mail;

namespace OMS.Form
{
    public partial class frmBookingInput_AO : DevExpress.XtraEditors.XtraForm
    {
        //=====        
        string sDocument_Path = @"\\203.242.219.180\Document\";   //=== New Network

        Point PanelMouseDownLocation;

        DataTable dt_POPUP = new DataTable();
        DataTable dt_1 = new DataTable();
        DataTable _tbl = new DataTable();

        SqlDataReader dr_1, dr_2;

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("SelectCheck", typeof(bool));
            _tbl.Columns.Add("FRT_NAME", typeof(string));
            _tbl.Columns.Add("FRT_CODE", typeof(string));
            _tbl.Columns.Add("B_CURR", typeof(string));
            _tbl.Columns.Add("BUYING", typeof(string));
            _tbl.Columns.Add("S_CURR", typeof(string));
            _tbl.Columns.Add("SELLING", typeof(string));
            _tbl.Columns.Add("UNIT", typeof(string));

            return _tbl;
        }

        public frmBookingInput_AO()
        {
            InitializeComponent();

            // 초기화
            grd_FRT.DataSource = CreateTable();
        }

        // Properties Popup
        private void pop_CUST_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "CUSTOMER");
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_kname";
            grd_Help2.DataSource = dt_POPUP;

            lbl_Title2.Text = "[ CUSTOMER CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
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
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_kname";
            grd_Help2.DataSource = dt_POPUP;

            lbl_Title2.Text = "[ CONSIGNEE CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void pop_Agent_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "AGENT");
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_ename";
            grd_Help2.DataSource = dt_POPUP;

            lbl_Title2.Text = "[ POD AGENT CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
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
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_kname";
            grd_Help2.DataSource = dt_POPUP;

            lbl_Title2.Text = "[ TRUCKER CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void pop_Truck_PIC_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_cust_1.get_Full_CUST1(pop_Truck.Text.Trim());
            grd_Help3_View.Columns[0].FieldName = "seq";
            grd_Help3_View.Columns[1].FieldName = "pic_name";
            grd_Help3_View.Columns[2].FieldName = "pic_mail";
            grd_Help3.DataSource = dt_POPUP;

            lbl_Truck_Title.Text = "[ TRUCKER PIC CODE ]";
            txt_Truck_DESC.Text = "";
            txt_Truck_DESC.Focus();
        }

        private void pop_Clearance_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "CLEARANCE");
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_kname";
            grd_Help2.DataSource = dt_POPUP;

            lbl_Title2.Text = "[ CLEARANCE CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void pop_Insurance_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "INSURANCE");
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_kname";
            grd_Help2.DataSource = dt_POPUP;

            lbl_Title2.Text = "[ INSURANCE CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void pop_POL_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ POL AIR PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_POD_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ POD AIR PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Carr_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "CARRIER");

            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_ename";
            grd_Help2.DataSource = dt_POPUP;

            lbl_Title2.Text = "[ CARRIER CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }
        private void pop_Packing_Properties_Popup(object sender, EventArgs e)
        {

        }

        private void pop_CoLoad_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "CO-LOAD");
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_ename";
            grd_Help2.DataSource = dt_POPUP;

            lbl_Title2.Text = "[ CONSOL CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void pop_Down_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_shed.get_Full_Shed();
            grd_Help1_View.Columns[0].FieldName = "shed_id";
            grd_Help1_View.Columns[1].FieldName = "shed_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ DOWN PLACE CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Port_1_From_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ FROM AIR PORT 1 CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Port_1_To_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ TO AIR PORT 1 CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Port_2_From_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ FROM AIR PORT 2 CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Port_2_To_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ TO AIR PORT 2 CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Port_3_From_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ FROM AIR PORT 3 CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Port_3_To_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ TO AIR PORT 3 CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Final_D_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ FINAL DESTINATION CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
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
        }

        private void cbo_FRT_Name_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {
            //=====
            dr_1 = f_om_basic_freight.get_Basic_Freight("A", cbo_FRT_Name.Text);

            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_FRT_Code.Text = dr_1["FRT_CODE"].ToString();
                cbo_B_CURR.Focus();
            }
            dr_1.Close();
        }


        // ENTER
        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help2;
        }

        private void pop_PIC_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_PIC_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Cnee_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cnee.Properties.PopupControl = pop_Help2;
        }

        private void pop_POD_Agent_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POD_Agent.Properties.PopupControl = pop_Help2;
        }

        private void pop_UP_Enter(object sender, EventArgs e)
        {
            //=====
            pop_UP.Properties.PopupControl = pop_Help1;
        }

        private void pop_Truck_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Truck.Properties.PopupControl = pop_Help2;
        }

        private void pop_Truck_PIC_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Truck_PIC_ID.Properties.PopupControl = pop_Help3;
        }

        private void pop_Packing_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Packing.Properties.PopupControl = pop_Help1;
        }

        private void pop_Clearance_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Clearance.Properties.PopupControl = pop_Help2;
        }

        private void pop_Insurance_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Insurance.Properties.PopupControl = pop_Help2;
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

        private void pop_Carr_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Carr.Properties.PopupControl = pop_Help2;
        }

        private void pop_CoLoad_Enter(object sender, EventArgs e)
        {
            //=====
            pop_CoLoad.Properties.PopupControl = pop_Help2;
        }

        private void pop_Down_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Down.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_1_From_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_1_From.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_1_To_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_1_To.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_2_From_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_2_From.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_2_To_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_2_To.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_3_From_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_3_From.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_3_To_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_3_To.Properties.PopupControl = pop_Help1;
        }

        private void pop_Final_D_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Final_D.Properties.PopupControl = pop_Help1;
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

            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";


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

            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";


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
                if (dt_POPUP.Rows[0]["SHED_CODE"].ToString().Trim() != "SHIPPER")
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

            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";


            dt_POPUP.Dispose();
        }

        private void pop_Truck_PIC_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Truck_PIC_ID.Text == "")
            {
                txt_Truck_PIC_Name.Text = "";
                txt_Truck_PIC_Email.Text = "";
                //pop_Clearance.Focus();
                return;
            }

            //=====
            dt_POPUP = f_co_cust_1.get_SEQ_CUST1(pop_Truck.Text.Trim(), pop_Truck_PIC_ID.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Truck_PIC_Name.Text = dt_POPUP.Rows[0]["PIC_NAME"].ToString();
                txt_Truck_PIC_Email.Text = dt_POPUP.Rows[0]["PIC_MAIL"].ToString();
                //pop_Clearance.Focus();
            }
            else
            {
                XtraMessageBox.Show("Trucker PIC Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Truck_PIC_ID.Text = "";
                txt_Truck_PIC_Name.Text = "";
                txt_Truck_PIC_Email.Text = "";
                //pop_Truck.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_Packing_Leave(object sender, EventArgs e)
        {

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

            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";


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

            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";


            dt_POPUP.Dispose();
        }

        private void pop_POL_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POL.Text == "") { txt_POL_Name.Text = ""; return; }

            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port(pop_POL.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_POL_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();

                pop_Port_1_From.Text = pop_POL.Text;
                txt_Port_1_From_Name.Text = txt_POL_Name.Text;

                //txt_Vessel.Focus();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_POL.Text = "";
                txt_POL_Name.Text = "";
                //pop_POL.Focus();
            }
        }

        private void pop_POD_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POD.Text == "") { txt_POD_Name.Text = ""; return; }

            dt_POPUP = f_co_air_port.get_AIR_Port(pop_POD.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_POD_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();
                pop_Port_1_To.Text = pop_POD.Text;
                txt_Port_1_To_Name.Text = txt_POD_Name.Text;
                //pop_Carr.Focus();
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

            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";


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

            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";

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

        private void pop_Port_1_From_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_1_From.Text == "")
            {
                txt_Port_1_From_Name.Text = "";
                //pop_Port_1_To.Focus();
                return;
            }

            dt_POPUP = f_co_air_port.get_AIR_Port(pop_Port_1_From.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Port_1_From_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();
                //pop_Port_1_To.Focus();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Port_1_From.Text = "";
                txt_Port_1_From_Name.Text = "";
                //pop_Port_1_From.Focus();
            }
            dt_POPUP.Dispose();

        }

        private void pop_Port_1_To_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_1_To.Text == "")
            {
                txt_Port_1_To_Name.Text = "";
                //dtm_Port_1_ETD.Focus();
                return;
            }

            dt_POPUP = f_co_air_port.get_AIR_Port(pop_Port_1_To.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Port_1_To_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();
                //txt_Port_1_FLTNo.Focus();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Port_1_To.Text = "";
                txt_Port_1_To_Name.Text = "";
                //pop_Port_1_To.Focus();
            }
            dt_POPUP.Dispose();

        }

        private void pop_Port_2_From_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_2_From.Text == "")
            {
                txt_Port_2_From_Name.Text = "";
                //pop_Port_2_To.Focus();
                return;
            }

            dt_POPUP = f_co_air_port.get_AIR_Port(pop_Port_2_From.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Port_2_From_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();
                //pop_Port_2_To.Focus();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Port_2_From.Text = "";
                txt_Port_2_From_Name.Text = "";
                //pop_Port_2_From.Focus();
            }

            dt_POPUP.Dispose();
        }

        private void pop_Port_2_To_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_2_To.Text == "")
            {
                txt_Port_2_To_Name.Text = "";
                //dtm_Port_2_ETD.Focus();
                return;
            }

            dt_POPUP = f_co_air_port.get_AIR_Port(pop_Port_2_To.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Port_2_To_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();
                //txt_Port_2_FLTNo.Focus();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Port_2_To.Text = "";
                txt_Port_2_To_Name.Text = "";
                //pop_Port_2_To.Focus();
            }

            dt_POPUP.Dispose();

        }

        private void pop_Port_3_From_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_3_From.Text == "")
            {
                txt_Port_3_From_Name.Text = "";
                //pop_Port_3_To.Focus();
                return;
            }

            dt_POPUP = f_co_air_port.get_AIR_Port(pop_Port_3_From.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Port_3_From_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();
                //pop_Port_3_To.Focus();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Port_3_From.Text = "";
                txt_Port_3_From_Name.Text = "";
                //pop_Port_3_From.Focus();
            }

            dt_POPUP.Dispose();
        }

        private void pop_Port_3_To_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_3_To.Text == "")
            {
                txt_Port_3_To_Name.Text = "";
                //dtm_Port_3_ETD.Focus();
                return;
            }

            dt_POPUP = f_co_air_port.get_AIR_Port(pop_Port_3_To.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Port_3_To_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();
                //txt_Port_1_FLTNo.Focus();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Port_3_To.Text = "";
                txt_Port_3_To_Name.Text = "";
                //pop_Port_3_To.Focus();
            }

            dt_POPUP.Dispose();
        }

        private void pop_Final_D_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Final_D.Text == "")
            {
                txt_Final_D_Name.Text = "";
                //dtm_Port_3_ETD.Focus();
                return;
            }

            dt_POPUP = f_co_air_port.get_AIR_Port(pop_Final_D.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Final_D_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();
                //txt_Port_1_FLTNo.Focus();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Final_D.Text = "";
                txt_Final_D_Name.Text = "";
                //pop_Port_3_To.Focus();
            }

            dt_POPUP.Dispose();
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

        private void display_1_Job_Process_Check(string sArg_CUST_ID)
        {
            //=====
            string sCustoms_Check, sCustoms_Name;
            string sTruck_Arrangement_Check, sTruck_Arrangement_Name;
            string sInsu_Check, sInsu_Name;
            string sPacking_Check, sPacking_Name;
            string sMail_1_Check;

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

                    //===== Mail 1
                    sMail_1_Check = dr_1["mail_1_chk"].ToString().Trim();
                    if (sMail_1_Check == "Y")
                        chk_Mail_1.Checked = true;
                    else
                        chk_Mail_1.Checked = false;

                    txt_Mail_1.Text = "";
                    cmd_Mail_1.Text = "Action";
                    cmd_Mail_1.Image = OMS.Properties.Resources.red_ball;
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

            chk_Packing.Checked = true;
            txt_Packing.Text = "";
            cmd_Packing.Text = "Action";
            cmd_Packing.Image = OMS.Properties.Resources.red_ball;

            chk_Mail_1.Checked = true;
            txt_Mail_1.Text = "";
            cmd_Mail_1.Text = "Action";
            cmd_Mail_1.Image = OMS.Properties.Resources.red_ball;
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ POL AIR PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD AIR PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CUSTOMER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ CUSTOMER PIC CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CONSIGNEE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ POD AGENT CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    //case "[ UP PLACE CODE ]": { search_Code_Grid_View("SHED_ID LIKE", "SHED_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ SHED UP CODE ]":
                        {
                            search_Code_Grid_View("SHED_ID LIKE", "SHED_NAME LIKE", "", txt_DESC.Text.Trim(), "FIVE");
                            break;
                        }
                    case "[ TRUCKER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ TRUCKER PIC CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CLEARANCE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ INSURANCE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ DEPARTURE PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ ARRIVAL PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CARRIER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ CONSOL CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ DOWN PLACE CODE ]": { search_Code_Grid_View("SHED_ID LIKE", "SHED_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ FROM AIR PORT 1 CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ TO AIR PORT 1 CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ FROM AIR PORT 2 CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ TO AIR PORT 2 CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ FROM AIR PORT 3 CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ TO AIR PORT 3 CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ FINAL DESTINATION CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ ITEM CODE ]": { search_Code_Grid_View("ITEM_ID LIKE", "ITEM_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ SALES USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ CS PIC USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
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
            string sCode = "";

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_Help1_View.FocusedRowHandle;
            if (rowHandle >= 0)
                sCode = grd_Help1_View.GetRowCellValue(rowHandle, col_CODE1).ToString().Trim();

            //=====
            switch (lbl_Title.Text.Trim())
            {
                case "[ POL AIR PORT CODE ]": { pop_POL.Text = sCode; break; }
                case "[ POD AIR PORT CODE ]": { pop_POD.Text = sCode; break; }
                case "[ CUSTOMER CODE ]": { pop_Cust_ID.Text = sCode; break; }
                case "[ CUSTOMER PIC CODE ]": { pop_PIC_ID.Text = sCode; break; }
                case "[ CONSIGNEE CODE ]": { pop_Cnee.Text = sCode; break; }
                case "[ POD AGENT CODE ]": { pop_POD_Agent.Text = sCode; break; }
                //case "[ UP PLACE CODE ]": { pop_UP.Text = sCode; break; }
                case "[ SHED UP CODE ]": { pop_UP.Text = sCode; break; }
                case "[ TRUCKER CODE ]": { pop_Truck.Text = sCode; break; }
                case "[ TRUCKER PIC CODE ]": { pop_Truck_PIC_ID.Text = sCode; break; }
                case "[ CLEARANCE CODE ]": { pop_Clearance.Text = sCode; break; }
                case "[ INSURANCE CODE ]": { pop_Insurance.Text = sCode; break; }
                case "[ DEPARTURE PORT CODE ]": { pop_POL.Text = sCode; break; }
                case "[ ARRIVAL PORT CODE ]": { pop_POD.Text = sCode; break; }
                case "[ CARRIER CODE ]": { pop_Carr.Text = sCode; break; }
                case "[ CONSOL CODE ]": { pop_CoLoad.Text = sCode; break; }
                case "[ DOWN PLACE CODE ]": { pop_Down.Text = sCode; break; }
                case "[ FROM AIR PORT 1 CODE ]": { pop_Port_1_From.Text = sCode; break; }
                case "[ TO AIR PORT 1 CODE ]": { pop_Port_1_To.Text = sCode; break; }
                case "[ FROM AIR PORT 2 CODE ]": { pop_Port_2_From.Text = sCode; break; }
                case "[ TO AIR PORT 2 CODE ]": { pop_Port_2_To.Text = sCode; break; }
                case "[ FROM AIR PORT 3 CODE ]": { pop_Port_3_From.Text = sCode; break; }
                case "[ TO AIR PORT 3 CODE ]": { pop_Port_3_To.Text = sCode; break; }
                case "[ FINAL DESTINATION CODE ]": { pop_Final_D.Text = sCode; break; }
                case "[ ITEM CODE ]": { pop_Item.Text = sCode; break; }
                case "[ SALES USER CODE ]": { pop_FM_Sales.Text = sCode; break; }
                case "[ CS PIC USER CODE ]": { pop_FM_CS.Text = sCode; break; }
            }

            //=====
            cmd_Close1_Click(null, null);

            //=====
            Cursor.Current = Cursors.Default;

        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.ClosePopup();
            pop_PIC_ID.ClosePopup();
            pop_Cnee.ClosePopup();
            pop_POD_Agent.ClosePopup();
            pop_UP.ClosePopup();
            pop_Truck.ClosePopup();
            pop_Truck_PIC_ID.ClosePopup();
            pop_Clearance.ClosePopup();
            pop_Insurance.ClosePopup();
            pop_POL.ClosePopup();
            pop_POD.ClosePopup();
            pop_Carr.ClosePopup();
            pop_CoLoad.ClosePopup();
            pop_Down.ClosePopup();
            pop_Port_1_From.ClosePopup();
            pop_Port_1_To.ClosePopup();
            pop_Port_2_From.ClosePopup();
            pop_Port_2_To.ClosePopup();
            pop_Port_3_From.ClosePopup();
            pop_Port_3_To.ClosePopup();
            pop_Final_D.ClosePopup();
            pop_Item.ClosePopup();
            pop_FM_Sales.ClosePopup();
            pop_FM_CS.ClosePopup();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sB_REF_No = "", sTemp = "", sClose_Flag = "";
            string sBuying = "", sSelling = "", sReason_Exist = "";

            //=====
            sB_REF_No = txt_B_REF_No.Text.Trim();

            //=====
            if (sB_REF_No == "") return;

            //=====
            DataTable dt_Search = new DataTable();
            DataTable dt_MASTER_DETAIL = new DataTable();
            DataTable dt_HOUSE_DETAIL = new DataTable();
            SqlDataReader dr_master_list = null;

            //===== Form Clear
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

            frmBooking_Clear();

            //=====
            dt_Search = f_om_booking.NEW_get_Booking(sB_REF_No, "A", "O");

            if (dt_Search.Rows.Count > 0)
            {
                txt_J_B_REF_No.Text = txt_B_REF_No.Text.Trim();

                //=====
                pop_Cust_ID.Text = dt_Search.Rows[0]["CUST_ID"].ToString().Trim();
                txt_Cust_Name.Text = dt_Search.Rows[0]["CUST_NAME"].ToString().Trim();

                txt_J_B_REF_No.Text = txt_B_REF_No.Text.Trim();
                txt_J_CUST_ID.Text = pop_Cust_ID.Text.Trim();
                txt_J_CUST_Name.Text = txt_Cust_Name.Text.Trim();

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

                //sResult = f_co_cust_5.get_Cust5(pop_Cust_ID.Text.Trim());
                //if (sResult == "Y") cmd_Caution.Visible = true;

                // master no
                //txt_MBL_No.Text = dt_Search.Rows[0]["MBL_NO"].ToString().Trim();
                cbo_MBL_No.Text = dt_Search.Rows[0]["MBL_NO"].ToString().Trim();

                //=====
                dt_HOUSE_DETAIL = f_om_booking.get_House_Detail(sB_REF_No);

                if (dt_HOUSE_DETAIL.Rows.Count > 0)
                {
                    for (int i = 0; i < dt_HOUSE_DETAIL.Rows.Count; i++)
                    {
                        cbo_HBL_No.Properties.Items.Add(dt_HOUSE_DETAIL.Rows[i]["HBL_NO"].ToString().Trim());
                    }
                    cbo_HBL_No.Text = dt_HOUSE_DETAIL.Rows[0]["HBL_NO"].ToString().Trim();
                }


                //===== Master B/L No 가져오기
                //dr_master_list = f_om_booking.get_Master_Detail(txt_J_B_REF_No.Text.Trim(), "A");
                //if (dr_master_list.HasRows)
                //{
                //    while (dr_master_list.Read())
                //    {
                //        if (dr_master_list["MBL_NO"].ToString().Trim() != null && dr_master_list["MBL_NO"].ToString().Trim() != "")
                //        {
                //            if (cbo_MBL_No.Text == "") cbo_MBL_No.Text = dr_master_list["MBL_NO"].ToString().Trim();
                //            cbo_MBL_No.Properties.Items.Add(dr_master_list["MBL_NO"].ToString().Trim());
                //        }
                //    }
                //}
                //dr_master_list.Close();
                //cbo_MBL_No.Properties.Items.Add("");

                //cbo_MBL_No_SelectedIndexChanged(null, null);

                //=====
                if (dt_Search.Rows[0]["DIRECT_BL"].ToString() == "Y")
                {
                    chk_Direct_BL.Checked = true;
                }
                else
                {
                    chk_Direct_BL.Checked = false;
                }

                //=====
                if (dt_Search.Rows[0]["DG_CARGO"].ToString() == "Y")
                {
                    chk_DG_Cargo.Checked = true;
                }
                else
                {
                    chk_DG_Cargo.Checked = false;
                }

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

                //=====
                txt_Target_Copy_Bl_No.Text = dt_Search.Rows[0]["HBL_NO_TARGET"].ToString().Trim();

                pop_PIC_ID.Text = dt_Search.Rows[0]["CUST_PIC_ID"].ToString().Trim();
                txt_PIC_Name.Text = dt_Search.Rows[0]["CUST_PIC_NAME"].ToString().Trim();
                txt_Cust_TEL.Text = dt_Search.Rows[0]["CUST_TEL"].ToString().Trim();
                txt_Cust_FAX.Text = dt_Search.Rows[0]["CUST_FAX"].ToString().Trim();
                txt_Cust_EMail.Text = dt_Search.Rows[0]["CUST_EMAIL"].ToString().Trim();

                //=====
                pop_Cnee.Text = dt_Search.Rows[0]["CNEE_CODE"].ToString().Trim();
                txt_Cnee_Name.Text = dt_Search.Rows[0]["CNEE_NAME"].ToString().Trim();

                //=====
                pop_POD_Agent.Text = dt_Search.Rows[0]["AGENT_CODE"].ToString().Trim();
                txt_Agent_POD_Name.Text = dt_Search.Rows[0]["AGENT_NAME"].ToString().Trim();

                //=====
                sTemp = dt_Search.Rows[0]["PICKUP_TM"].ToString().Trim();
                if (sTemp != "")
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

                //=====
                pop_UP.Text = dt_Search.Rows[0]["UP_CODE"].ToString().Trim();
                txt_Up_Name.Text = dt_Search.Rows[0]["UP_PLACE"].ToString().Trim();
                txt_Place_Seq.Text = dt_Search.Rows[0]["PICKUP_ID"].ToString().Trim();
                txt_Place_TEL.Text = dt_Search.Rows[0]["PICKUP_TEL"].ToString().Trim();
                txt_Place_Mobile.Text = dt_Search.Rows[0]["PICKUP_MOBILE"].ToString().Trim();
                txt_Place_PIC.Text = dt_Search.Rows[0]["PICKUP_PIC"].ToString().Trim();
                txt_Place_Addr.Text = dt_Search.Rows[0]["PICKUP_PLACE"].ToString().Trim();

                //=====
                pop_Truck.Text = dt_Search.Rows[0]["TRUCK_ID"].ToString().Trim();
                txt_Truck_Name.Text = dt_Search.Rows[0]["TRUCK_NAME"].ToString().Trim();
                pop_Truck_PIC_ID.Text = dt_Search.Rows[0]["TRUCK_PIC_ID"].ToString().Trim();
                txt_Truck_PIC_Name.Text = dt_Search.Rows[0]["TRUCK_PIC_NAME"].ToString().Trim();
                txt_Truck_PIC_Email.Text = dt_Search.Rows[0]["TRUCK_PIC_MAIL"].ToString().Trim();
                if (dt_Search.Rows[0]["TRUCK_PICKUP_MAIL_ORDER_TM"].ToString().Trim().Length == 12)
                    txt_Truck_Order_Send_Date.Text = Common.convert_12_DateTime(dt_Search.Rows[0]["TRUCK_PICKUP_MAIL_ORDER_TM"].ToString().Trim());
                else
                    txt_Truck_Order_Send_Date.Text = "";

                // PACKING
                //pop_Packing.Text = dt_Search.Rows[0]["PACKING_ID"].ToString().Trim();
                //txt_Packing.Text = dt_Search.Rows[0]["PACKING_NAME"].ToString().Trim();
                cbo_Packing.Text = dt_Search.Rows[0]["PACKING_NAME"].ToString().Trim();

                //=====
                if (dt_Search.Rows[0]["ORIGINAL_DOC_PICKUP"].ToString().Trim() == "Y")
                {
                    chk_Origin_Doc_Pickup.Checked = true;
                }
                else
                {
                    chk_Origin_Doc_Pickup.Checked = false;
                }

                //=====
                pop_Clearance.Text = dt_Search.Rows[0]["CLEARANCE_ID"].ToString().Trim();
                txt_Clearance_Name.Text = dt_Search.Rows[0]["CLEARANCE_NAME"].ToString().Trim();

                //=====
                pop_Insurance.Text = dt_Search.Rows[0]["INSURANCE_ID"].ToString().Trim();
                txt_Insurance_Name.Text = dt_Search.Rows[0]["INSURANCE_NAME"].ToString().Trim();

                //=====
                pop_POL.Text = dt_Search.Rows[0]["POL_CODE"].ToString().Trim();
                txt_POL_Name.Text = dt_Search.Rows[0]["POL_NAME"].ToString().Trim();

                //=====
                pop_POD.Text = dt_Search.Rows[0]["POD_CODE"].ToString().Trim();
                txt_POD_Name.Text = dt_Search.Rows[0]["POD_NAME"].ToString().Trim();

                //=====
                pop_Carr.Text = dt_Search.Rows[0]["CARRIER_CODE"].ToString().Trim();
                txt_Carr_Name.Text = dt_Search.Rows[0]["CARRIER_NAME"].ToString().Trim();

                //=====
                pop_CoLoad.Text = dt_Search.Rows[0]["COLOAD_CODE"].ToString().Trim();
                txt_CoLoad_Name.Text = dt_Search.Rows[0]["COLOAD_NAME"].ToString().Trim();

                //=====
                cbo_Consol_Check.Text = dt_Search.Rows[0]["CONSOL_CHECK"].ToString().Trim();

                //=====
                pop_Down.Text = dt_Search.Rows[0]["DOWN_CODE"].ToString().Trim();
                txt_Down_Name.Text = dt_Search.Rows[0]["DOWN_PLACE"].ToString().Trim();
                txt_Bring_Seq.Text = dt_Search.Rows[0]["BRING_ID"].ToString().Trim();
                txt_Bring_TEL.Text = dt_Search.Rows[0]["BRING_TEL"].ToString().Trim();
                txt_Bring_PIC.Text = dt_Search.Rows[0]["BRING_PIC"].ToString().Trim();
                txt_Bring_Addr.Text = dt_Search.Rows[0]["BRING_PLACE"].ToString().Trim();

                //=====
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

                //=====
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

                //===== SALES NUMBER
                txt_Sales_No.Text = dt_Search.Rows[0]["SALES_NO"].ToString().Trim();

                //=====
                txt_PKG_QTY.Text = dt_Search.Rows[0]["PKG_QTY"].ToString().Trim();
                if (txt_PKG_QTY.Text != "") txt_PKG_QTY.Text = string.Format("{0:#,##0.##}", double.Parse(txt_PKG_QTY.Text.Trim()));

                //=====
                cbo_UNIT.Text = dt_Search.Rows[0]["PKG_UNIT"].ToString().Trim();

                //=====
                txt_Dimension.Text = dt_Search.Rows[0]["DIMENSION"].ToString().Trim();
                if (txt_Dimension.Text.Trim() != "") txt_Dimension.Text = string.Format("{0:#,##0.##}", double.Parse(txt_Dimension.Text.Trim()));

                //=====
                txt_G_WT.Text = dt_Search.Rows[0]["G_WT"].ToString().Trim();
                if (txt_G_WT.Text.Trim() != "") txt_G_WT.Text = string.Format("{0:#,##0.##}", double.Parse(txt_G_WT.Text.Trim()));

                //=====
                txt_C_WT.Text = dt_Search.Rows[0]["C_WT"].ToString().Trim();
                if (txt_C_WT.Text.Trim() != "") txt_C_WT.Text = string.Format("{0:#,##0.##}", double.Parse(txt_C_WT.Text.Trim()));

                //===== PORT 1
                pop_Port_1_From.Text = dt_Search.Rows[0]["PORT_1_D_CODE"].ToString().Trim();
                txt_Port_1_From_Name.Text = dt_Search.Rows[0]["PORT_1_D_NAME"].ToString().Trim();
                pop_Port_1_To.Text = dt_Search.Rows[0]["PORT_1_A_CODE"].ToString().Trim();
                txt_Port_1_To_Name.Text = dt_Search.Rows[0]["PORT_1_A_NAME"].ToString().Trim();
                txt_Port_1_FLTNo.Text = dt_Search.Rows[0]["FLT_NO_1"].ToString().Trim();
                dtm_Port_1_ETD.Text = dt_Search.Rows[0]["PORT_1_ETD"].ToString().Trim();

                sTemp = dt_Search.Rows[0]["PORT_1_ETD_TIME"].ToString().Trim();
                if (sTemp.ToString() != "")
                    txt_Port_1_ETD_Time.Text = sTemp.Substring(0, 2) + ":" + sTemp.Substring(2, 2);

                dtm_Port_1_ETA.Text = dt_Search.Rows[0]["PORT_1_ETA"].ToString().Trim();

                sTemp = dt_Search.Rows[0]["PORT_1_ETA_TIME"].ToString().Trim();
                if (sTemp.ToString() != "")
                    txt_Port_1_ETA_Time.Text = sTemp.Substring(0, 2) + ":" + sTemp.Substring(2, 2);

                //===== PORT 2
                pop_Port_2_From.Text = dt_Search.Rows[0]["PORT_2_D_CODE"].ToString().Trim();
                txt_Port_2_From_Name.Text = dt_Search.Rows[0]["PORT_2_D_NAME"].ToString().Trim();
                pop_Port_2_To.Text = dt_Search.Rows[0]["PORT_2_A_CODE"].ToString().Trim();
                txt_Port_2_To_Name.Text = dt_Search.Rows[0]["PORT_2_A_NAME"].ToString().Trim();
                txt_Port_2_FLTNo.Text = dt_Search.Rows[0]["FLT_NO_2"].ToString().Trim();
                dtm_Port_2_ETD.Text = dt_Search.Rows[0]["PORT_2_ETD"].ToString().Trim();

                sTemp = dt_Search.Rows[0]["PORT_2_ETD_TIME"].ToString().Trim();
                if (sTemp.ToString() != "")
                    txt_Port_2_ETD_Time.Text = sTemp.Substring(0, 2) + ":" + sTemp.Substring(2, 2);

                dtm_Port_2_ETA.Text = dt_Search.Rows[0]["PORT_2_ETA"].ToString().Trim();

                sTemp = dt_Search.Rows[0]["PORT_2_ETA_TIME"].ToString().Trim();
                if (sTemp.ToString() != "")
                    txt_Port_2_ETA_Time.Text = sTemp.Substring(0, 2) + ":" + sTemp.Substring(2, 2);

                //===== PORT 3
                pop_Port_3_From.Text = dt_Search.Rows[0]["PORT_3_D_CODE"].ToString().Trim();
                txt_Port_3_From_Name.Text = dt_Search.Rows[0]["PORT_3_D_NAME"].ToString().Trim();
                pop_Port_3_To.Text = dt_Search.Rows[0]["PORT_3_A_CODE"].ToString().Trim();
                txt_Port_3_To_Name.Text = dt_Search.Rows[0]["PORT_3_A_NAME"].ToString().Trim();
                txt_Port_3_FLTNo.Text = dt_Search.Rows[0]["FLT_NO_3"].ToString().Trim();
                dtm_Port_3_ETD.Text = dt_Search.Rows[0]["PORT_3_ETD"].ToString().Trim();

                sTemp = dt_Search.Rows[0]["PORT_3_ETD_TIME"].ToString().Trim();
                if (sTemp.ToString() != "")
                    txt_Port_3_ETD_Time.Text = sTemp.Substring(0, 2) + ":" + sTemp.Substring(2, 2);

                dtm_Port_3_ETA.Text = dt_Search.Rows[0]["PORT_3_ETA"].ToString().Trim();

                sTemp = dt_Search.Rows[0]["PORT_3_ETA_TIME"].ToString().Trim();
                if (sTemp.ToString() != "")
                    txt_Port_3_ETA_Time.Text = sTemp.Substring(0, 2) + ":" + sTemp.Substring(2, 2);

                //===== FINAL DESTINATION
                pop_Final_D.Text = dt_Search.Rows[0]["FINAL_PORT_CODE"].ToString().Trim();
                txt_Final_D_Name.Text = dt_Search.Rows[0]["FINAL_PORT_NAME"].ToString().Trim();

                //=====
                pop_Item.Text = dt_Search.Rows[0]["ITEM_CODE"].ToString().Trim();
                txt_Item_Name.Text = dt_Search.Rows[0]["ITEM_NAME"].ToString().Trim();

                //=====
                pop_FM_Sales.Text = dt_Search.Rows[0]["FM_SALES_ID"].ToString().Trim();
                txt_FM_Sales_Name.Text = dt_Search.Rows[0]["FM_SALES_NAME"].ToString().Trim();

                //=====
                pop_FM_CS.Text = dt_Search.Rows[0]["FM_CS_ID"].ToString().Trim();
                txt_FM_CS_Name.Text = dt_Search.Rows[0]["FM_CS_NAME"].ToString().Trim();

                //=====
                txt_WriteBy.Text = dt_Search.Rows[0]["W_ID"].ToString().Trim();
                txt_Booking_DT.Text = Common.convert_8_DateTime(dt_Search.Rows[0]["BOOKING_DT"].ToString().Trim());

                //=====
                cbo_Term.Text = dt_Search.Rows[0]["FR_TERM"].ToString().Trim();

                //===== REMARK
                mom_Remark.Text = dt_Search.Rows[0]["REMARK_1"].ToString().Trim();
                if (dt_Search.Rows[0]["REMARK_2"].ToString().Trim() != "")
                    mom_Remark.Text = mom_Remark.Text + "\r\n" + dt_Search.Rows[0]["REMARK_2"].ToString().Trim();
                if (dt_Search.Rows[0]["REMARK_3"].ToString().Trim() != "")
                    mom_Remark.Text = mom_Remark.Text + "\r\n" + dt_Search.Rows[0]["REMARK_3"].ToString().Trim();
                if (dt_Search.Rows[0]["REMARK_4"].ToString().Trim() != "")
                    mom_Remark.Text = mom_Remark.Text + "\r\n" + dt_Search.Rows[0]["REMARK_4"].ToString().Trim();
                if (dt_Search.Rows[0]["REMARK_5"].ToString().Trim() != "")
                    mom_Remark.Text = mom_Remark.Text + "\r\n" + dt_Search.Rows[0]["REMARK_5"].ToString().Trim();

                //txt_Remark_1.Text = dt_Search.Rows[0]["REMARK_1"].ToString().Trim();
                //txt_Remark_2.Text = dt_Search.Rows[0]["REMARK_2"].ToString().Trim();
                //txt_Remark_3.Text = dt_Search.Rows[0]["REMARK_3"].ToString().Trim();
                //txt_Remark_4.Text = dt_Search.Rows[0]["REMARK_4"].ToString().Trim();
                //txt_Remark_5.Text = dt_Search.Rows[0]["REMARK_5"].ToString().Trim();

                dtm_DOCU_C_TM.Text = dtm_DOCU_C_TM.Text.Trim();
                txt_Doc_Close_Time.Text = txt_Doc_Close_Time.Text.Trim();
                dtm_Cargo_C_TM.Text = dtm_Cargo_C_TM.Text.Trim();
                txt_Cargo_Close_Time.Text = txt_Cargo_Close_Time.Text.Trim();
                txt_Pickup_Time.Text = txt_Pickup_Time.Text.Trim();
                dtm_Port_1_ETD.Text = dtm_Port_1_ETD.Text.Trim();
                dtm_Port_2_ETD.Text = dtm_Port_2_ETD.Text.Trim();
                dtm_Port_3_ETD.Text = dtm_Port_3_ETD.Text.Trim();
                txt_Port_1_ETD_Time.Text = txt_Port_1_ETD_Time.Text.Trim();
                txt_Port_2_ETD_Time.Text = txt_Port_2_ETD_Time.Text.Trim();
                txt_Port_3_ETD_Time.Text = txt_Port_3_ETD_Time.Text.Trim();
                dtm_Port_1_ETA.Text = dtm_Port_1_ETA.Text.Trim();
                dtm_Port_2_ETA.Text = dtm_Port_2_ETA.Text.Trim();
                dtm_Port_3_ETA.Text = dtm_Port_3_ETA.Text.Trim();
                txt_Port_1_ETA_Time.Text = txt_Port_1_ETA_Time.Text.Trim();
                txt_Port_2_ETA_Time.Text = txt_Port_2_ETA_Time.Text.Trim();
                txt_Port_3_ETA_Time.Text = txt_Port_3_ETA_Time.Text.Trim();

                //=====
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

                //===== Back Office Data Search [2018.10.11 김철희]
                if (dt_Search.Rows[0]["BACK_OFFICE"].ToString().Trim() == "Y")
                {
                    chk_Back_Office_Input.Checked = true;
                }

                txt_CIPL_File.Text = dt_Search.Rows[0]["CIPL_F_NAME"].ToString().Trim();
                txt_CIPL_F.Text = dt_Search.Rows[0]["CIPL_F_NAME"].ToString().Trim();
                txt_Customs_File.Text = dt_Search.Rows[0]["CUSTOMS_F_NAME"].ToString().Trim();
                txt_Customs_F.Text = dt_Search.Rows[0]["CUSTOMS_F_NAME"].ToString().Trim();

                //=====
                dr_1 = f_om_booking_frt.get_Booking_frt(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        grd_FRT_View.AddNewRow();
                        iRowHandle = grd_FRT_View.GetRowHandle(grd_FRT_View.DataRowCount);

                        sBuying = dr_1["BUYING"].ToString().Trim();
                        if (sBuying != "")
                        {
                            if (char.IsDigit(sBuying, 0))
                                sBuying = string.Format("{0:#,##0.###}", double.Parse(sBuying));
                        }

                        sSelling = dr_1["SELLING"].ToString().Trim();
                        if (sSelling != "")
                        {
                            if (char.IsDigit(sSelling, 0))
                                sSelling = string.Format("{0:#,##0.###}", double.Parse(sSelling));
                        }

                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["SelectCheck"], false);
                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["FRT_NAME"], dr_1["FRT_NAME"].ToString().Trim());
                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["FRT_CODE"], dr_1["FRT_CODE"].ToString().Trim());
                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["B_CURR"], dr_1["B_CURRENCY"].ToString().Trim());
                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["BUYING"], sBuying);
                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["S_CURR"], dr_1["S_CURRENCY"].ToString().Trim());
                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["SELLING"], sSelling);
                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["UNIT"], dr_1["UNIT"].ToString().Trim());

                    }
                }
                dr_1.Close();
                grd_FRT_View.RefreshData();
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
                {
                    cmd_REASON_Exist.Visible = true;
                }
                else
                {
                    cmd_REASON_Exist.Visible = false;
                }

                //===== Job Process Check 부분
                display_Job_Process_Check(txt_B_REF_No.Text.Trim(), pop_Cust_ID.Text);
                cmd_DB_Sync.Visible = false;
            }
            else
            {
                //=====
                XtraMessageBox.Show("Booking Data not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Cust_ID.Focus();
            }

            dt_Search.Dispose();

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        public void display_Job_Process_Check(string sArg_B_REF_No, string sArg_CUST_ID)
        {
            //=====
            string sCustoms_Check = "", sCustoms_Name = "", sCustoms_ACT = "";
            string sTruck_Arrangement_Check = "", sTruck_Arrangement_Name = "", sTruck_Arrangement_ACT = "";
            string sInsu_Check = "", sInsu_Name = "", sInsu_ACT = "";
            string sPacking_Check = "", sPacking_Name = "", sPacking_ACT = "";
            string sMail_0_Check = "", sMail_0_Send_DT = "", sMail_0_ACT = "";
            string sMail_1_Check = "", sMail_1_Send_DT = "", sMail_1_ACT = "";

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
                }
            }
            dr_1.Close();

        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            DataTable dt_Search = new DataTable();
            string sSet_No = "", sResult = "", sHBL_No_Text = "";
            string sTime_Temp = "";

            //=====
            if (txt_Cust_Name.Text == "") return;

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

            //===== 시간 4자리 등록 체크
            sTime_Temp = "";
            sTime_Temp = txt_Pickup_Time.Text.Trim().Replace(":", "").Replace("_", "");
            if (sTime_Temp != "")
            {
                if (sTime_Temp.Length != 4)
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

                //===== Save HBL No Table
                for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
                {
                    sResult = f_om_booking.save_HBL_No(sSet_No, (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                    if (i == 0)
                    {
                        sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                    }
                    else
                    {
                        sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                    }
                }
                Application.DoEvents();

                //===== Save Booking Main Table
                sResult = f_om_booking.save_Booking_AO(this, sSet_No, sHBL_No_Text, Common.comVarUserID, "N");

                //===== Back Office Data File 저장
                if (txt_CIPL_F_Name.Text.Trim() != "" || txt_Customs_F_Name.Text.Trim() != "")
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

                //===== 영업담당자 알림톡 전송
                cmd_Biz_Send_Click(null, null);

                //===== 베트남 직원 알림톡 전송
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
                dt_Search = f_om_booking.NEW_get_Booking(txt_B_REF_No.Text.Trim(), "A", "O");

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

                    // UPDATE
                    sResult = f_om_booking.update_Booking_AO(this, txt_B_REF_No.Text.Trim(), sHBL_No_Text, txt_WriteBy.Text.Trim());
                    Application.DoEvents();

                    //===== Back Office File Data [2018.10.11 김철희]
                    if (txt_CIPL_F_Name.Text.Trim() != "" || txt_Customs_F_Name.Text.Trim() != "")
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

                    //===== 영업담당자 비즈톡 전송
                    cmd_Biz_Send_Click(null, null);

                    //===== 베트남 직원 비즈톡 전송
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
            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default;
        }

        private void Save_Before_TruckOrder()
        {
            //=====
            DataTable dt_Search = new DataTable();
            string sSet_No = "", sResult = "", sHBL_No_Text = "";

            //=====
            if (txt_Cust_Name.Text == "") return;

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

                //===== Save HBL No Table
                for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
                {
                    sResult = f_om_booking.save_HBL_No(sSet_No, (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                    if (i == 0)
                    {
                        sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                    }
                    else
                    {
                        sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                    }
                }
                Application.DoEvents();

                //===== Save Booking Main Table
                sResult = f_om_booking.save_Booking_AO(this, sSet_No, sHBL_No_Text, Common.comVarUserID, "N");

                //===== Back Office Data File 저장
                if (txt_CIPL_F_Name.Text.Trim() != "" || txt_Customs_F_Name.Text.Trim() != "")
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

                //===== 비즈톡 전송
                cmd_Biz_Send_Click(null, null);

                //===== 베트남 직원 비즈톡 전송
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
                dt_Search = f_om_booking.NEW_get_Booking(txt_B_REF_No.Text.Trim(), "A", "O");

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

                    // UPDATE
                    sResult = f_om_booking.update_Booking_AO(this, txt_B_REF_No.Text.Trim(), sHBL_No_Text, txt_WriteBy.Text.Trim());
                    Application.DoEvents();

                    //===== Back Office File Data [2018.10.11 김철희]
                    if (txt_CIPL_F_Name.Text.Trim() != "" || txt_Customs_F_Name.Text.Trim() != "")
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

                    //===== 비즈톡 전송
                    cmd_Biz_Send_Click(null, null);

                    //===== 베트남 직원 비즈톡 전송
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
            string sCIPL_DIR = "", sCustoms_DIR = "", s_New_CIPL_File_Name = "", s_New_Customs_No_File_Name = "";
            int iFile_Number;

            //=====
            sDocument_Dir = sDocument_Path + dtm_Port_1_ETD.Text.Replace("-", "").Replace("_", "");

            if (File.Exists(sDocument_Dir) == false) Directory.CreateDirectory(sDocument_Dir);

            //===== CI/PL Image 저장
            if (txt_CIPL_F_Name.Text.Trim() != "")
            {
                sCIPL_DIR = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                s_New_CIPL_File_Name = "CP_" + txt_CIPL_F_Name.Text.Trim();
                sSourceFile = txt_CIPL_File.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + s_New_CIPL_File_Name;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "CP_" + iFile_Number.ToString() + txt_CIPL_F_Name.Text.Trim();
                    s_New_CIPL_File_Name = "CP_" + iFile_Number.ToString() + txt_CIPL_F_Name.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);

                //===== Save Booking CIPL Date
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

                //===== Save Booking CIPL Date
                sResult = f_om_booking.update_Booking_Customs(sB_REF_No, sCustoms_DIR, s_New_Customs_No_File_Name);
            }

        }

        private void freight_Save(string sArg_sSet_No)
        {
            //=====
            string sResult, sFRT_Name, sFRT_Code, sB_Currency, sBuying_Charge, sS_Currency, sSelling_Charge, sUnit, sSeq;

            //=====
            sResult = f_om_booking_frt.delete_Booking_frt(sArg_sSet_No);     //===== 일단은 같은 Booking No 지우고

            for (int i = 0; i <= grd_FRT_View.DataRowCount - 1; i++)
            {
                sFRT_Code = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["FRT_CODE"]).ToString().Trim();
                sFRT_Name = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["FRT_NAME"]).ToString().Trim();

                if (grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["B_CURR"]) != null)
                    sB_Currency = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["B_CURR"]).ToString().Trim();
                else
                    sB_Currency = "";

                if (grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["BUYING"]) != null)
                    sBuying_Charge = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["BUYING"]).ToString().Trim();
                else
                    sBuying_Charge = "";

                if (grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["S_CURR"]) != null)
                    sS_Currency = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["S_CURR"]).ToString().Trim();
                else
                    sS_Currency = "";

                if (grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["SELLING"]) != null)
                    sSelling_Charge = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["SELLING"]).ToString().Trim();
                else
                    sSelling_Charge = "";

                if (grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["UNIT"]) != null)
                    sUnit = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["UNIT"]).ToString().Trim();
                else
                    sUnit = "";

                if (sBuying_Charge != "" || sSelling_Charge != "")
                {
                    sSeq = (i + 1).ToString("00");
                    sResult = f_om_booking_frt.save_Booking_frt(sArg_sSet_No, sFRT_Code, sFRT_Name, sSeq, sB_Currency, sBuying_Charge, sS_Currency, sSelling_Charge, sUnit);
                }
            }
        }

        private void save_Job_Process_Check(string sArg_B_REF_No, string sArg_CUST_ID)
        {
            //=====
            string sResult = null;
            string sCustoms_Check = "", sCustoms_COMP = "", sCustoms_ACT = "";
            string sTruck_Arrangement_Check = "", sTruck_Arrangement_COMP = "", sTruck_Arrangement_ACT = "";
            string sInsu_Check = "", sInsu_COMP = "", sInsu_ACT = "";
            string sDoc_Check = "", sDoc_ACT = "";
            string sPacking_Check = "", sPacking_COMP = "", sPacking_ACT = "";
            string sCFS_Check = "", sCFS_COMP = "", sCFS_ACT = "";

            string sMail_0_check = "", sMail_0_Send_DT = "", sMail_0_ACT = "";
            string sMail_1_Check = "", sMail_1_Send_DT = "", sMail_1_ACT = "";
            string sMail_2_Check = "", sMail_2_Send_DT = "", sMail_2_ACT = "";
            string sMail_3_Check = "", sMail_3_Send_DT = "", sMail_3_ACT = "";
            string sMail_4_Check = "", sMail_4_Send_DT = "", sMail_4_ACT = "";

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
                                                          sMail_2_Check, sMail_2_Send_DT, sMail_2_ACT,
                                                          sMail_3_Check, sMail_3_Send_DT, sMail_3_ACT,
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
                                                          sMail_2_Check, "", "",
                                                          sMail_3_Check, "", "",
                                                          sMail_4_Check, "", ""
                                                          );
            }
            dr_1.Close();

        }

        private void frmBooking_Clear()
        {
            //=====
            cmd_Caution.Visible = false;

            //=====
            pop_Cust_ID.Text = "";
            txt_Cust_Name.Text = "";

            //txt_MBL_No.Text = "";
            cbo_MBL_No.Text = "";
            cbo_MBL_No.Properties.Items.Clear();
            cbo_HBL_No.Text = "";
            cbo_HBL_No.Properties.Items.Clear();

            pop_PIC_ID.Text = "";
            txt_PIC_Name.Text = "";
            txt_Cust_TEL.Text = "";
            txt_Cust_FAX.Text = "";
            txt_Cust_EMail.Text = "";

            pop_POL.Text = "";
            txt_POL_Name.Text = "";

            pop_POD.Text = "";
            txt_POD_Name.Text = "";

            pop_Carr.Text = "";
            txt_Carr_Name.Text = "";

            pop_CoLoad.Text = "";
            txt_CoLoad_Name.Text = "";

            cbo_Consol_Check.Text = "";

            cbo_Packing.Text = "";

            chk_Origin_Doc_Pickup.Checked = false;

            pop_POD_Agent.Text = "";
            txt_Agent_POD_Name.Text = "";

            cbo_Term.Text = "CFR / PREPAID";

            pop_Item.Text = "";
            txt_Item_Name.Text = "";
            cbo_Term.Text = "";
            txt_PKG_QTY.Text = "";
            txt_G_WT.Text = "";
            txt_Dimension.Text = "";

            dtm_Cargo_C_TM.Text = "";
            txt_Cargo_Close_Time.Text = "";
            dtm_DOCU_C_TM.Text = "";
            txt_Doc_Close_Time.Text = "";
            dtm_Pickup_TM.Text = "";
            txt_Pickup_Time.Text = "";

            pop_UP.Text = "";
            txt_Up_Name.Text = "";

            txt_Place_Seq.Text = "";
            txt_Place_TEL.Text = "";
            txt_Place_Mobile.Text = "";
            txt_Place_PIC.Text = "";
            txt_Place_Addr.Text = "";

            pop_Down.Text = "";
            txt_Down_Name.Text = "";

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

            pop_FM_Sales.Text = "";
            txt_FM_Sales_Name.Text = "";
            pop_FM_CS.Text = "";
            txt_FM_CS_Name.Text = "";

            //pop_FM_OP.Text = "";
            //txt_FM_OP_Name.Text = "";

            rad_Unlock.Checked = true;
            rad_Lock.Checked = false;

            mom_Remark.Text = "";
            //txt_Remark_1.Text = "";
            //txt_Remark_2.Text = "";
            //txt_Remark_3.Text = "";
            //txt_Remark_4.Text = "";
            //txt_Remark_5.Text = "";

            cbo_FRT_Name.Text = "";
            txt_FRT_Code.Text = "";
            cbo_B_CURR.Text = "";
            txt_Buying.Text = "";
            cbo_S_CURR.Text = "";
            txt_Selling.Text = "";
            cbo_FRT_Unit.Text = "";
            txt_WriteBy.Text = "";
            txt_Profit.Text = "";

            // 2016 - 06 - 23 Sales Number Clear
            txt_Sales_No.Text = "";

            pnl_Reason.Visible = false;
            cmd_REASON_Exist.Visible = false;

            //=====
            GridClear();

            //=====
            txt_J_B_REF_No.Text = "";
            txt_J_CUST_ID.Text = "";
            txt_J_CUST_Name.Text = "";

            // 2016-06-08 김도연 
            pop_Cnee.Text = ""; txt_Cnee_Name.Text = "";

            chk_Direct_BL.Checked = false;
            chk_DG_Cargo.Checked = false;

            //===== Back Office Data [2018.10.11 김철희]
            chk_Back_Office_Input.Checked = false;
            txt_Target_Copy_Bl_No.Text = "";
            txt_CIPL_File.Text = "";
            txt_CIPL_F.Text = "";
            txt_CIPL_F_Name.Text = "";
            txt_Customs_File.Text = "";
            txt_Customs_F.Text = "";
            txt_Customs_F_Name.Text = "";

            txt_Booking_DT.Text = "";

            //=====
            Application.DoEvents();
        }

        public void GridClear()
        {
            //=====
            _tbl.Clear();
            grd_FRT.DataSource = null;
            grd_FRT.DataSource = _tbl;
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "";
            DataTable dt_1 = new DataTable();

            //=====
            if (txt_B_REF_No.Text == "" || txt_Cust_Name.Text == "") return;

            //=====
            if (txt_WriteBy.Text != Common.comVarUserID)
            {
                XtraMessageBox.Show("The entered(Write By) is incorrect.    not Delete...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            if (rad_Lock.Checked == true)
            {
                XtraMessageBox.Show("Booking Data Closed.    not Delete...!   ", "[ Display Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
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

            //===== ABC Truck Data가 없거나 오더취소완료일 경우에만 삭제 가능
            dr_1 = f_om_truck_edi.check_Truck_EDI(txt_B_REF_No.Text.Trim());
            if (dr_1.HasRows)
            {
                //=====
                dr_2 = f_om_truck_edi.check_Truck_EDI_Order_Cancle(txt_B_REF_No.Text.Trim());

                if (dr_2.HasRows)
                {
                    //=====
                    //XtraMessageBox.Show("EDI Truck Data Status is Not Completed Cancle...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    //return;
                }
                else
                {
                    //=====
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

        private void cmd_M_Item_Click(object sender, EventArgs e)
        {
            //=====
            if (txt_Item_Name.Text != "")
            {
                txt_Item_Name.Text = txt_Item_Name.Text.Trim() + ", Muti-Item";
            }
        }

        private void cmd_CBM_Click(object sender, EventArgs e)
        {
            //=====
            frmBooking_DIM_AO _frm = new frmBooking_DIM_AO(this);
            _frm.txt_B_REF_No.Text = txt_B_REF_No.Text;
            _frm.lbl_ShipType.Text = "OUTBOUND";

            if (rad_Lock.Checked == true)
                _frm.lbl_Close.Text = "Close";
            else
                _frm.lbl_Close.Text = "";

            _frm.lbl_OP.Text = pop_FM_CS.Text;
            _frm.lbl_WriteBy.Text = txt_WriteBy.Text;
            _frm.ShowDialog();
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

            dr = f_om_sales_sop.NEW_get_Sales_SOP(sSales_No, "AE");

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
                    return;
                }
                else
                {
                    txt_Cust_Name.Properties.ReadOnly = true;

                    txt_PIC_Name.Properties.ReadOnly = false;
                }

                pop_Carr.Text = dr["liner_carr_coload_code"].ToString().Trim();
                txt_Carr_Name.Text = dr["liner_carr_coload_name"].ToString().Trim();

                pop_POL.Text = dr["pol_code"].ToString().Trim();
                txt_POL_Name.Text = dr["pol_name"].ToString().Trim();

                pop_POD.Text = dr["pod_code"].ToString().Trim();
                txt_POD_Name.Text = dr["pod_name"].ToString().Trim();

                pop_POD_Agent.Text = dr["cust_id"].ToString().Trim();
                txt_Agent_POD_Name.Text = dr["cust_name"].ToString().Trim();

                mom_Remark.Text = dr["req1"].ToString().Trim() + "r\n" + dr["req2"].ToString().Trim();

                //txt_Remark_1.Text = dr["req1"].ToString().Trim();
                //txt_Remark_2.Text = dr["req2"].ToString().Trim();

                //=====================================================================================================
                clear_Freight();

                //=====
                dr_2 = f_om_sales_frt.get_Sales_frt(txt_Sales_No.Text.Trim());
                if (dr_2.HasRows)
                {
                    while (dr_2.Read())
                    {
                        grd_FRT_View.AddNewRow();
                        iRowHandle = grd_FRT_View.GetRowHandle(grd_FRT_View.DataRowCount);

                        sBuying = dr_2["BUYING"].ToString().Trim();
                        if (sBuying != "")
                        {
                            if (char.IsDigit(sBuying, 0))
                                sBuying = string.Format("{0:#,##0.###}", double.Parse(sBuying));
                        }

                        sSelling = dr_2["SELLING"].ToString().Trim();
                        if (sSelling != "")
                        {
                            if (char.IsDigit(sSelling, 0))
                                sSelling = string.Format("{0:#,##0.###}", double.Parse(sSelling));
                        }

                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[1], dr_2["FRT_NAME"].ToString().Trim());
                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[2], dr_2["FRT_CODE"].ToString().Trim());
                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[3], dr_2["B_CURRENCY"].ToString().Trim());
                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[4], sBuying);
                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[5], dr_2["S_CURRENCY"].ToString().Trim());
                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[6], sSelling);
                        grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[7], dr_2["UNIT"].ToString().Trim());

                    }
                }
                dr_2.Close();
                grd_FRT_View.RefreshData();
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

        private void clear_Freight()
        {
            //=====
            _tbl.Clear();
            cbo_FRT_Name.Properties.Items.Clear();

            cbo_FRT_Name.Text = "";
            txt_FRT_Code.Text = "";
            cbo_B_CURR.Text = "";
            txt_Buying.Text = "";
            cbo_S_CURR.Text = "";
            txt_Selling.Text = "";
            cbo_FRT_Unit.Text = "";

            //=====
            dr_1 = f_om_basic_freight.get_Basic_Freight("A");
            if (dr_1.HasRows)
            {
                //=====
                while (dr_1.Read())
                {
                    cbo_FRT_Name.Properties.Items.Add(dr_1["FRT_NAME"].ToString());
                }
            }
            dr_1.Close();

            //dr_1 = f_om_basic_freight.get_Basic_Freight(sArg_Ship_Type);
            //if (dr_1.HasRows)
            //{
            //    //=====
            //    while (dr_1.Read())
            //    {
            //        //=====
            //        grd_FRT_View.AddNewRow();
            //        iRowHandle = grd_FRT_View.GetRowHandle(grd_FRT_View.DataRowCount);
            //        if (grd_FRT_View.IsNewItemRow(iRowHandle))
            //        {
            //            //=====
            //            grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[0], dr_1["FRT_NAME"].ToString().Trim());
            //            grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[1], dr_1["FRT_CODE"].ToString().Trim());
            //        }
            //    }
            //}
            //dr_1.Close();

            //grd_FRT_View.RefreshData();
            //Application.DoEvents();
        }

        private void frmBookingInput_AO_Load(object sender, EventArgs e)
        {
            //=====
            pop_FM_CS.Text = Common.comVarUserID;
            txt_FM_CS_Name.Text = Common.comVarUser_K_Name;

            //=====
            string Container_Unit = "";

            //=====
            tab_Booking.SelectedTabPage = tab_Main;

            //=====
            cbo_Term.Properties.Items.Add("CFR / PREPAID");
            cbo_Term.Properties.Items.Add("CIF / PREPAID");
            cbo_Term.Properties.Items.Add("CIP / PREPAID");
            cbo_Term.Properties.Items.Add("CPT / PREPAID");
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

            //=====
            clear_Freight();

            dr_1 = f_om_unit.get_UNIT();
            if (dr_1.HasRows)
            {
                //=====
                while (dr_1.Read())
                {
                    Container_Unit = dr_1["pkg_unit"].ToString().Trim();
                    cbo_UNIT.Properties.Items.Add(Container_Unit);
                    cbo_FRT_Unit.Properties.Items.Add(Container_Unit);
                    rep_Unit.Items.Add(Container_Unit);
                }
            }
            dr_1.Close();
            cbo_FRT_Unit.Text = "CTN";
            cbo_UNIT.Text = "CTN";

            //=====
            cbo_B_CURR.Properties.Items.Add("KRW");
            cbo_B_CURR.Properties.Items.Add("USD");
            cbo_B_CURR.Properties.Items.Add("EUR");
            cbo_B_CURR.Text = "KRW";

            cbo_S_CURR.Properties.Items.Add("KRW");
            cbo_S_CURR.Properties.Items.Add("USD");
            cbo_S_CURR.Properties.Items.Add("EUR");
            cbo_S_CURR.Text = "KRW";

            rep_Currency.Items.Add("KRW");
            rep_Currency.Items.Add("USD");
            rep_Currency.Items.Add("EUR");

            //=====
            cbo_Packing.Text = "";
            cbo_Consol_Check.Text = "콘솔";

            //===== Down Place 윤로지스 고정
            pop_Down.Text = "YUNLOGIS";
            pop_Down_Leave(null, null);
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

        private void cmd_FR_Insert_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;

            //=====
            if (cbo_FRT_Name.Text == "")
            {
                XtraMessageBox.Show("Freight Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                cbo_FRT_Name.Focus();
                return;
            }

            if (txt_Buying.Text.Trim() == "" && txt_Selling.Text.Trim() == "")
            {
                XtraMessageBox.Show("Buying Charge or Selling Charge.... not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Buying.Focus();
                return;
            }
            grd_FRT_View.RefreshData();
            //=====
            grd_FRT_View.AddNewRow();
            iRowHandle = grd_FRT_View.GetRowHandle(grd_FRT_View.DataRowCount);
            if (grd_FRT_View.IsNewItemRow(iRowHandle))
            {
                //=====
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["SelectCheck"], false);
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["FRT_NAME"], cbo_FRT_Name.Text.Trim());
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["FRT_CODE"], txt_FRT_Code.Text.Trim());
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["B_CURR"], cbo_B_CURR.Text.Trim());
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["BUYING"], txt_Buying.Text.Trim());
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["S_CURR"], cbo_S_CURR.Text.Trim());
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["SELLING"], txt_Selling.Text.Trim());
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns["UNIT"], cbo_FRT_Unit.Text.Trim());
            }

            grd_FRT_View.RefreshData();
            Application.DoEvents();

            //=====
            cbo_FRT_Name.Focus();
        }

        private void cmd_FR_Delete_Click(object sender, EventArgs e)
        {
            //=====
            grd_FRT_View.DeleteRow(grd_FRT_View.FocusedRowHandle);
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

        private void cmd_Print_Click(object sender, EventArgs e)
        {
            make_Print_PDF("PRINT");
        }

        private void make_Print_PDF(string sFlag)
        {
            //=====
            DataTable dt = new DataTable();
            bool bCheck = false;
            string sDimension_List = "";

            //=====
            BookingNote_AIR_OUTBOUND rp = new BookingNote_AIR_OUTBOUND();
            ReportPrintTool rt = new ReportPrintTool(rp);
            rp.PaperKind = System.Drawing.Printing.PaperKind.A4;

            //=====
            rp.xr_Ref_No.Text = txt_B_REF_No.Text.Trim();

            rp.xr_CUST_Name.Text = "";
            if (txt_Cust_Name.Text.Trim() != "") rp.xr_CUST_Name.Text = pop_Cust_ID.Text + "/ " + txt_Cust_Name.Text.Trim();

            rp.xr_Ship_Method.Text = "AIR";
            rp.xr_CUST_PIC_ID.Text = txt_PIC_Name.Text.Trim();
            rp.xr_Ship_Type.Text = "OUTBOUND";
            rp.xr_CUST_Tel.Text = txt_Cust_TEL.Text.Trim();

            rp.xr_carrier_name.Text = pop_Carr.Text.Trim();

            rp.xr_agent_name.Text = txt_Agent_POD_Name.Text.Trim();

            rp.xr_coload_name.Text = txt_CoLoad_Name.Text.Trim();
            rp.xr_Consol_Check.Text = cbo_Consol_Check.Text.Trim();

            rp.xr_fm_sales_name.Text = txt_FM_Sales_Name.Text.Trim();
            rp.xr_fm_cs_name.Text = txt_FM_CS_Name.Text.Trim();
            //rp.xr_fm_op_name.Text = txt_FM_OP_Name.Text.Trim();

            //rp.xr_mbl_no.Text = txt_MBL_No.Text.Trim();
            rp.xr_mbl_no.Text = cbo_MBL_No.Text.Trim();

            rp.xr_pol_name.Text = txt_POL_Name.Text.Trim();
            rp.xr_pod_name.Text = txt_POD_Name.Text.Trim();

            rp.xr_port_1_d_name.Text = pop_Port_1_From.Text.Trim();
            rp.xr_port_1_a_name.Text = pop_Port_1_To.Text.Trim();
            rp.xr_port_1_flt_no.Text = txt_Port_1_FLTNo.Text.Trim();

            rp.xr_port_2_d_name.Text = pop_Port_2_From.Text.Trim();
            rp.xr_port_2_a_name.Text = pop_Port_2_To.Text.Trim();
            rp.xr_port_2_flt_no.Text = txt_Port_2_FLTNo.Text.Trim();

            rp.xr_port_3_d_name.Text = pop_Port_3_From.Text.Trim();
            rp.xr_port_3_a_name.Text = pop_Port_3_To.Text.Trim();
            rp.xr_port_3_flt_no.Text = txt_Port_3_FLTNo.Text.Trim();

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

            rp.xr_Charger.Text = "";
            if (txt_C_WT.Text.Trim() != "") rp.xr_Charger.Text = txt_C_WT.Text.Trim() + " KGS";

            rp.xr_fr_term.Text = cbo_Term.Text.Trim();

            // MBL NO

            if (cbo_HBL_No.Properties.Items.Count > 1)
            {
                rp.xr_hbl_no.Text = cbo_HBL_No.Text.Trim() + " 외 " + (cbo_HBL_No.Properties.Items.Count - 1).ToString() + "건";
            }
            else
            {
                rp.xr_hbl_no.Text = cbo_HBL_No.Text.Trim();
            }

            
            // PORT 1 ETD DATE , TIME
            if (dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "") != "")
            {
                if (txt_Port_1_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "") != "")
                {
                    rp.xr_port_1_etd.Text = dtm_Port_1_ETD.Text.Trim() + " " + txt_Port_1_ETD_Time.Text.Trim();
                }
                else
                {
                    rp.xr_port_1_etd.Text = dtm_Port_1_ETD.Text.Trim();
                }
            }
            else
            {
                rp.xr_port_1_etd.Text = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
            }

            // PORT 1 ETA DATE, TIME
            if (dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "") != "")
            {
                if (txt_Port_1_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "") != "")
                {
                    rp.xr_port_1_eta.Text = dtm_Port_1_ETA.Text.Trim() + " " + txt_Port_1_ETA_Time.Text.Trim();
                }
                else
                {
                    rp.xr_port_1_eta.Text = dtm_Port_1_ETA.Text.Trim();
                }
            }
            else
            {
                rp.xr_port_1_eta.Text = dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "");
            }

            // PORT 2 ETD DATE, TIME
            if (dtm_Port_2_ETD.Text.Trim().Replace("-", "").Replace("_", "") != "")
            {
                if (txt_Port_2_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "") != "")
                {
                    rp.xr_port_2_etd.Text = dtm_Port_2_ETD.Text.Trim() + " " + txt_Port_2_ETD_Time.Text.Trim();
                }
                else
                {
                    rp.xr_port_2_etd.Text = dtm_Port_2_ETD.Text.Trim();
                }
            }
            else
            {
                rp.xr_port_2_etd.Text = dtm_Port_2_ETD.Text.Trim().Replace("-", "").Replace("_", "");
            }

            // PORT 2 ETA DATE, TIME
            if (dtm_Port_2_ETA.Text.Trim().Replace("-", "").Replace("_", "") != "")
            {
                if (txt_Port_2_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "") != "")
                {
                    rp.xr_port_2_eta.Text = dtm_Port_2_ETA.Text.Trim() + " " + txt_Port_2_ETA_Time.Text.Trim();
                }
                else
                {
                    rp.xr_port_2_eta.Text = dtm_Port_2_ETA.Text.Trim();
                }
            }
            else
            {
                rp.xr_port_2_eta.Text = dtm_Port_2_ETA.Text.Trim().Replace("-", "").Replace("_", "");
            }

            // PORT 3 ETD DATE, TIME
            if (dtm_Port_3_ETD.Text.Trim().Replace("-", "").Replace("_", "") != "")
            {
                if (txt_Port_3_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "") != "")
                {
                    rp.xr_port_3_etd.Text = dtm_Port_3_ETD.Text.Trim() + " " + txt_Port_3_ETD_Time.Text.Trim();
                }
                else
                {
                    rp.xr_port_3_etd.Text = dtm_Port_3_ETD.Text.Trim();
                }
            }
            else
            {
                rp.xr_port_3_etd.Text = dtm_Port_3_ETD.Text.Trim().Replace("-", "").Replace("_", "");
            }

            // PORT 3 ETA DATE, TIME
            if (dtm_Port_3_ETA.Text.Trim().Replace("-", "").Replace("_", "") != "")
            {
                if (txt_Port_3_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "") != "")
                {
                    rp.xr_port_3_eta.Text = dtm_Port_3_ETA.Text.Trim() + " " + txt_Port_3_ETA_Time.Text.Trim();
                }
                else
                {
                    rp.xr_port_3_eta.Text = dtm_Port_3_ETA.Text.Trim();
                }
            }
            else
            {
                rp.xr_port_3_eta.Text = dtm_Port_3_ETA.Text.Trim().Replace("-", "").Replace("_", "");
            }

            // PICKUP DATE TIME
            if (dtm_Pickup_TM.Text.Trim().Replace("-", "").Replace("_", "") != "")
            {
                rp.xr_pickup_tm.Text = dtm_Pickup_TM.Text.Trim() + " " + txt_Pickup_Time.Text.Trim();
            }
            else
            {
                rp.xr_pickup_tm.Text = "";
            }

            rp.xr_Direct_BL.Text = "";
            if (chk_Direct_BL.Checked == true)
                rp.xr_Direct_BL.Text = "DIRECT B/L";

            rp.xr_DG_Cargo.Text = "";
            if (chk_DG_Cargo.Checked == true)
                rp.xr_DG_Cargo.Text = "Dangerous Goods ";


            if (chk_Origin_Doc_Pickup.Checked == true)
            {
                rp.xr_Origin_Pickup.Text = "Original Document Pickup";
            }
            else
            {
                rp.xr_Origin_Pickup.Text = "";
            }

            if (cbo_Packing.Text.Trim() != "")
            {
                rp.xr_Packing.Text = cbo_Packing.Text.Trim();
            }
            else
            {
                rp.xr_Packing.Text = "";
            }

            rp.xr_Truck_Name.Text = txt_Truck_Name.Text.Trim();
            rp.xr_Clearance.Text = txt_Clearance_Name.Text.Trim();
            rp.xr_Insurance.Text = txt_Insurance_Name.Text.Trim();

            //=====
            foreach (GridColumn column in grd_FRT_View.VisibleColumns)
            {
                dt.Columns.Add(column.FieldName, column.ColumnType);
            }
            for (int i = 0; i < grd_FRT_View.DataRowCount; i++)
            {
                bCheck = (bool)grd_FRT_View.GetRowCellValue(i, "SelectCheck");

                if (bCheck == true)
                {
                    DataRow row = dt.NewRow();

                    foreach (GridColumn column in grd_FRT_View.VisibleColumns)
                    {
                        row[column.FieldName] = grd_FRT_View.GetRowCellValue(i, column);
                    }
                    dt.Rows.Add(row);
                }
            }

            grd_FRT_Print.DataSource = dt;
            grd_FRT_Print.Refresh();


            // FREIGHT CHARGE GRIDVIEW
            rp.printableComponentContainer1.PrintableComponent = grd_FRT_Print;

            //=====
            rp.xr_Remark_1.Text = mom_Remark.Text.Trim();

            //rp.xr_Remark_1.Text = txt_Remark_1.Text.Trim();
            //rp.xr_Remark_2.Text = txt_Remark_2.Text.Trim();
            //rp.xr_Remark_3.Text = txt_Remark_3.Text.Trim();
            //rp.xr_Remark_4.Text = txt_Remark_4.Text.Trim();
            //rp.xr_Remark_5.Text = txt_Remark_5.Text.Trim();

            //=====
            dr_1 = f_om_booking_dimension.get_Dimension(txt_B_REF_No.Text.Trim());

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    sDimension_List += dr_1["horizontal"].ToString().Trim() + " X " +
                                      dr_1["vertical"].ToString().Trim() + " X " +
                                      dr_1["high"].ToString().Trim() + " X " +
                                      dr_1["qty"].ToString().Trim() + " = " +
                                      dr_1["vwt"].ToString().Trim() +
                                      "\r\n";
                }
            }

            rp.xr_Dimension_List.Text = sDimension_List;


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

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void txt_Place_Seq_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_Place_Seq.Text == "")
            {
                txt_Place_TEL.Focus();
                return;
            }

            //=====
            dt_POPUP = f_co_cust_3.get_Full_CUST3(pop_Cust_ID.Text.Trim(), txt_Place_Seq.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Place_TEL.Text = dt_POPUP.Rows[0]["PIC_TEL"].ToString().Trim();
                txt_Place_PIC.Text = dt_POPUP.Rows[0]["PIC_NAME"].ToString().Trim();
                txt_Place_Addr.Text = dt_POPUP.Rows[0]["PICKUP_PLACE"].ToString().Trim();
                txt_Place_TEL.Focus();
            }
            else
            {
                XtraMessageBox.Show("PIC Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }
            dt_POPUP.Dispose();
        }

        private void txt_Bring_Seq_Leave(object sender, EventArgs e)
        {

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

        private void cmd_Reason_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "";
            string sHBL_No_Text = "";
            string sCIPL_DIR = "", sCustoms_DIR = "", s_New_CIPL_File_Name = "", s_New_Customs_No_File_Name = "";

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

            //===== Back Office Data [2018.10.11 김철희]
            sCIPL_DIR = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
            sCustoms_DIR = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");

            if (txt_CIPL_File.Text.Trim() != "")
            {
                s_New_CIPL_File_Name = "CP_" + txt_CIPL_File.Text.Trim();
            }

            if (txt_Customs_File.Text.Trim() != "")
            {
                s_New_Customs_No_File_Name = "CU_" + txt_Customs_File.Text.Trim();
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
            sResult = f_om_booking.update_Booking_AO(this, txt_B_REF_No.Text.Trim(), sHBL_No_Text, txt_WriteBy.Text.Trim());
            Application.DoEvents();

            //===== Back Office File 저장 [2018.10.11 김철희]
            if (s_New_CIPL_File_Name != "" || s_New_Customs_No_File_Name != "")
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

            //===== 재 Save 즉 Data 변경 사유 저장
            if (mom_Reason.Text != "")
            {
                f_om_booking_modi_reason.save_Booking_Modi_Reason(txt_B_REF_No.Text.Trim(), mom_Reason.Text.Trim());
            }

            //===== 비즈톡 전송
            cmd_Biz_Send_Click(null, null);

            //=====
            cmd_Search_Click(null, null);

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();

            XtraMessageBox.Show("Up-Date Completed...!   ", "[ Up-Date ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            txt_B_REF_No.Focus();
        }

        private void cmd_Reason_Close_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Reason.Visible = false;
        }

        private void cmd_Copy_Click(object sender, EventArgs e)
        {
            //=====
            string sCheck_Copy = "";
            CheckEdit[] Array_Check_Edit = { chk_COPY_MBL_HBL,         chk_COPY_Customer,      chk_COPY_Consignee,
                                             chk_COPY_POD_Agent,       chk_COPY_Up_Place,      chk_COPY_Trucker,
                                             chk_COPY_Clearance,       chk_COPY_Insurance,     chk_COPY_POL_POD,
                                             chk_COPY_Carrier,         chk_COPY_Consol,        chk_COPY_Down_Place,
                                             chk_COPY_PKG_QTY,         chk_COPY_Dimension,     chk_COPY_Gross_WT,
                                             chk_COPY_Chargerble_WT,   chk_COPY_FM,            chk_COPY_FRT_Charge,
                                             chk_COPY_JOB_Customs,     chk_COPY_JOB_Truck,     chk_COPY_JOB_Insurance,
                                             chk_COPY_JOB_Packing,     chk_COPY_JOB_Mail_0,    chk_COPY_JOB_Mail_1};

            //===== Customer ID가 KEY값이기 때문에 없으면 리턴
            if (pop_Cust_ID.Text.Trim() == "")
                return;

            //=====
            txt_B_REF_No.Text = "";

            /*------------------------------------------------------------
                1. MBL/HBL No.       2. Customer PIC     3. Consignee    
                4. POD Agent         5. Up Place         6. Trucker
                7. Clearance         8. Insurance        9. POL/POD     
               10. Carrier          11. Consol          12. Down Place
               13. PKG Q'TY         14. Dimension       15. Gross W/T   
               16. Chargerble W/T   17. FORMAN PIC      18. Freight Charge
               19. Customs          20. Truck           21. Insurance   
               22. Packing          23. Booking Mail    24. Pre-Alert Mail
           ----------------------------------------------------------------*/

            dr_1 = f_om_booking_copy_check.NEW_get_Booking_Copy_Check(pop_Cust_ID.Text.Trim(), "AO");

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

        private void cbo_FRT_Name_TextChanged(object sender, EventArgs e)
        {
            //=====
            dr_1 = f_om_basic_freight.get_Basic_Freight("A", cbo_FRT_Name.Text);

            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_FRT_Code.Text = dr_1["FRT_CODE"].ToString();
                cbo_B_CURR.Focus();
            }
            dr_1.Close();

            //===== FRT Name 변경시 Buying 또는 Selling 값이 입력되어있으면 초기화
            txt_Buying.Text = "";
            txt_Selling.Text = "";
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
                string sHBL_No_Text = "";
                string sCheck_Copy = "";

                //===== New Save
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to copy-save it...?   ", "[ Copy ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                /*------------------------------------------------------------
                  1. MBL/HBL No        2. Customer PIC     3. Consignee    
                  4. POD Agent         5. Up Place         6. Trucker
                  7. Clearance         8. Insurance        9. POL/POD     
                 10. Carrier          11. Consol          12. Down Place
                 13. PKG Q'TY         14. Dimension       15. Gross W/T   
                 16. Chargerble W/T   17. FORMAN PIC      18. Freight Charge
                 19. Customs          20. Truck           21. Insurance   
                 22. Packing          23. Booking Mail    24. Pre-Alert Mail
                --------------------------------------------------------------*/

                // 1. MBL/HBL No
                if (chk_COPY_MBL_HBL.Checked == true)
                {
                    sCheck_Copy += "Y";

                    //txt_MBL_No.Text = "";
                    cbo_MBL_No.Text = "";
                    cbo_MBL_No.Properties.Items.Clear();

                    lst_HBL_No.Items.Clear();
                    lst_HBL_No.Text = "";
                    cbo_HBL_No.Properties.Items.Clear();
                    cbo_HBL_No.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 2. Customer PIC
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

                // 5. Up Place
                if (chk_COPY_Up_Place.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_UP.Text = "";
                    txt_Up_Name.Text = "";
                    txt_Place_PIC.Text = "";
                    txt_Place_Seq.Text = "";
                    txt_Place_TEL.Text = "";
                    txt_Place_Mobile.Text = "";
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

                // 9. POL / POD
                if (chk_COPY_POL_POD.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_POL.Text = "";
                    txt_POL_Name.Text = "";

                    pop_POD.Text = "";
                    txt_POD_Name.Text = "";

                    pop_Port_1_From.Text = "";
                    txt_Port_1_From_Name.Text = "";
                    pop_Port_1_To.Text = "";
                    txt_Port_1_To_Name.Text = "";
                    txt_Port_1_FLTNo.Text = "";
                    dtm_Port_1_ETD.Text = "";
                    txt_Port_1_ETD_Time.Text = "";
                    dtm_Port_1_ETA.Text = "";
                    txt_Port_1_ETA_Time.Text = "";

                    pop_Port_2_From.Text = "";
                    txt_Port_2_From_Name.Text = "";
                    pop_Port_2_To.Text = "";
                    txt_Port_2_To_Name.Text = "";
                    txt_Port_2_FLTNo.Text = "";
                    dtm_Port_2_ETD.Text = "";
                    txt_Port_2_ETD_Time.Text = "";
                    dtm_Port_2_ETA.Text = "";
                    txt_Port_2_ETA_Time.Text = "";

                    pop_Port_3_From.Text = "";
                    txt_Port_3_From_Name.Text = "";
                    pop_Port_3_To.Text = "";
                    txt_Port_3_To_Name.Text = "";
                    txt_Port_3_FLTNo.Text = "";
                    dtm_Port_3_ETD.Text = "";
                    txt_Port_3_ETD_Time.Text = "";
                    dtm_Port_3_ETA.Text = "";
                    txt_Port_3_ETA_Time.Text = "";

                    pop_Final_D.Text = "";
                    txt_Final_D_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 10. Carrier
                if (chk_COPY_Carrier.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_Carr.Text = "";
                    txt_Carr_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 11. Consol
                if (chk_COPY_Consol.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_CoLoad.Text = "";
                    txt_CoLoad_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 12. Down Place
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

                // 13. PKG Q'TY
                if (chk_COPY_PKG_QTY.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_PKG_QTY.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 14. Dimension
                if (chk_COPY_Dimension.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_Dimension.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 15. Gross W/T
                if (chk_COPY_Gross_WT.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_G_WT.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 16. Chargerble W/T
                if (chk_COPY_Chargerble_WT.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_C_WT.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 17. FORMAN PIC
                if (chk_COPY_FM.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_FM_Sales.Text = "";
                    txt_FM_Sales_Name.Text = "";

                    pop_FM_CS.Text = "";
                    txt_FM_CS_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }


                // 18. Freight Charge
                if (chk_COPY_FRT_Charge.Checked == true)
                {
                    sCheck_Copy += "Y";

                    GridClear();
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 19. Customs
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

                // 20. Truck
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

                // 21. Insurance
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

                // 22. Packing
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

                // 23. Booking Mail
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

                // 24. Pre-Alert Mail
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

                //--------------------------------------------------------------------------------------------

                //===== Save HBL No Table
                for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
                {
                    sResult = f_om_booking.save_HBL_No(sSet_No, (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                    if (i == 0)
                    {
                        sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                    }
                    else
                    {
                        sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                    }
                }
                Application.DoEvents();

                //===== 새로운 Booking No 채번
                sSet_No = f_co_set_no.getSetNo("BOOKING");
                Application.DoEvents();

                //===== Copy Booking Main Table
                sResult = f_om_booking.copy_Booking_AO(this, sSet_No, sHBL_No_Text, Common.comVarUserID, "N");
                Application.DoEvents();

                //===== Copy Booking Check 
                bool bChk_Cust_ID = f_om_booking_copy_check.NEW_exist_Booking_Copy_Check(pop_Cust_ID.Text.Trim(), "AO");
                if (bChk_Cust_ID == true)
                    sResult = f_om_booking_copy_check.NEW_update_Booking_Copy_Check(pop_Cust_ID.Text.Trim(), sCheck_Copy.Trim(), "AO");
                else
                    sResult = f_om_booking_copy_check.NEW_save_Booking_Copy_Check(pop_Cust_ID.Text.Trim(), "AO", sCheck_Copy.Trim());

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

        private void cmd_Mail_0_Click(object sender, EventArgs e)
        {
            //=====
            frmMail_Booking_Send_AO _frm_Booking = new frmMail_Booking_Send_AO(this);

            //=====
            string sREF_No = null, sCust_Name = null, sCust_ID = null;
            string sMail_Addr = null, sMail_Receiver = null;
            string sMail_CC = null, sSalesID = null;
            string sMAWB_No = null, sHAWB_No = null;
            string sShip_Method = null, sPort_1_From = null, sPort_2_From = null, sPort_3_From = null, sPort_1_To = null,
                   sPort_2_To = null, sPort_3_To = null, sPort_1_FLT_NO = null, sPort_2_FLT_NO = null, sPort_3_FLT_NO = null,
                   sPORT_2_ETD = null, sPORT_2_ETD_TIME = null, sPORT_2_ETA = null, sPORT_2_ETA_TIME = null, sPORT_3_ETD = null,
                   sPORT_3_ETD_TIME = null, sPORT_3_ETA = null, sPORT_3_ETA_TIME = null;
            string sPORT_1_ETD = null, sPORT_1_ETD_TIME = null, sPORT_1_ETA = null, sPORT_1_ETA_TIME = null;
            string sCust_Nmae = "", sCust_Pic_Name = "";


            //=====
            sREF_No = txt_B_REF_No.Text.ToString().Trim();

            dt_1 = f_om_booking.get_Booking(sREF_No);
            if (dt_1.Rows.Count > 0)
            {
                sCust_ID = dt_1.Rows[0]["CUST_ID"].ToString().Trim();
                sShip_Method = dt_1.Rows[0]["SHIP_METHOD"].ToString().Trim();

                sCust_Nmae = dt_1.Rows[0]["CUST_NAME"].ToString().Trim();
                sCust_Pic_Name = dt_1.Rows[0]["CUST_PIC_NAME"].ToString().Trim();

                sMAWB_No = dt_1.Rows[0]["MBL_NO"].ToString().Trim();
                sHAWB_No = dt_1.Rows[0]["HBL_NO"].ToString().Trim();
                sPort_1_From = dt_1.Rows[0]["PORT_1_D_CODE"].ToString().Trim();
                sPort_2_From = dt_1.Rows[0]["PORT_2_D_CODE"].ToString().Trim();
                sPort_3_From = dt_1.Rows[0]["PORT_3_D_CODE"].ToString().Trim();
                sPort_1_To = dt_1.Rows[0]["PORT_1_A_CODE"].ToString().Trim();
                sPort_2_To = dt_1.Rows[0]["PORT_2_A_CODE"].ToString().Trim();
                sPort_3_To = dt_1.Rows[0]["PORT_3_A_CODE"].ToString().Trim();
                sPort_2_From = dt_1.Rows[0]["PORT_2_D_CODE"].ToString().Trim();
                sPort_3_From = dt_1.Rows[0]["PORT_3_D_CODE"].ToString().Trim();
                sPort_1_FLT_NO = dt_1.Rows[0]["FLT_NO_1"].ToString().Trim();
                sPort_2_FLT_NO = dt_1.Rows[0]["FLT_NO_2"].ToString().Trim();
                sPort_3_FLT_NO = dt_1.Rows[0]["FLT_NO_3"].ToString().Trim();

                sPORT_1_ETD = dt_1.Rows[0]["port_1_etd"].ToString().Trim();
                if (sPORT_1_ETD != "")
                {
                    sPORT_1_ETD = dt_1.Rows[0]["port_1_etd"].ToString().Trim().Substring(0, 4) + "-" +
                                  dt_1.Rows[0]["port_1_etd"].ToString().Trim().Substring(4, 2) + "-" +
                                  dt_1.Rows[0]["port_1_etd"].ToString().Trim().Substring(6, 2);
                }

                sPORT_1_ETA = dt_1.Rows[0]["port_1_eta"].ToString().Trim();
                if (sPORT_1_ETA != "")
                {
                    sPORT_1_ETA = dt_1.Rows[0]["port_1_eta"].ToString().Trim().Substring(0, 4) + "-" +
                                  dt_1.Rows[0]["port_1_eta"].ToString().Trim().Substring(4, 2) + "-" +
                                  dt_1.Rows[0]["port_1_eta"].ToString().Trim().Substring(6, 2);
                }

                sPORT_1_ETD_TIME = dt_1.Rows[0]["PORT_1_ETD_TIME"].ToString().Trim().Replace("_", "");
                if (sPORT_1_ETD_TIME != "")
                {
                    sPORT_1_ETD_TIME = sPORT_1_ETD_TIME.Substring(0, 2) + ":" + sPORT_1_ETD_TIME.Substring(2, 2);
                }

                sPORT_1_ETA_TIME = dt_1.Rows[0]["PORT_1_ETA_TIME"].ToString().Trim().Replace("_", "");
                if (sPORT_1_ETA_TIME != "")
                {
                    sPORT_1_ETA_TIME = sPORT_1_ETA_TIME.Substring(0, 2) + ":" + sPORT_1_ETA_TIME.Substring(2, 2);
                }

                //2
                sPORT_2_ETD = dt_1.Rows[0]["port_2_etd"].ToString().Trim();
                if (sPORT_2_ETD != "")
                {
                    sPORT_2_ETD = dt_1.Rows[0]["port_2_etd"].ToString().Trim().Substring(0, 4) + "-" +
                                  dt_1.Rows[0]["port_2_etd"].ToString().Trim().Substring(4, 2) + "-" +
                                  dt_1.Rows[0]["port_2_etd"].ToString().Trim().Substring(6, 2);
                }

                sPORT_2_ETA = dt_1.Rows[0]["port_2_eta"].ToString().Trim();
                if (sPORT_2_ETA != "")
                {
                    sPORT_2_ETA = dt_1.Rows[0]["port_2_eta"].ToString().Trim().Substring(0, 4) + "-" +
                                  dt_1.Rows[0]["port_2_eta"].ToString().Trim().Substring(4, 2) + "-" +
                                  dt_1.Rows[0]["port_2_eta"].ToString().Trim().Substring(6, 2);
                }

                sPORT_2_ETD_TIME = dt_1.Rows[0]["PORT_2_ETD_TIME"].ToString().Trim().Replace("_", "");
                if (sPORT_2_ETD_TIME != "")
                {
                    sPORT_2_ETD_TIME = sPORT_2_ETD_TIME.Substring(0, 2) + ":" + sPORT_2_ETD_TIME.Substring(2, 2);
                }

                sPORT_2_ETA_TIME = dt_1.Rows[0]["PORT_2_ETA_TIME"].ToString().Trim().Replace("_", "");
                if (sPORT_2_ETA_TIME != "")
                {
                    sPORT_2_ETA_TIME = sPORT_2_ETA_TIME.Substring(0, 2) + ":" + sPORT_2_ETA_TIME.Substring(2, 2);
                }

                //3
                sPORT_3_ETD = dt_1.Rows[0]["port_3_etd"].ToString().Trim().Replace("_", "");
                if (sPORT_3_ETD != "")
                {
                    sPORT_3_ETD = dt_1.Rows[0]["port_3_etd"].ToString().Trim().Substring(0, 4) + "-" +
                                  dt_1.Rows[0]["port_3_etd"].ToString().Trim().Substring(4, 2) + "-" +
                                  dt_1.Rows[0]["port_3_etd"].ToString().Trim().Substring(6, 2);
                }

                sPORT_3_ETA = dt_1.Rows[0]["port_3_eta"].ToString().Trim();
                if (sPORT_3_ETA != "")
                {
                    sPORT_3_ETA = dt_1.Rows[0]["port_3_eta"].ToString().Trim().Substring(0, 4) + "-" +
                                  dt_1.Rows[0]["port_3_eta"].ToString().Trim().Substring(4, 2) + "-" +
                                  dt_1.Rows[0]["port_3_eta"].ToString().Trim().Substring(6, 2);
                }

                sPORT_3_ETD_TIME = dt_1.Rows[0]["PORT_3_ETD_TIME"].ToString().Trim().Replace("_", "");
                if (sPORT_3_ETD_TIME != "")
                {
                    sPORT_3_ETD_TIME = sPORT_3_ETD_TIME.Substring(0, 2) + ":" + sPORT_3_ETD_TIME.Substring(2, 2);
                }

                sPORT_3_ETA_TIME = dt_1.Rows[0]["PORT_3_ETA_TIME"].ToString().Trim().Replace("_", "");
                if (sPORT_3_ETA_TIME != "")
                {
                    sPORT_3_ETA_TIME = sPORT_3_ETA_TIME.Substring(0, 2) + ":" + sPORT_3_ETA_TIME.Substring(2, 2);
                }

            }
            dt_1.Dispose();

            //=====
            if (sCust_ID != "" && sCust_ID != null)
            {
                //===== 고객 전달 Mail 
              // dt_1 = f_co_cust_1.get_CUST_1(sCust_ID);
              //
              // for (int i = 0; i < dt_1.Rows.Count; i++)
              // {
              //     sMail_Addr = dt_1.Rows[i]["PIC_MAIL"].ToString().Trim();
              //     sMail_Receiver = dt_1.Rows[i]["PIC_NAME"].ToString().Trim();
              //     if (sMail_Addr != "")
              //         _frm_Booking.lst_Receiver.Items.Add("[" + sMail_Receiver + "] " + sMail_Addr);
              // }
              // dt_1.Dispose();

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

                _frm_Booking.txt_Subject.Text = "[ FORMAN SHIPPING ] Flight Schedule";
                _frm_Booking.labelControl32.Text = "MAWB NO";
                _frm_Booking.txt_POL_POD.Text = sMAWB_No;
                _frm_Booking.labelControl14.Text = "HAWB NO";
                _frm_Booking.txt_LINE.Text = sHAWB_No;
                _frm_Booking.lbl_Vessel_FLT.Text = "FROM 1";
                _frm_Booking.txt_VESSEL_NAME.Text = sPort_1_From;
                _frm_Booking.labelControl15.Text = "TO 1";
                _frm_Booking.txt_SIZE_QTY.Text = sPort_1_To;
                _frm_Booking.labelControl6.Text = "";
                _frm_Booking.labelControl12.Text = "FLT NO 1";
                _frm_Booking.txt_DOC.Text = sPort_1_FLT_NO;
                _frm_Booking.labelControl16.Text = "";

                _frm_Booking.labelControl13.Text = "ETD 1";
                if (sPORT_1_ETD_TIME == "")
                {
                    _frm_Booking.txt_CARGO.Text = sPORT_1_ETD;
                }
                else
                {
                    _frm_Booking.txt_CARGO.Text = sPORT_1_ETD + "/" + sPORT_1_ETD_TIME;
                }

                _frm_Booking.labelControl17.Text = "ETA 1";
                if (sPORT_1_ETA_TIME == "")
                {
                    _frm_Booking.txt_ETA.Text = sPORT_1_ETA;
                }
                else
                {
                    _frm_Booking.txt_ETA.Text = sPORT_1_ETA + "/" + sPORT_1_ETA_TIME;
                }

                _frm_Booking.labelControl18.Text = "FROM 2";
                _frm_Booking.txt_BOOKING_NO.Text = sPort_2_From;
                _frm_Booking.lab_Custom_1.Text = "TO 2";
                _frm_Booking.txt_Custom_1.Text = sPort_2_To;
                _frm_Booking.labelControl19.Text = "";
                _frm_Booking.labelControl20.Text = "FLT NO 2";
                _frm_Booking.txt_DATE.Text = sPort_2_FLT_NO;
                _frm_Booking.labelControl22.Text = "";

                _frm_Booking.labelControl21.Text = "ETD 2";
                if (sPORT_2_ETD_TIME == "")
                {
                    _frm_Booking.txt_UP_PLACE.Text = sPORT_2_ETD;
                }
                else
                {
                    _frm_Booking.txt_UP_PLACE.Text = sPORT_2_ETD + "/" + sPORT_2_ETD_TIME;
                }

                _frm_Booking.labelControl23.Text = "ETA 2";
                if (sPORT_2_ETA_TIME == "")
                {
                    _frm_Booking.txt_Up_Addr.Text = sPORT_2_ETA;
                }
                else
                {
                    _frm_Booking.txt_Up_Addr.Text = sPORT_2_ETA + "/" + sPORT_2_ETA_TIME;
                }

                _frm_Booking.labelControl7.Text = "FROM 3";
                _frm_Booking.txt_Pick.Text = sPort_3_From;
                _frm_Booking.lab_Custom_2.Text = "TO 3";
                _frm_Booking.txt_Custom_2.Text = sPort_3_To;
                _frm_Booking.lab_Custom_3.Text = "FLT NO 3";
                _frm_Booking.txt_Custom_3.Text = sPort_3_FLT_NO;

                _frm_Booking.lab_Custom_4.Text = "ETD 3";
                if (sPORT_3_ETD_TIME == "")
                {
                    _frm_Booking.txt_Custom_4.Text = sPORT_3_ETD;
                }
                else
                {
                    _frm_Booking.txt_Custom_4.Text = sPORT_3_ETD + "/" + sPORT_3_ETD_TIME;
                }

                _frm_Booking.lab_Custom_5.Text = "ETA 3";
                if (sPORT_3_ETA_TIME == "")
                {
                    _frm_Booking.txt_Custom_5.Text = sPORT_3_ETA;
                }
                else
                {
                    _frm_Booking.txt_Custom_5.Text = sPORT_3_ETA + "/" + sPORT_3_ETA_TIME;
                }

                _frm_Booking.lab_Custom_1.Visible = true;
                _frm_Booking.lab_Custom_2.Visible = true;
                _frm_Booking.lab_Custom_3.Visible = true;
                _frm_Booking.lab_Custom_4.Visible = true;
                _frm_Booking.lab_Custom_5.Visible = true;
                _frm_Booking.txt_Custom_1.Visible = true;
                _frm_Booking.txt_Custom_2.Visible = true;
                _frm_Booking.txt_Custom_3.Visible = true;
                _frm_Booking.txt_Custom_4.Visible = true;
                _frm_Booking.txt_Custom_5.Visible = true;

                _frm_Booking.labelControl14.Location = new Point(317, 52);  // HAWB
                _frm_Booking.labelControl15.Location = new Point(345, 72);  // TO
                _frm_Booking.labelControl12.Location = new Point(81, 92);   // FLT NO
                _frm_Booking.labelControl13.Location = new Point(99, 112);  // ETD
                _frm_Booking.labelControl17.Location = new Point(340, 112); // ETA

                _frm_Booking.labelControl18.Location = new Point(91, 132);  // FROM 2
                _frm_Booking.lab_Custom_1.Location = new Point(345, 133);   // TO 2
                _frm_Booking.labelControl20.Location = new Point(82, 152);  // FLT NO 2
                _frm_Booking.labelControl21.Location = new Point(100, 172); // ETD 2
                _frm_Booking.labelControl23.Location = new Point(339, 172); // ETA 2

                _frm_Booking.labelControl7.Location = new Point(92, 194);   // FROM 3
                _frm_Booking.lab_Custom_2.Location = new Point(345, 193);   // TO 3
                _frm_Booking.lab_Custom_3.Location = new Point(82, 214);    // FLT NO 3
                _frm_Booking.lab_Custom_4.Location = new Point(100, 235);   // ETD 3
                _frm_Booking.lab_Custom_5.Location = new Point(339, 234);   // ETA 3


                //=====
                _frm_Booking.Size = new System.Drawing.Size(677, 653);
                _frm_Booking.ShowDialog();
            }

        }

        private void cmd_Mail_1_Click(object sender, EventArgs e)
        {
            //=====
            mail_send_main("Mail_1");
        }

        private void mail_send_main(string sArg_Mail_Type)
        {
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
                    sContents = "상기 선적 건이 " + Common.convert_8_DateTime(sPORT_1_ETD) + " " + Common.convert_4_Time(sPORT_1_ETD_Time) + " 에 On Board 및 출항 하였음을 통보 드립니다.";
                }

                if (sArg_Mail_Type == "Mail_2")
                {
                    sContents = "해당 선적건의 실제 도착일을 통지해드리니 위 정보를 참고 부탁 드립니다.";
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

                frmMail_Send_AO _frm = new frmMail_Send_AO(this);

                _frm.lst_Receiver.Items.Clear();
                _frm.lst_CC.Items.Clear();

                //=====
                _frm.lbl_Mail_Type.Text = sArg_Mail_Type;

                //===== 고객 전달 Mail 
              // dt_1 = f_co_cust_1.get_CUST_1(sCust_ID);
              //
              // for (int i = 0; i < dt_1.Rows.Count; i++)
              // {
              //     sMail_Addr = dt_1.Rows[i]["PIC_MAIL"].ToString().Trim();
              //     sMail_Receiver = dt_1.Rows[i]["PIC_NAME"].ToString().Trim();
              //     if (sMail_Addr != "")
              //         _frm.lst_Receiver.Items.Add("[" + sMail_Receiver + "] " + sMail_Addr);
              // }
              // dt_1.Dispose();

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

                _frm.lbl_Vessel_FLT.Text = "FLIGHT No";
                _frm.txt_VESSEL_FLTNo.Text = sFLT_No;
                _frm.lbl_Ship_Type.Text = "AIR";

                if (sArg_Mail_Type == "Mail_1") _frm.txt_ATD_ATA.Text = Common.convert_8_DateTime(sPORT_1_ETD) + " " + Common.convert_4_Time(sPORT_1_ETD_Time);
                if (sArg_Mail_Type == "Mail_2") _frm.txt_ATD_ATA.Text = Common.convert_8_DateTime(sPORT_1_ETA) + " " + Common.convert_4_Time(sPORT_1_ETA_Time);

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

        private void dtm_Port_2_ETD_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Port_2_ETD.Text != "")
            {
                if (dtm_Port_2_ETD.Text.Substring(0, 1) == "0" || dtm_Port_2_ETD.Text.Substring(0, 1) == "_") dtm_Port_2_ETD.EditValue = null;
            }
        }

        private void dtm_Port_2_ETA_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Port_2_ETA.Text != "")
            {
                if (dtm_Port_2_ETA.Text.Substring(0, 1) == "0" || dtm_Port_2_ETA.Text.Substring(0, 1) == "_") dtm_Port_2_ETA.EditValue = null;
            }
        }

        private void dtm_Port_3_ETD_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Port_3_ETD.Text != "")
            {
                if (dtm_Port_3_ETD.Text.Substring(0, 1) == "0" || dtm_Port_3_ETD.Text.Substring(0, 1) == "_") dtm_Port_3_ETD.EditValue = null;
            }
        }

        private void dtm_Port_3_ETA_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Port_3_ETA.Text != "")
            {
                if (dtm_Port_3_ETA.Text.Substring(0, 1) == "0" || dtm_Port_3_ETA.Text.Substring(0, 1) == "_") dtm_Port_3_ETA.EditValue = null;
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
                switch ( e.KeyCode )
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

        private void tg_JOB_ON_OFF_Toggled(object sender, EventArgs e)
        {
            if (tg_JOB_ON_OFF.IsOn)
            {
                chk_Customs.Checked = false;
                chk_Truck_Arrangement.Checked = false;
                chk_Insu.Checked = false;
                chk_Packing.Checked = false;
                chk_Mail_0.Checked = false;
                chk_Mail_1.Checked = false;
            }
            else
            {
                chk_Customs.Checked = true;
                chk_Truck_Arrangement.Checked = true;
                chk_Insu.Checked = true;
                chk_Packing.Checked = true;
                chk_Mail_0.Checked = true;
                chk_Mail_1.Checked = true;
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
                case Keys.F4:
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

        private void tab_Process_Leave(object sender, EventArgs e)
        {
            //=====
            if (cmd_DB_Sync.Visible == true)
                cmd_DB_Sync_Click(null, null);
        }

        private void txt_PKG_QTY_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_Dimension_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_G_WT_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_C_WT_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void cmd_Port_1_Clear_Click(object sender, EventArgs e)
        {
            //=====
            pop_Port_1_From.Text = "";
            txt_Port_1_From_Name.Text = "";
            pop_Port_1_To.Text = "";
            txt_Port_1_To_Name.Text = "";
            txt_Port_1_FLTNo.Text = "";
            dtm_Port_1_ETD.Text = "";
            txt_Port_1_ETD_Time.Text = "";
            dtm_Port_1_ETA.Text = "";
            txt_Port_1_ETA_Time.Text = "";
        }

        private void cmd_Port_2_Clear_Click(object sender, EventArgs e)
        {
            //=====
            pop_Port_2_From.Text = "";
            txt_Port_2_From_Name.Text = "";
            pop_Port_2_To.Text = "";
            txt_Port_2_To_Name.Text = "";
            txt_Port_2_FLTNo.Text = "";
            dtm_Port_2_ETD.Text = "";
            txt_Port_2_ETD_Time.Text = "";
            dtm_Port_2_ETA.Text = "";
            txt_Port_2_ETA_Time.Text = "";
        }

        private void cmd_Port_3_Clear_Click(object sender, EventArgs e)
        {
            //=====
            pop_Port_3_From.Text = "";
            txt_Port_3_From_Name.Text = "";
            pop_Port_3_To.Text = "";
            txt_Port_3_To_Name.Text = "";
            txt_Port_3_FLTNo.Text = "";
            dtm_Port_3_ETD.Text = "";
            txt_Port_3_ETD_Time.Text = "";
            dtm_Port_3_ETA.Text = "";
            txt_Port_3_ETA_Time.Text = "";
        }

        private void grd_Help2_Click(object sender, EventArgs e)
        {
            int iRowHandle = grd_Help2_View.FocusedRowHandle;
            string sCust_ID = "";
            DataTable dt_Preview = new DataTable();

            sCust_ID = grd_Help2_View.GetRowCellValue(iRowHandle, "cust_id").ToString();
            dt_Preview = f_co_customer.get_Customer(sCust_ID);

            if (dt_Preview.Rows.Count > 0)
            {
                txt_Preview_Eng_Name.Text = dt_Preview.Rows[0]["cust_ename"].ToString().Trim();
                txt_Preview_Business_No.Text = dt_Preview.Rows[0]["business_no"].ToString().Trim();

                mem_Preview_Addr1.Text = dt_Preview.Rows[0]["n_addr"].ToString().Trim();
                mem_Preview_E_Addr1.Text = dt_Preview.Rows[0]["nee_addr"].ToString().Trim();

                //txt_Preview_Addr1.Text = dt_Preview.Rows[0]["addr_1"].ToString().Trim();
                //txt_Preview_Addr2.Text = dt_Preview.Rows[0]["addr_2"].ToString().Trim();
                //txt_Preview_Addr3.Text = dt_Preview.Rows[0]["addr_3"].ToString().Trim();
                //txt_Preview_Addr4.Text = dt_Preview.Rows[0]["addr_4"].ToString().Trim();
                //txt_Preview_Addr5.Text = dt_Preview.Rows[0]["addr_5"].ToString().Trim();
                //txt_Preview_E_Addr1.Text = dt_Preview.Rows[0]["e_addr_1"].ToString().Trim();
                //txt_Preview_E_Addr2.Text = dt_Preview.Rows[0]["e_addr_2"].ToString().Trim();
                //txt_Preview_E_Addr3.Text = dt_Preview.Rows[0]["e_addr_3"].ToString().Trim();
                //txt_Preview_E_Addr4.Text = dt_Preview.Rows[0]["e_addr_4"].ToString().Trim();
                //txt_Preview_E_Addr5.Text = dt_Preview.Rows[0]["e_addr_5"].ToString().Trim();
            }
            dt_Preview.Dispose();
        }

        private void cmd_Close2_Click(object sender, EventArgs e)
        {
            ////=====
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
           

            pop_Item.ClosePopup();
            pop_FM_Sales.ClosePopup();
            
            pop_FM_CS.ClosePopup();
            pop_UP.ClosePopup();
            pop_Final_D.ClosePopup();
            pop_Down.ClosePopup();
            pop_PIC_ID.ClosePopup();
            pop_Cnee.ClosePopup();


            pop_Port_1_To.ClosePopup();
            pop_Port_2_To.ClosePopup();
            pop_Port_3_To.ClosePopup();


            pop_Port_1_From.ClosePopup();
            pop_Port_2_From.ClosePopup();
            pop_Port_3_From.ClosePopup();

            //=====
            dt_POPUP.Dispose();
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
            switch (lbl_Title2.Text.Trim())
            {
                case "[ CUSTOMER CODE ]": { pop_Cust_ID.Text = sCode; break; }
                case "[ CUSTOMER PIC CODE ]": { pop_PIC_ID.Text = sCode; break; }
                case "[ CONSIGNEE CODE ]": { pop_Cnee.Text = sCode; break; }
                case "[ POD AGENT CODE ]": { pop_POD_Agent.Text = sCode; break; }
                case "[ UP PLACE CODE ]": { pop_UP.Text = sCode; break; }
                case "[ TRUCKER CODE ]": { pop_Truck.Text = sCode; break; }
                case "[ TRUCKER PIC CODE ]": { pop_Truck_PIC_ID.Text = sCode; break; }
                case "[ CLEARANCE CODE ]": { pop_Clearance.Text = sCode; break; }
                case "[ INSURANCE CODE ]": { pop_Insurance.Text = sCode; break; }
                case "[ DEPARTURE PORT CODE ]": { pop_POL.Text = sCode; break; }
                case "[ ARRIVAL PORT CODE ]": { pop_POD.Text = sCode; break; }
                case "[ CARRIER CODE ]": { pop_Carr.Text = sCode; break; }
                case "[ CONSOL CODE ]": { pop_CoLoad.Text = sCode; break; }
                case "[ DOWN PLACE CODE ]": { pop_Down.Text = sCode; break; }
                case "[ FROM AIR PORT 1 CODE ]": { pop_Port_1_From.Text = sCode; break; }
                case "[ TO AIR PORT 1 CODE ]": { pop_Port_1_To.Text = sCode; break; }
                case "[ FROM AIR PORT 2 CODE ]": { pop_Port_2_From.Text = sCode; break; }
                case "[ TO AIR PORT 2 CODE ]": { pop_Port_2_To.Text = sCode; break; }
                case "[ FROM AIR PORT 3 CODE ]": { pop_Port_3_From.Text = sCode; break; }
                case "[ TO AIR PORT 3 CODE ]": { pop_Port_3_To.Text = sCode; break; }
                case "[ FINAL DESTINATION CODE ]": { pop_Final_D.Text = sCode; break; }
                case "[ ITEM CODE ]": { pop_Item.Text = sCode; break; }
                case "[ SALES USER CODE ]": { pop_FM_Sales.Text = sCode; break; }
                case "[ CS PIC USER CODE ]": { pop_FM_CS.Text = sCode; break; }
            }

            cmd_Close2_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void txt_DESC2_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title2.Text.Trim())
                {
                    case "[ CUSTOMER CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ CNEE CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ POD AGENT CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ TRUCKER CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ CLEARANCE CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ INSURANCE CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ CARRIER CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ CONSOL CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    //case "[ POL AGENT CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    
                    
                    
                    
                    default: { break; }
                }
            }

            if (e.KeyCode == Keys.Down)
            {
                grd_Help2_View.Focus();
            }
        }

        private void search_Code_Grid_View2(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_SQL_Text_4,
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
                        grd_Help2.DataSource = dt_Imsi;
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
                        grd_Help2.DataSource = dt_Imsi;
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
                        grd_Help2.DataSource = dt_Imsi;
                    }
                    break;
            }


        }

        private void grd_Help2_View_KeyUp(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Up || e.KeyCode == Keys.Down)
            {
                int iRowHandle = grd_Help2_View.FocusedRowHandle;
                string sCust_ID = "";
                DataTable dt_Preview = new DataTable();

                sCust_ID = grd_Help2_View.GetRowCellValue(iRowHandle, "cust_id").ToString();
                dt_Preview = f_co_customer.get_Customer(sCust_ID);

                if (dt_Preview.Rows.Count > 0)
                {
                    txt_Preview_Eng_Name.Text = dt_Preview.Rows[0]["cust_ename"].ToString().Trim();
                    txt_Preview_Business_No.Text = dt_Preview.Rows[0]["business_no"].ToString().Trim();
                    mem_Preview_Addr1.Text = dt_Preview.Rows[0]["n_addr"].ToString().Trim();
                    mem_Preview_E_Addr1.Text = dt_Preview.Rows[0]["nee_addr"].ToString().Trim();

                    //txt_Preview_Addr1.Text = dt_Preview.Rows[0]["addr_1"].ToString().Trim();
                    //txt_Preview_Addr2.Text = dt_Preview.Rows[0]["addr_2"].ToString().Trim();
                    //txt_Preview_Addr3.Text = dt_Preview.Rows[0]["addr_3"].ToString().Trim();
                    //txt_Preview_Addr4.Text = dt_Preview.Rows[0]["addr_4"].ToString().Trim();
                    //txt_Preview_Addr5.Text = dt_Preview.Rows[0]["addr_5"].ToString().Trim();
                    //txt_Preview_E_Addr1.Text = dt_Preview.Rows[0]["e_addr_1"].ToString().Trim();
                    //txt_Preview_E_Addr2.Text = dt_Preview.Rows[0]["e_addr_2"].ToString().Trim();
                    //txt_Preview_E_Addr3.Text = dt_Preview.Rows[0]["e_addr_3"].ToString().Trim();
                    //txt_Preview_E_Addr4.Text = dt_Preview.Rows[0]["e_addr_4"].ToString().Trim();
                    //txt_Preview_E_Addr5.Text = dt_Preview.Rows[0]["e_addr_5"].ToString().Trim();
                }
                dt_Preview.Dispose();
            }
        }

        private void grd_Help2_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help2_DoubleClick(null, null);
        }

        private void cbo_MBL_No_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (txt_B_REF_No.Text.Trim() != "")
            {
                cbo_HBL_No.Text = "";
                cbo_HBL_No.Properties.Items.Clear();

                SqlDataReader dr_house_list = null;

                dr_house_list = f_om_booking.get_House_Detail(txt_B_REF_No.Text.Trim(), cbo_MBL_No.Text.Trim(), "A");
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
            string sShip_Method = "", sShip_Type = "", sPOL = "", sETD = "", sPOD = "", sETA = "", sG_WT = "";
            string sPosition_ID = "", sPosition_Name = "", sContens = "";

            string sHHK_Name = "황해경", sHHK_Mobile = "01057375991";   //== 예외처리

            //=====
            if (txt_B_REF_No.Text.Trim() == "" || txt_Cust_Name.Text.Trim() == "" || pop_FM_Sales.Text.Trim() == "")
                return;

            //=====
            SqlDataReader dr_1;

            //=====
            sBooking_No = txt_B_REF_No.Text.Trim();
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

                sG_WT = dr_1["G_WT"].ToString().Trim();
                if (sG_WT != "") sG_WT = Common.convert_Number_Format(sG_WT);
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
                sContens = sContens + " ▶ FORMAN BK# : " + sBooking_No + "\n";
                sContens = sContens + " ▶ SHIPPER : " + txt_Cust_Name.Text.Trim() + " \n";
                sContens = sContens + " ▶ 픽업지 : " + txt_Up_Name.Text.Trim() + " \n";
                sContens = sContens + " ▶ Departure : " + txt_POL_Name.Text.Trim() + " \n";

                if (pop_POL.Text == pop_Port_1_From.Text)
                {
                    if (dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")
                        sContens = sContens + " ▶ ETD : " + dtm_Port_1_ETD.Text.Trim() + " \n";
                }
                else if (pop_POL.Text == pop_Port_2_From.Text)
                {
                    if (dtm_Port_2_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")
                        sContens = sContens + " ▶ ETD : " + dtm_Port_2_ETD.Text.Trim() + " \n";
                }
                else if (pop_POL.Text == pop_Port_3_From.Text)
                {
                    if (dtm_Port_3_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")
                        sContens = sContens + " ▶ ETD : " + dtm_Port_3_ETD.Text.Trim() + " \n";
                }

                sContens = sContens + " ▶ Arrival : " + txt_POD_Name.Text.Trim() + " \n";

                if (pop_POD.Text == pop_Port_1_To.Text)
                {
                    if (dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")
                        sContens = sContens + " ▶ ETA : " + dtm_Port_1_ETA.Text.Trim() + " \n";
                }
                else if (pop_POD.Text == pop_Port_2_To.Text)
                {
                    if (dtm_Port_2_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")
                        sContens = sContens + " ▶ ETA : " + dtm_Port_2_ETA.Text.Trim() + " \n";
                }
                else if (pop_POD.Text == pop_Port_3_To.Text)
                {
                    if (dtm_Port_3_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")
                        sContens = sContens + " ▶ ETA : " + dtm_Port_3_ETA.Text.Trim() + " \n";
                }
                sContens = sContens + " ▶ 화물정보\n";

                if (txt_PKG_QTY.Text.Trim() != "")
                    sContens = sContens + "   - PKG QTY : " + txt_PKG_QTY.Text.Trim() + " " + cbo_UNIT.Text.Trim() + "\n";
                if (txt_Dimension.Text.Trim() != "")
                    sContens = sContens + "   - Dimension : " + txt_Dimension.Text.Trim() + " CBM \n";
                if (txt_G_WT.Text.Trim() != "")
                    sContens = sContens + "   - Gross W/T : " + txt_G_WT.Text.Trim() + " KGS \n";
                if (txt_C_WT.Text.Trim() != "")
                    sContens = sContens + "   - Charge W/T : " + txt_C_WT.Text.Trim() + " KGS \n";

                sContens = sContens + " ▶ CS PIC : " + txt_FM_CS_Name.Text.Trim() + " \n";

                sResult = f_kakaotalk.save_KaKaoTalk_OMS_AIR_Out_Customer_2(sMobile_No, sContens, "82");
                Application.DoEvents();

                sResult = f_web_biz_send.save_Web_Biz_Send(sBooking_No, "등록");

                //===== 예외사항 DAE140 (디와이엠솔루션)  TAI001 (대한방직) GWA003 (광동제약) 일 경우 황해경이사 에게 전송
                if ((pop_Cust_ID.Text.Trim() == "DAE140" || pop_Cust_ID.Text.Trim() == "TAI001" || pop_Cust_ID.Text.Trim() == "GWA003") && sSales_Man_Name != sHHK_Name)
                {
                    sResult = f_kakaotalk.save_KaKaoTalk_OMS_AIR_Out_Customer_2(sHHK_Mobile, sContens, "82");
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
                            if (txt_Place_Mobile.Text.Trim() == "") txt_Place_Mobile.Text = "";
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
                    if (sYesNo.ToString() != "Cancel")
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
                    txt_Place_Mobile.Text = "";
                    txt_Place_PIC.Text = "";
                    txt_Place_Addr.Text = "";
                }


                txt_Preview_Eng_Name.Text = "";
                txt_Preview_Business_No.Text = "";
                mem_Preview_Addr1.Text = "";
                mem_Preview_E_Addr1.Text = "";

                //txt_Preview_Addr1.Text = "";
                //txt_Preview_Addr2.Text = "";
                //txt_Preview_Addr3.Text = "";
                //txt_Preview_Addr4.Text = "";
                //txt_Preview_Addr5.Text = "";
                //txt_Preview_E_Addr1.Text = "";
                //txt_Preview_E_Addr2.Text = "";
                //txt_Preview_E_Addr3.Text = "";
                //txt_Preview_E_Addr4.Text = "";
                //txt_Preview_E_Addr5.Text = "";


                dt_POPUP.Dispose();
            }
        }

        private void labelControl37_Click(object sender, EventArgs e)
        {

        }

        private void dtm_Cargo_C_TM_EditValueChanged(object sender, EventArgs e)
        {

        }

        private void txt_Cargo_Close_Time_EditValueChanged(object sender, EventArgs e)
        {

        }

        private void cmd_CIPL_Img_Click(object sender, EventArgs e)
        {
            //=====
            //int iPos;

            //=====
            if (txt_CIPL_File.Text.Trim() == "")
            {
                OpenFileDialog _fileDialog = new OpenFileDialog();
                _fileDialog.Title = "[ CI/PL Image ]";
                _fileDialog.Filter = "All File|*.*";

                if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    //txt_CIPL_File.Text = "CP_" + _fileDialog.FileName;

                    txt_CIPL_File.Text = _fileDialog.FileName;
                    txt_CIPL_F_Name.Text = _fileDialog.SafeFileName;

                    //if (txt_PO_INV_No.Text.Trim() == "")
                    //{
                    //    iPos = txt_CIPL_F.Text.Trim().IndexOf(".");
                    //    txt_PO_INV_No.Text = txt_CIPL_F.Text.Trim().Substring(0, iPos);
                    //}
                }
            }
            else
            {
                XtraMessageBox.Show("이미 문서 이미지가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_Customs_Img_Click(object sender, EventArgs e)
        {
            //=====
            //int iPos;

            //=====
            if (txt_Customs_File.Text.Trim() == "")
            {
                OpenFileDialog _fileDialog = new OpenFileDialog();
                _fileDialog.Title = "[ CI/PL Image ]";
                _fileDialog.Filter = "All File|*.*";

                if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    //txt_CIPL_File.Text = "CP_" + _fileDialog.FileName;

                    txt_Customs_File.Text = _fileDialog.FileName;
                    txt_Customs_F_Name.Text = _fileDialog.SafeFileName;

                    //if (txt_PO_INV_No.Text.Trim() == "")
                    //{
                    //    iPos = txt_CIPL_F.Text.Trim().IndexOf(".");
                    //    txt_PO_INV_No.Text = txt_CIPL_F.Text.Trim().Substring(0, iPos);
                    //}
                }
            }
            else
            {
                XtraMessageBox.Show("이미 문서 이미지가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_CIPL_Img_DEL_Click(object sender, EventArgs e)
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
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it(Image File)...?   ", "[ Invoice Image Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                if (File.Exists(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CP"); Application.DoEvents();

                //=====
                cmd_Search_Click(null, null);
            }
        }

        private void cmd_Customs_Img_DEL_Click(object sender, EventArgs e)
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
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it(Image File)...?   ", "[ Invoice Image Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                if (File.Exists(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CU"); Application.DoEvents();

                //=====
                cmd_Search_Click(null, null);
            }
        }

        private void cmd_Img_All_DEL_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCIPL_DIR = "", sCIPL_F_Name = "", sCustoms_DIR = "", sCustoms_F_Name = "";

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

            //===== 베트남 지사로 발송
            dr_1 = f_co_user.Get_USER_Sales("71");
            //dr_1 = f_co_user.get_USER_SALESMAN("EVAN");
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
                        if (sUser_ID == "MOON")
                            sContry_Code = "82";
                        else
                            sContry_Code = "84";
                        sResult = f_kakaotalk.save_KaKaoTalk_OMS_vietnam(sUser_EName, sBooking_No, sMobile_No, sURL, "AIR Outbound", sGetDate, sGetTime, sContry_Code, sSR_Date);
                        Application.DoEvents();
                        
                    }
                }
                sResult = f_web_biz_send_vietnam.save_Web_Biz_Send(sBooking_No, "등록");

            }
            dr_1.Close();
                        
        }

        //===== 고객에게 알림톡 발송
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
                if (sBiztalk_Single == "Y")
                    dr_CUST1 = f_co_cust_1.get_CUST1_DR(pop_Cust_ID.Text.Trim(), pop_PIC_ID.Text.Trim());
                else
                    dr_CUST1 = f_co_cust_1.get_CUST1_DR(pop_Cust_ID.Text.Trim());
                if (dr_CUST1.HasRows)
                {
                    while (dr_CUST1.Read())
                    {
                        //===== Sea Outbound = Y && 알림톡 = Y && Cell Phone 존재
                        if (dr_CUST1["P_AO"].ToString().Trim() == "Y" && dr_CUST1["P_KATALK"].ToString().Trim() == "Y" && dr_CUST1["PIC_CELL_PHONE"].ToString().Trim() != "")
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
                            sContens = sContens + " ▶ FORMAN BK# : " + sBooking_No + "\n";                           
                            sContens = sContens + " ▶ SHIPPER : " + txt_Cust_Name.Text.Trim() + " \n";
                            sContens = sContens + " ▶ 픽업지 : " + txt_Up_Name.Text.Trim() + " \n";
                            sContens = sContens + " ▶ Departure : " + txt_POL_Name.Text.Trim() + " \n";

                            if (pop_POL.Text == pop_Port_1_From.Text)
                            {
                                if (dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")
                                    sContens = sContens + " ▶ ETD : " + dtm_Port_1_ETD.Text.Trim() + " \n";
                            }
                            else if (pop_POL.Text == pop_Port_2_From.Text)
                            {
                                if (dtm_Port_2_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")
                                    sContens = sContens + " ▶ ETD : " + dtm_Port_2_ETD.Text.Trim() + " \n";
                            }
                            else if (pop_POL.Text == pop_Port_3_From.Text)
                            {
                                if (dtm_Port_3_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")
                                    sContens = sContens + " ▶ ETD : " + dtm_Port_3_ETD.Text.Trim() + " \n";
                            }

                            sContens = sContens + " ▶ Arrival : " + txt_POD_Name.Text.Trim() + " \n";

                            if (pop_POD.Text == pop_Port_1_To.Text)
                            {
                                if (dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")
                                    sContens = sContens + " ▶ ETA : " + dtm_Port_1_ETA.Text.Trim() + " \n";
                            }
                            else if (pop_POD.Text == pop_Port_2_To.Text)
                            {
                                if (dtm_Port_2_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")
                                    sContens = sContens + " ▶ ETA : " + dtm_Port_2_ETA.Text.Trim() + " \n";
                            }
                            else if (pop_POD.Text == pop_Port_3_To.Text)
                            {
                                if (dtm_Port_3_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") != "")
                                    sContens = sContens + " ▶ ETA : " + dtm_Port_3_ETA.Text.Trim() + " \n";
                            }

                            sContens = sContens + " ▶ 화물정보\n";

                            if (txt_PKG_QTY.Text.Trim() != "")
                                sContens = sContens + "   - PKG QTY : " + txt_PKG_QTY.Text.Trim() + " " + cbo_UNIT.Text.Trim() + "\n";
                            if (txt_Dimension.Text.Trim() != "")
                                sContens = sContens + "   - Dimension : " + txt_Dimension.Text.Trim() + " CBM \n";
                            if (txt_G_WT.Text.Trim() != "")
                                sContens = sContens + "   - Gross W/T : " + txt_G_WT.Text.Trim() + " KGS \n";
                            if (txt_C_WT.Text.Trim() != "")
                                sContens = sContens + "   - Charge W/T : " + txt_C_WT.Text.Trim() + " KGS \n";

                            sContens = sContens + " ▶ CS PIC : " + txt_FM_CS_Name.Text.Trim() + " \n";

                            sResult = f_kakaotalk.save_KaKaoTalk_OMS_AIR_Out_Customer_2(sMobile_No_Customer, sContens, sCountry_Customer);

                            Application.DoEvents();

                        }
                    }
                }
                dr_CUST1.Close();


                if (sBiz_Talk == "Y" && sMobile_No != "" && sSend_Check == "Y")
                {
                    //===== 업무 담당자에게 발송                    
                    sResult = f_kakaotalk.save_KaKaoTalk_OMS_AIR_Out_Customer_2(sMobile_No, sContens, "82");
                    Application.DoEvents();
                }

            }


            if (sSend_Check == "Y")
            {
                sResult = f_web_biz_send_customer.save_Web_Biz_Send_Customer(sBooking_No, "등록");
                XtraMessageBox.Show("알림톡이 고객에게 발송되었습니다...!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                XtraMessageBox.Show("알림톡 발송 가능한 고객이 설정되지 않았습니다... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }



        }

        private void simpleButton1_Click(object sender, EventArgs e)
        {
            ////=====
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


            pop_Item.ClosePopup();
            pop_FM_Sales.ClosePopup();

            pop_FM_CS.ClosePopup();
            pop_UP.ClosePopup();
            pop_Final_D.ClosePopup();
            pop_Down.ClosePopup();
            pop_PIC_ID.ClosePopup();
            pop_Cnee.ClosePopup();


            pop_Port_1_To.ClosePopup();
            pop_Port_2_To.ClosePopup();
            pop_Port_3_To.ClosePopup();


            pop_Port_1_From.ClosePopup();
            pop_Port_2_From.ClosePopup();
            pop_Port_3_From.ClosePopup();

            //=====
            dt_POPUP.Dispose();
        }

        private void txt_Truck_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Truck_Title.Text.Trim())
                {
                    case "[ TRUCKER PIC CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", txt_Truck_DESC.Text.Trim(), "TWO"); break; }
                    default: { break; }
                }
            }

            if (e.KeyCode == Keys.Down)
            {
                grd_Help3_View.Focus();
            }
        }

        private void grd_Help3_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sCode = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_Help3_View.FocusedRowHandle;
            if (rowHandle >= 0)
                sCode = grd_Help3_View.GetRowCellValue(rowHandle, col_CODE3).ToString().Trim();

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

        private void cmd_Truck_Order_Click(object sender, EventArgs e)
        {

            string sqlText = "", sContens = "", sETA = "", sATA = "", sResult = "", sSubject = "";
            string sStart_Area = "", sEnd_Area = "";

            //===== Truck Order Web Site ID 발급 업체
            if (pop_Truck.Text != "HAN708" && pop_Truck.Text != "SAM309" && pop_Truck.Text != "YSLO01" && pop_Truck.Text != "DHCO01" && pop_Truck.Text != "DUG001" && pop_Truck.Text != "HILO01" && pop_Truck.Text != "SOZL01" && pop_Truck.Text != "SOZL02")
            {
                XtraMessageBox.Show("한트럭, 삼익물류, 와이에스엘로지텍, 디에이치엘컨시스, 덕원종합물류, 하이로지스틱스 \n 업체만 [Truck Order]를 통해 오더전송이 가능합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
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
           

            //sSubject = "[Order No : " + txt_B_REF_No.Text.Trim() + "] 픽업 요청 드립니다. ";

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
          
            sSubject = sSubject + "AIR Outbound / ";
         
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
            sContens = sContens + "  - 담당자 연락처 : " + txt_Place_TEL.Text + "<br/>";
            sContens = sContens + "  - 담당자 휴대폰 : " + txt_Place_Mobile.Text + "<br/>";
            sContens = sContens + "  - Packing : " + cbo_Packing.Text + "<br/><br/>";

            sContens = sContens + " ▶ 하차지 정보 <br/>";
            sContens = sContens + "  - 업체명 : " + txt_Down_Name.Text + "<br/>";
            sContens = sContens + "  - 주소 : " + txt_Bring_Addr.Text + "<br/>";
            sContens = sContens + "  - 담당자명 : " + txt_Bring_PIC.Text + "<br/>";
            sContens = sContens + "  - 담당자 연락처 : " + txt_Bring_TEL.Text + "<br/><br/>";

            sContens = sContens + " ▶ 화물 정보 <br/>";
            sContens = sContens + "  - 화주명 : " + txt_Cust_Name.Text + "<br/>";
            sContens = sContens + "  - 항공사 : " + txt_Carr_Name.Text + "<br/>";
            sContens = sContens + "  - 규격/수량 : " + txt_PKG_QTY.Text + " " + cbo_UNIT.Text + "<br/>";
            sContens = sContens + "  - 중량 : " + txt_G_WT.Text + " KGS<br/>";
            sContens = sContens + "  - Remark <br/>";
            sContens = sContens + " " + mom_Remark.Text.Replace("\r\n", "<br/> ") + "<br/>";        
            
            sContens = sContens + "<br/>" + " 운송 정보는 Truck 운송 정보 등록 사이트에 등록해주세요.";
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
                while (dr_1.Read())
                {
                    if (dr_1["pic_mail"].ToString().Trim() != "")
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

            if (sResult == "OK")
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

        private void view_Image(string sFlag, string sArg_No)
        {
            //=====
            string sCIPL_DOC_Dir = "", sCIPL_DOC_Name = "";
            string sCustoms_DOC_Dir = "", sCustoms_DOC_Name = "";
            string sCustoms2_DOC_Dir = "", sCustoms2_DOC_Name = "";
            string sInbound_DOC_Dir = "", sInbound_DOC_Name = "";
            string sInbound2_DOC_Dir = "", sInbound2_DOC_Name = "";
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
                sInbound_DOC_Dir = dr_1["inbound_doc_dir"].ToString();
                sInbound_DOC_Name = dr_1["inbound_doc_f_name"].ToString();
                sInbound2_DOC_Dir = dr_1["inbound_doc2_dir"].ToString();
                sInbound2_DOC_Name = dr_1["inbound_doc2_f_name"].ToString();

            }
            dr_1.Close();

            //===== Document View 화면 Call

            if (sFlag == "CIPL")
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

        }

        private void txt_CIPL_File_DoubleClick(object sender, EventArgs e)
        {
            if (txt_CIPL_File.Text.Trim() != "" && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("CIPL", txt_B_REF_No.Text.Trim());
            }
        }

        private void txt_Customs_File_DoubleClick(object sender, EventArgs e)
        {
            if (txt_Customs_File.Text.Trim() != "" && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("CUSTOMS", txt_B_REF_No.Text.Trim());
            }
        }





    }
}