using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using DevExpress.XtraEditors;

using OMS.SQL;
using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.SQL;

using System.Data.SqlClient;

namespace OMS.Form
{
    //=====
    public partial class frmBookingOP_Save : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_1 = new DataTable();

        //=====
        frmBookingInput  __frm;

        public frmBookingOP_Save(frmBookingInput _frm)
        {
            InitializeComponent();
            __frm = _frm;
        }

        private void cmd_Close_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;
            string sHBL_No_Text = null;

            //=====
            if(txt_Remark.Text.Length > 50)
            {
                XtraMessageBox.Show("Send Message Field Length 50 Over...!   ", "[ Display Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //===== New Save
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            DataTable dt_2 = f_om_b_add_customer.get_booking_code(txt_B_REF_No.Text.Trim());

            if (dt_2.Rows.Count > 0)
                sResult = f_om_b_add_customer.update_Booking_Add_Customer(txt_B_REF_No.Text.Trim(),
                                                                          txt_C_Agent_1.Text.Trim(), txt_C_Agent_2.Text.Trim(), txt_C_Agent_3.Text.Trim(), txt_C_Agent_4.Text.Trim(), txt_C_Agent_5.Text.Trim());
            else
                sResult = f_om_b_add_customer.save_Booking(txt_B_REF_No.Text.Trim(),
                                                           txt_C_Agent_1.Text.Trim(), txt_C_Agent_2.Text.Trim(), txt_C_Agent_3.Text.Trim(), txt_C_Agent_4.Text.Trim(), txt_C_Agent_5.Text.Trim());
            dt_2.Dispose();

            //===== Delete HBL No Table
            sResult = f_om_booking.delete_HBL_No(txt_B_REF_No.Text.Trim());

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

            //=====
            sResult = f_om_booking.update_Booking(txt_B_REF_No.Text.Trim(), txt_MBL_No.Text.Trim(), sHBL_No_Text, pop_Agent.Text.Trim(), txt_Agent_Name.Text.Trim(), txt_Vessel.Text.Trim(), txt_Voyage.Text.Trim(),
                                                  dtm_S_ETD.Text.Trim().Replace("-", "").Replace("_", ""),        dtm_S_ETA.Text.Trim().Replace("-", "").Replace("_", ""),            txt_Booking_No.Text.Trim(), 
                                                  pop_Port_1_From.Text.Trim().Replace("-", "").Replace("_", ""),  txt_Port_1_From_Name.Text.Trim(), pop_Port_1_To.Text.Trim().Replace("-", "").Replace("_", ""),       txt_Port_1_To_Name.Text.Trim(),
                                                  txt_Port_1_FLTNo.Text.Trim(), dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", ""),       txt_Port_1_ETD_Time.Text.Trim().Replace(":", "").Replace("_", ""), dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", ""),     txt_Port_1_ETA_Time.Text.Trim().Replace(":", "").Replace("_", ""),
                                                  pop_Port_2_From.Text.Trim().Replace("-", "").Replace("_", ""),  txt_Port_2_From_Name.Text.Trim(), pop_Port_2_To.Text.Trim().Replace("-", "").Replace("_", ""),       txt_Port_2_To_Name.Text.Trim(),
                                                  txt_Port_2_FLTNo.Text.Trim(), dtm_Port_2_ETD.Text.Trim().Replace("-", "").Replace("_", ""),       txt_Port_2_ETD_Time.Text.Trim().Replace(":", ""), dtm_Port_2_ETA.Text.Trim().Replace("-", "").Replace("_", ""),     txt_Port_2_ETA_Time.Text.Trim().Replace(":", "").Replace("_", ""),
                                                  pop_Port_3_From.Text.Trim().Replace("-", "").Replace("_", ""),  txt_Port_3_From_Name.Text.Trim(), pop_Port_3_To.Text.Trim().Replace("-", "").Replace("_", ""),       txt_Port_3_To_Name.Text.Trim(),
                                                  txt_Port_3_FLTNo.Text.Trim(), dtm_Port_3_ETD.Text.Trim().Replace("-", "").Replace("_", ""),       txt_Port_3_ETD_Time.Text.Trim().Replace(":", "").Replace("_", ""), dtm_Port_3_ETA.Text.Trim().Replace("-", "").Replace("_", ""),     txt_Port_3_ETA_Time.Text.Trim().Replace(":", "").Replace("_", ""));

            

            if(sResult == "UPDATE")
            {

                //=====
                sResult = f_om_notics.delete_Notics("BOOKING_REPLY", txt_B_REF_No.Text.Trim());
                sResult = f_om_notics.save_Notics("BOOKING_REPLY", txt_B_REF_No.Text.Trim(), Common.comVarUserID, __frm.pop_FM_CS.Text.Trim(), txt_Remark.Text.Trim(), "");

                __frm.cmd_Search_Click(null, null);
            }
            this.Close();
        }

        private void pop_Agent_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Agent.Properties.PopupControl = pop_Help1;
        }

        private void pop_Agent_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "AGENT");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ AGENT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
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
                case "[ AGENT CODE ]": { pop_Agent.Text = sCode; break; }
                case "[ FROM AIR PORT 1 CODE ]": { pop_Port_1_From.Text = sCode; break; }
                case "[ TO AIR PORT 1 CODE ]": { pop_Port_1_To.Text = sCode; break; }
                case "[ FROM AIR PORT 2 CODE ]": { pop_Port_2_From.Text = sCode; break; }
                case "[ TO AIR PORT 2 CODE ]": { pop_Port_2_To.Text = sCode; break; }
                case "[ FROM AIR PORT 3 CODE ]": { pop_Port_3_From.Text = sCode; break; }
                case "[ TO AIR PORT 3 CODE ]": { pop_Port_3_To.Text = sCode; break; }

                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Agent.ClosePopup();

            pop_Port_1_From.ClosePopup();
            pop_Port_1_To.ClosePopup();
            pop_Port_2_From.ClosePopup();
            pop_Port_2_To.ClosePopup();
            pop_Port_3_From.ClosePopup();
            pop_Port_3_To.ClosePopup();
            //=====
            dt_1.Dispose();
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

        private void pop_Agent_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Agent.Text == "")
            {
                txt_Agent_Name.Text = "";
                //pop_Item.Focus();
                return;
            }

            //=====
            dt_1 = f_co_customer.get_Customer(pop_Agent.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Agent_Name.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
                //pop_Item.Focus();
            }
            else
            {
                XtraMessageBox.Show("Carrier / Co-Load Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Agent.Text = "";
                txt_Agent_Name.Text = "";
                //pop_Agent.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_Port_1_To_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ TO AIR PORT 1 CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Port_1_From_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ FROM AIR PORT 1 CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void frmBookingOP_Save_Activated(object sender, EventArgs e)
        {
            //=====
            this.Size = new Size(795, 510);
        }

        private void pop_Port_3_To_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ TO AIR PORT 3 CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Port_3_From_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ FROM AIR PORT 3 CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Port_2_To_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ TO AIR PORT 2 CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Port_2_From_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_air_port.get_AIR_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ FROM AIR PORT 2 CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Port_1_From_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_1_From.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_1_From_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_1_From.Text == "")
            {
                txt_Port_1_From_Name.Text = "";
                return;
            }

            dt_1 = f_co_air_port.get_AIR_Port(pop_Port_1_From.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Port_1_From_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Port_1_From.Text = "";
                txt_Port_1_From_Name.Text = "";
            }
           
            dt_1.Dispose();
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ AGENT CODE ]": { search_Code_Grid_View("CUST_ENAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ FROM AIR PORT 1 CODE ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ TO AIR PORT 1 CODE ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ FROM AIR PORT 2 CODE ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ TO AIR PORT 2 CODE ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ FROM AIR PORT 3 CODE ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ TO AIR PORT 3 CODE ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    default: { break; }
                }
            }
        }

        private void pop_Port_1_To_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_1_To.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_2_To_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_2_To.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_3_To_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_3_To.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_2_From_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_2_From.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_3_From_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_3_From.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_2_From_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_2_From.Text == "")
            {
                txt_Port_2_From_Name.Text = "";
                return;
            }

            dt_1 = f_co_air_port.get_AIR_Port(pop_Port_2_From.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Port_2_From_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Port_2_From.Text = "";
                txt_Port_2_From_Name.Text = "";
            }

            dt_1.Dispose();
        }

        private void pop_Port_3_From_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_3_From.Text == "")
            {
                txt_Port_3_From_Name.Text = "";
                return;
            }

            dt_1 = f_co_air_port.get_AIR_Port(pop_Port_3_From.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Port_3_From_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Port_3_From.Text = "";
                txt_Port_3_From_Name.Text = "";
            }

            dt_1.Dispose();
        }

        private void pop_Port_1_To_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_1_To.Text == "")
            {
                txt_Port_1_To_Name.Text = "";
                return;
            }

            dt_1 = f_co_air_port.get_AIR_Port(pop_Port_1_To.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Port_1_To_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Port_1_To.Text = "";
                txt_Port_1_To_Name.Text = "";
            }

            dt_1.Dispose();
        }

        private void pop_Port_2_To_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_2_To.Text == "")
            {
                txt_Port_2_To_Name.Text = "";
                return;
            }

            dt_1 = f_co_air_port.get_AIR_Port(pop_Port_2_To.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Port_2_To_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Port_2_To.Text = "";
                txt_Port_2_To_Name.Text = "";
            }

            dt_1.Dispose();
        }

        private void pop_Port_3_To_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_3_To.Text == "")
            {
                txt_Port_3_To_Name.Text = "";
                return;
            }

            dt_1 = f_co_air_port.get_AIR_Port(pop_Port_3_To.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Port_3_To_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Port_3_To.Text = "";
                txt_Port_3_To_Name.Text = "";
            }

            dt_1.Dispose();
        }

        private void cmd_Del_1_Click(object sender, EventArgs e)
        {
            pop_Port_1_From.Text = "";
            txt_Port_1_From_Name.Text = "";
            pop_Port_1_To.Text = "";
            txt_Port_1_To_Name.Text = "";
            txt_Port_1_FLTNo.Text = "";
            dtm_Port_1_ETD.EditValue = null;
            txt_Port_1_ETD_Time.Text = "";
            txt_Port_1_ETD_Time.EditValue = null;
            dtm_Port_1_ETA.EditValue = null;
            txt_Port_1_ETA_Time.Text = "";
            txt_Port_1_ETA_Time.EditValue = null;
        }

        private void cmd_Del_2_Click(object sender, EventArgs e)
        {
            pop_Port_2_From.Text = "";
            txt_Port_2_From_Name.Text = "";
            pop_Port_2_To.Text = "";
            txt_Port_2_To_Name.Text = "";
            txt_Port_2_FLTNo.Text = "";
            dtm_Port_2_ETD.EditValue = null;
            txt_Port_2_ETD_Time.Text = "";
            txt_Port_2_ETD_Time.EditValue = null;
            dtm_Port_2_ETA.EditValue = null;
            txt_Port_2_ETA_Time.Text = "";
            txt_Port_2_ETA_Time.EditValue = null;
        }

        private void cmd_Del_3_Click(object sender, EventArgs e)
        {
            pop_Port_3_From.Text = "";
            txt_Port_3_From_Name.Text = "";
            pop_Port_3_To.Text = "";
            txt_Port_3_To_Name.Text = "";
            txt_Port_3_FLTNo.Text = "";
            dtm_Port_3_ETD.EditValue = null;
            txt_Port_3_ETD_Time.Text = "";
            txt_Port_3_ETD_Time.EditValue = null;
            dtm_Port_3_ETA.EditValue = null;
            txt_Port_3_ETA_Time.Text = "";
            txt_Port_3_ETA_Time.EditValue = null;
        }

        private void cmd_HBL_No_Save_Click(object sender, EventArgs e)
        {
            cbo_HBL_No.Text = "";
            cbo_HBL_No.Properties.Items.Clear();

            if (lst_HBL_No.Items.Count > 0)
            {
                for (int i = 0; i < lst_HBL_No.Items.Count; i++)
                {
                    cbo_HBL_No.Properties.Items.Add(lst_HBL_No.Items[i].ToString());
                }

                cbo_HBL_No.Text = lst_HBL_No.Items[0].ToString();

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

        private void cmd_HBL_No_List_Click(object sender, EventArgs e)
        {
            txt_HBL_No.Text = "";
            lst_HBL_No.Items.Clear();

            pnl_HBL_No_List.Location = new Point(427, 120);
            pnl_HBL_No_List.Visible = true;

            dt_1 = f_om_booking.get_House_Detail(txt_B_REF_No.Text.Trim());

            for (int i = 0; i < dt_1.Rows.Count; i++)
            {
                lst_HBL_No.Items.Add(dt_1.Rows[i]["hbl_no"].ToString());
            }
        }
    }
}