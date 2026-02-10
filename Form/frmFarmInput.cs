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

using System.Data.SqlClient;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;

using OMS.SQL;

namespace OMS.Form
{
    public partial class frmFarmInput : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_1 = new DataTable();
        SqlDataReader dr_1;
        SqlDataReader dr_2;

        public frmFarmInput()
        {
            InitializeComponent();
        }

        private void pop_CUST_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer_attribute.get_Customer_Attribute("", "FARM");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ FARMMING CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_FM_CS_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_user.Get_USER_1(" '25', '30', '35', '40' ");
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CS PIC USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_FM_Sales_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_user.Get_USER();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ SALES USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void frmFarmInput_Load(object sender, EventArgs e)
        {
            //=====
            cbo_Farm_Status.Properties.Items.Add("1. Farming Seeking");
            cbo_Farm_Status.Properties.Items.Add("2. Farming Beginning");
            cbo_Farm_Status.Properties.Items.Add("3. Farming Middle");
            cbo_Farm_Status.Properties.Items.Add("4. Farming Last");
            cbo_Farm_Status.Properties.Items.Add("5. Farming Close");
            cbo_Farm_Status.Text = "1. Farming Seeking";
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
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
                case "[ FARMMING CUSTOMER CODE ]": { pop_Cust_ID.Text = sCode; break; }
                case "[ SALES USER CODE ]": { pop_FM_Sales.Text = sCode; break; }
                case "[ CS PIC USER CODE ]": { pop_FM_CS.Text = sCode; break; }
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
            pop_FM_Sales.ClosePopup();
            pop_FM_CS.ClosePopup();

            //=====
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
                    case "[ FARMMING CUSTOMER CODE ]": { search_Code_Grid_View("CUST_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ SALES USER CODE ]": { search_Code_Grid_View("USER_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ CS PIC USER CODE ]": { search_Code_Grid_View("USER_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    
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

        private void pop_FM_Sales_KeyDown(object sender, KeyEventArgs e)
        {
            ////=====
            //if (e.KeyCode == Keys.Enter)
            //{
            //    //=====
            //    if (pop_FM_Sales.Text.Trim() == "")
            //    {
            //        txt_FM_Sales_Name.Text = "";
            //        pop_FM_CS.Focus();
            //        return;
            //    }

            //    //=====
            //    dt_1 = f_co_user.Get_USER(pop_FM_Sales.Text.Trim());
            //    if (dt_1.Rows.Count > 0)
            //    {
            //        txt_FM_Sales_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
            //        pop_FM_CS.Focus();
            //    }
            //    else
            //    {
            //        XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //        txt_FM_Sales_Name.Text = "";
            //        pop_FM_Sales.Focus();
            //    }
            //    dt_1.Dispose();
            //}
        }

        private void pop_FM_CS_KeyDown(object sender, KeyEventArgs e)
        {
            ////=====
            //if (e.KeyCode == Keys.Enter)
            //{
            //    //=====
            //    if (pop_FM_CS.Text.Trim() == "")
            //    {
            //        txt_FM_CS_Name.Text = "";
            //        cbo_Farm_Status.Focus();
            //        return;
            //    }

            //    //=====
            //    dt_1 = f_co_user.Get_USER(pop_FM_CS.Text.Trim());
            //    if (dt_1.Rows.Count > 0)
            //    {
            //        txt_FM_CS_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
            //        cbo_Farm_Status.Focus();
            //    }
            //    else
            //    {
            //        XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //        txt_FM_CS_Name.Text = "";
            //        pop_FM_CS.Focus();
            //    }
            //    dt_1.Dispose();
            //}
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sProcess_Status, sWriteBy_ID;

            //=====
            formClear();

            sWriteBy_ID = "";
            Application.DoEvents();

            //=====
            Cursor.Current = Cursors.WaitCursor;

            dr_1 = f_om_farm_main_1.get_Farm_Main_1(pop_Cust_ID.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();

                //=====
                txt_OO_Exist.Text = dr_1["EXIST_OO_AREA"].ToString().Trim();
                txt_OI_Exist.Text = dr_1["EXIST_OI_AREA"].ToString().Trim();
                txt_AO_Exist.Text = dr_1["EXIST_AO_AREA"].ToString().Trim();
                txt_AI_Exist.Text = dr_1["EXIST_AI_AREA"].ToString().Trim();
                txt_OO_Enable.Text = dr_1["ENABLE_OO_AREA"].ToString().Trim();
                txt_OI_Enable.Text = dr_1["ENABLE_OI_AREA"].ToString().Trim();
                txt_AO_Enable.Text = dr_1["ENABLE_AO_AREA"].ToString().Trim();
                txt_AI_Enable.Text = dr_1["ENABLE_AI_AREA"].ToString().Trim();
                txt_OO_Farm.Text = dr_1["FARM_OO_AREA"].ToString().Trim();
                txt_OI_Farm.Text = dr_1["FARM_OI_AREA"].ToString().Trim();
                txt_AO_Farm.Text = dr_1["FARM_AO_AREA"].ToString().Trim();
                txt_AI_Farm.Text = dr_1["FARM_AI_AREA"].ToString().Trim();

                pop_FM_Sales.Text = dr_1["SALES_ID"].ToString().Trim();
                txt_FM_Sales_Name.Text = dr_1["SALES_NAME"].ToString().Trim();
                pop_FM_CS.Text = dr_1["CS_ID"].ToString().Trim();
                txt_FM_CS_Name.Text = dr_1["CS_NAME"].ToString().Trim();

                sProcess_Status = dr_1["PROCESS_STATUS"].ToString().Trim();
                cbo_Farm_Status.Text = sProcess_Status;

                if (sProcess_Status.Substring(0, 1) == "5")
                {rad_Lock.Checked = true; rad_Unlock.Checked = false;}
                else
                { rad_Lock.Checked = false; rad_Unlock.Checked = true; }

                mom_Fail_Reason.Text = dr_1["FARM_F_REASON"].ToString().Trim();

                sWriteBy_ID = dr_1["W_ID"].ToString().Trim();

                //=====
                display_Farm_Sub_1();

                //=====
                display_Farm_Sub_2();

            }
            else
            {
                //=====
                rad_Lock.Checked = false; rad_Unlock.Checked = true;
                txt_OO_Exist.Focus();
            }
            dr_1.Close();

            //===== Write By
            if (sWriteBy_ID != "")
            {
                DataTable dt_Imsi = new DataTable();

                dt_Imsi = f_co_user.Get_USER(sWriteBy_ID);

                txt_WriteBy.Text = sWriteBy_ID;
                txt_WriteBy_Name.Text = dt_Imsi.Rows[0]["USER_KNAME"].ToString();

                dt_Imsi.Dispose();
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void display_Farm_Sub_1()
        {
            //=====
            lst_M_Date.Items.Clear();

            dr_2 = f_om_farm_sub_1.get_Farm_Sub_1(pop_Cust_ID.Text.Trim());
            if (dr_2.HasRows)
            {
                dr_2.Read();
                lst_M_Date.Items.Add(Common.convert_8_DateTime(dr_2["M_DATE"].ToString().Trim()));
                dtm_Meeting_DT.Text = dr_2["M_DATE"].ToString().Trim();

                while (dr_2.Read())
                {
                    lst_M_Date.Items.Add(Common.convert_8_DateTime(dr_2["M_DATE"].ToString().Trim()));
                }
            }
            dr_2.Close();

            //=====
            cmd_Sub_Search_Click(null, null);
        }

        private void display_Farm_Sub_2()
        {
            //=====
            mom_Needs.Text = "";

            dr_2 = f_om_farm_sub_2.get_Farm_Sub_2(pop_Cust_ID.Text.Trim());
            if (dr_2.HasRows)
            {
                dr_2.Read();
                mom_Needs.Text = dr_2["M_REQ"].ToString().Trim();
            }
            dr_2.Close();
        }

        private void formClear()
        {
            //=====
            txt_OO_Exist.Text = ""; txt_OI_Exist.Text = ""; txt_AO_Exist.Text = ""; txt_AI_Exist.Text = "";
            txt_OO_Enable.Text = ""; txt_OI_Enable.Text = ""; txt_AO_Enable.Text = ""; txt_AI_Enable.Text = "";
            txt_OO_Farm.Text = ""; txt_OI_Farm.Text = ""; txt_AO_Farm.Text = ""; txt_AI_Farm.Text = "";

            pop_FM_Sales.Text = ""; txt_FM_Sales_Name.Text = ""; pop_FM_CS.Text = ""; txt_FM_CS_Name.Text = "";
            cbo_Farm_Status.Text = "1. Farming Seeking";
            dtm_Meeting_DT.Text = ""; mom_Meet_Contents.Text = ""; mom_Needs.Text = ""; mom_Fail_Reason.Text = "";

            lst_M_Date.Items.Clear();

            txt_WriteBy.Text = ""; txt_WriteBy_Name.Text = "";
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "";
            string sMeeting_Date = "";
            string sTemp_Str = "";
            string sExist_OO = "", sExist_OI = "", sExist_AO = "", sExist_AI = "";
            string sEnable_OO = "", sEnable_OI = "", sEnable_AO = "", sEnable_AI = "";
            string sFarm_OO = "", sFarm_OI = "", sFarm_AO = "", sFarm_AI = "";

            //=====
            if (txt_Cust_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show("Farmming Customer Code not found.   not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            if (rad_Lock.Checked == true)
            {
                XtraMessageBox.Show("Farmming Data Closed.    not Save...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            if (txt_OO_Exist.Text != "") sExist_OO = "OE";
            if (txt_OI_Exist.Text != "") sExist_OI = "OI";
            if (txt_AO_Exist.Text != "") sExist_AO = "AE";
            if (txt_AI_Exist.Text != "") sExist_AI = "AI";

            if (txt_OO_Enable.Text != "") sEnable_OO = "OE";
            if (txt_OI_Enable.Text != "") sEnable_OI = "OI";
            if (txt_AO_Enable.Text != "") sEnable_AO = "AE";
            if (txt_AI_Enable.Text != "") sEnable_AI = "AI";

            if (txt_OO_Farm.Text != "") sFarm_OO = "OE";
            if (txt_OI_Farm.Text != "") sFarm_OI = "OI";
            if (txt_AO_Farm.Text != "") sFarm_AO = "AE";
            if (txt_AI_Farm.Text != "") sFarm_AI = "AI";

            //===== Save
            dr_1 = f_om_farm_main_1.get_Farm_Main_1(pop_Cust_ID.Text.Trim());
            if (dr_1.HasRows)
            {
                //===== Update
                dr_1.Close();

                DialogResult sYesNo = XtraMessageBox.Show("Would you like to up-date...?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                //=====
                sResult = f_om_farm_main_1.update_Farm_Main_1(pop_Cust_ID.Text.Trim(), txt_Cust_Name.Text.Trim(),  pop_FM_Sales.Text.Trim(), txt_FM_Sales_Name.Text.Trim(),
                                                              pop_FM_CS.Text.Trim(),   txt_FM_CS_Name.Text.Trim(),
                                                              sExist_OO,               txt_OO_Exist.Text.Trim(),   sExist_OI,  txt_OI_Exist.Text.Trim(),  sExist_AO,  txt_AO_Exist.Text.Trim(),  sExist_AI,  txt_AI_Exist.Text.Trim(),
                                                              sEnable_OO,              txt_OO_Enable.Text.Trim(),  sEnable_OI, txt_OI_Enable.Text.Trim(), sEnable_AO, txt_AO_Enable.Text.Trim(), sEnable_AI, txt_AI_Enable.Text.Trim(),
                                                              sFarm_OO,                txt_OO_Farm.Text.Trim(),    sFarm_OI,   txt_OI_Farm.Text.Trim(),   sFarm_AO,   txt_AO_Farm.Text.Trim(),   sFarm_AI,   txt_AI_Farm.Text.Trim(), 
                                                              cbo_Farm_Status.Text,    mom_Fail_Reason.Text.Trim());

                if (sResult == "UPDATE" && dtm_Meeting_DT.Text.Trim() != "")
                {
                    //=====
                    sMeeting_Date = dtm_Meeting_DT.Text.Trim().Replace("-", "").Replace("_", "");

                    dr_1 = f_om_farm_sub_1.get_Farm_Sub_1(pop_Cust_ID.Text.Trim(), sMeeting_Date);
                    if (dr_1.HasRows)
                    {
                        //===== Update
                        sTemp_Str = mom_Meet_Contents.Text.Trim().Replace("'", "`");
                        sResult = f_om_farm_sub_1.update_Farm_Sub_1(pop_Cust_ID.Text.Trim(), sMeeting_Date, sTemp_Str);
                    }
                    else
                    {
                        //===== Insert
                        sTemp_Str = mom_Meet_Contents.Text.Trim().Replace("'", "`");
                        sResult = f_om_farm_sub_1.save_Farm_Sub_1(pop_Cust_ID.Text.Trim(), sMeeting_Date, sTemp_Str);
                    }
                    dr_1.Close();

                    //===== 고객 요청사항 Save
                    dr_2 = f_om_farm_sub_2.get_Farm_Sub_2(pop_Cust_ID.Text.Trim());

                    if (dr_2.HasRows)
                    {
                        //===== Update
                        sTemp_Str = mom_Needs.Text.Trim().Replace("'", "`");
                        sResult = f_om_farm_sub_2.update_Farm_Sub_2(pop_Cust_ID.Text.Trim(), sTemp_Str);
                    }
                    else
                    {
                        //===== Insert
                        sTemp_Str = mom_Needs.Text.Trim().Replace("'", "`");
                        sResult = f_om_farm_sub_2.save_Farm_Sub_2(pop_Cust_ID.Text.Trim(), sTemp_Str);
                    }
                    dr_2.Close();
                }

                //=====
                cmd_Search_Click(null, null);

            }
            else
            {
                //===== Insert
                dr_1.Close();

                DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ New Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                //=====
                sResult = f_om_farm_main_1.save_Farm_Main_1(pop_Cust_ID.Text.Trim(), txt_Cust_Name.Text.Trim(),  pop_FM_Sales.Text.Trim(), txt_FM_Sales_Name.Text.Trim(),
                                                            pop_FM_CS.Text.Trim(),   txt_FM_CS_Name.Text.Trim(),
                                                            sExist_OO,               txt_OO_Exist.Text.Trim(),   sExist_OI,  txt_OI_Exist.Text.Trim(),  sExist_AO,  txt_AO_Exist.Text.Trim(),  sExist_AI,  txt_AI_Exist.Text.Trim(),
                                                            sEnable_OO,              txt_OO_Enable.Text.Trim(),  sEnable_OI, txt_OI_Enable.Text.Trim(), sEnable_AO, txt_AO_Enable.Text.Trim(), sEnable_AI, txt_AI_Enable.Text.Trim(),
                                                            sFarm_OO,                txt_OO_Farm.Text.Trim(),    sFarm_OI,   txt_OI_Farm.Text.Trim(),   sFarm_AO,   txt_AO_Farm.Text.Trim(),   sFarm_AI,   txt_AI_Farm.Text.Trim(), 
                                                            cbo_Farm_Status.Text,    mom_Fail_Reason.Text.Trim());

                if (sResult == "SAVE" && dtm_Meeting_DT.Text.Trim() != "")
                {
                    //=====
                    sMeeting_Date = dtm_Meeting_DT.Text.Trim().Replace("-", "").Replace("_", "");

                    dr_1 = f_om_farm_sub_1.get_Farm_Sub_1(pop_Cust_ID.Text.Trim(), sMeeting_Date);
                    if (dr_1.HasRows)
                    {
                        //===== Update
                        sTemp_Str = mom_Meet_Contents.Text.Trim().Replace("'", "`");
                        sResult = f_om_farm_sub_1.update_Farm_Sub_1(pop_Cust_ID.Text.Trim(), sMeeting_Date, sTemp_Str);
                    }
                    else
                    {
                        //===== Insert
                        sTemp_Str = mom_Meet_Contents.Text.Trim().Replace("'", "`");
                        sResult = f_om_farm_sub_1.save_Farm_Sub_1(pop_Cust_ID.Text.Trim(), sMeeting_Date, sTemp_Str);
                    }
                    dr_1.Close();

                    //===== 고객 요청사항 Save
                    dr_2 = f_om_farm_sub_2.get_Farm_Sub_2(pop_Cust_ID.Text.Trim());

                    if (dr_2.HasRows)
                    {
                        //===== Update
                        sTemp_Str = mom_Needs.Text.Trim().Replace("'", "`");
                        sResult = f_om_farm_sub_2.update_Farm_Sub_2(pop_Cust_ID.Text.Trim(), sTemp_Str);
                    }
                    else
                    {
                        //===== Insert
                        sTemp_Str = mom_Needs.Text.Trim().Replace("'", "`");
                        sResult = f_om_farm_sub_2.save_Farm_Sub_2(pop_Cust_ID.Text.Trim(), sTemp_Str);
                    }
                    dr_2.Close();
                }

                //=====
                cmd_Search_Click(null, null);

            }

        }

        private void cmd_Sub_Search_Click(object sender, EventArgs e)
        {
            //=====
            mom_Meet_Contents.Text = "";

            //=====
            dr_1 = f_om_farm_sub_1.get_Farm_Sub_1(pop_Cust_ID.Text.Trim(), dtm_Meeting_DT.Text.Trim().Replace("-", "").Replace("_", ""));
            if (dr_1.HasRows)
            {
                dr_1.Read();

                mom_Meet_Contents.Text = dr_1["M_CONTENTS"].ToString().Trim();
            }
            dr_1.Close();

        }

        private void lst_M_Date_DoubleClick(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor;

            dtm_Meeting_DT.Text = lst_M_Date.Text;
            dtm_Meeting_DT.Focus();

            //=====
            cmd_Sub_Search_Click(null, null);

            //=====
            //display_Farm_Sub_2();

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Delete_Contents_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "";

            //=====
            if (txt_Cust_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show("Farmming Customer Code not found.   not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("(" + dtm_Meeting_DT.Text + ") " + "Would you like to delete(Meeting Contents) it...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            sResult = f_om_farm_sub_1.delete_Farm_Sub_1(pop_Cust_ID.Text.Trim(), dtm_Meeting_DT.Text.Trim().Replace("-", "").Replace("_", ""));

            display_Farm_Sub_1();
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "";

            //=====
            if (txt_Cust_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show("Farmming Customer Code not found.   not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            if (rad_Lock.Checked == true)
            {
                XtraMessageBox.Show("Farmming Data Closed.    not Save...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            sResult = f_om_farm_main_1.delete_Farm_Main_1(pop_Cust_ID.Text.Trim());
            sResult = f_om_farm_sub_1.delete_Farm_Sub_1(pop_Cust_ID.Text.Trim());

            //=====
            formClear();

        }

        private void cmd_Print_Click(object sender, EventArgs e)
        {
            //=====
            XtraMessageBox.Show("개발중.....");
        }

        private void pop_Cust_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Cust_ID.Text == "")
            {
                txt_Cust_Name.Text = "";
                return;
            }


            dt_1 = f_co_customer_attribute.get_Customer_Attribute(pop_Cust_ID.Text.Trim(), "FARM");
            if (dt_1.Rows.Count > 0)
            {
                //=====
                txt_Cust_Name.Text = dt_1.Rows[0]["CUST_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Farmming Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Cust_ID.Text = "";
                txt_Cust_Name.Text = "";
            }
            dt_1.Dispose();
           
        }

        private void lst_M_Date_Click(object sender, EventArgs e)
        {
            //=====
            lst_M_Date_DoubleClick(null, null);
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                grd_Help1_DoubleClick(null, null);
            }
        }

        private void cmd_ALL_View_Click(object sender, EventArgs e)
        {
            //=====
            string s_M_date = "", s_M_Content = "";

            //=====
            mom_ALL_View.Text = "";

            //=====
            dr_1 = f_om_farm_sub_1.get_Farm_Sub_1(pop_Cust_ID.Text.Trim());
            if (dr_1.HasRows)
            {
                //=====
                s_M_date = ""; s_M_Content = "";

                while(dr_1.Read())
                {
                    s_M_date = dr_1["M_DATE"].ToString().Trim();
                    s_M_Content = dr_1["M_CONTENTS"].ToString().Trim();

                    if (s_M_date != "")
                    {
                        if (mom_ALL_View.Text == "")
                            mom_ALL_View.Text = "[ " + Common.convert_8_DateTime(s_M_date) + " ]" + "\r\n" + s_M_Content;
                        else
                            mom_ALL_View.Text = mom_ALL_View.Text + "\r\n" + "\r\n" + "[ " + Common.convert_8_DateTime(s_M_date) + " ]" + "\r\n" + s_M_Content;
                    }
                }
            }
            dr_1.Close();

            //=====
            pnl_Meeting.Location = new Point(73, 8);
            pnl_Meeting.Visible = true;

            mom_ALL_View.Focus();
        }

        private void cmd_View_Close_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Meeting.Visible = false;
        }


        private void pop_FM_Sales_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_Sales.Text.Trim() == "")
            {
                txt_FM_Sales_Name.Text = "";
                //pop_FM_CS.Focus();
                return;
            }

            //=====
            dt_1 = f_co_user.Get_USER(pop_FM_Sales.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_FM_Sales_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
                //pop_FM_CS.Focus();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_FM_Sales_Name.Text = "";
                //pop_FM_Sales.Focus();
            }
            dt_1.Dispose();  
        }

        private void pop_FM_CS_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_CS.Text.Trim() == "")
            {
                txt_FM_CS_Name.Text = "";
                //cbo_Farm_Status.Focus();
                return;
            }

            //=====
            dt_1 = f_co_user.Get_USER(pop_FM_CS.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_FM_CS_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
                //cbo_Farm_Status.Focus();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_FM_CS_Name.Text = "";
                //pop_FM_CS.Focus();
            }
            dt_1.Dispose();
        }

        
        
    }
}