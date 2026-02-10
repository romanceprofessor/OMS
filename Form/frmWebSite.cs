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
using DevExpress.Utils;

using System.Data.SqlClient;
using OMS.SQL;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmWebSite : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_1 = new DataTable();

        public frmWebSite()
        {
            InitializeComponent();
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            if (txt_URL.Text.Trim() == "")
            {
                XtraMessageBox.Show("URL is not exists.", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                System.Diagnostics.Process.Start(txt_URL.Text.Trim());
            }
        }

        private void simpleButton1_Click(object sender, EventArgs e)
        {
            //web_Br.GoForward();
        }

        private void simpleButton2_Click(object sender, EventArgs e)
        {
            //web_Br.GoBack();
        }

        private void web_Br_CanGoBackChanged(object sender, EventArgs e)
        {
            simpleButton2.Enabled = web_Br.CanGoBack;
        }


        private void frmWebSite_Load(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor;
           
            //=====
            dt_1 = f_om_web_info.get_Web_Info();
            lst_WebSite.Items.Clear();
            for (int i = 0; i <= dt_1.Rows.Count - 1; i++)
            {
                lst_WebSite.Items.Add(dt_1.Rows[i]["WEB_SITE"].ToString().Trim());
            }
            dt_1.Dispose();
        }

        private void web_Br_DocumentCompleted(object sender, WebBrowserDocumentCompletedEventArgs e)
        {
            //=====
            Cursor.Current = Cursors.Default;
            Application.DoEvents();
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            dt_1.Dispose();
            this.Close();
        }

        private void frmWebSite_FormClosed(object sender, FormClosedEventArgs e)
        {
            dt_1.Dispose();
        }

        private void search_WebSite()
        {
            //=====
            Cursor.Current = Cursors.WaitCursor;

            txt_Web_No.Text = "";
            txt_ID.Text = "";
            txt_Company_ID.Text = "";
            txt_Password.Text = "";
            txt_Web_Site.Text = "";
            txt_URL.Text = "";
            txt_Carr_Liner.Text = "";

            //=====
            DataRow[] dr_Imsi = dt_1.Select("WEB_SITE = " + "'" + lst_WebSite.Text.Trim() + "'");
            if (dr_Imsi.Length > 0)
            {
                if (Common.comVarWeb_Used_ACL == "Y")
                {
                    //======
                    txt_Web_No.Text = dr_Imsi[0]["WEB_NO"].ToString().Trim();
                    txt_ID.Text = dr_Imsi[0]["WEB_ID"].ToString().Trim();
                    txt_Company_ID.Text = dr_Imsi[0]["WEB_COMPANY_ID"].ToString().Trim();
                    txt_Password.Text = dr_Imsi[0]["WEB_PASSWORD"].ToString().Trim();
                    txt_Web_Site.Text = dr_Imsi[0]["WEB_SITE"].ToString().Trim();
                    txt_Carr_Liner.Text = dr_Imsi[0]["CARR_LINER"].ToString().Trim();
                }
                else
                {
                    txt_ID.Text = "*****";
                    txt_Company_ID.Text = "*****";
                    txt_Password.Text = "******";
                }

                txt_URL.Text = dr_Imsi[0]["WEB_URL"].ToString().Trim();
            }

            Cursor.Current = Cursors.WaitCursor;
            Application.DoEvents();
        }

        private void lst_WebSite_DoubleClick(object sender, EventArgs e)
        {
            //=====
            search_WebSite();

            //=====
            if (txt_URL.Text.Trim() == "")
            {
                XtraMessageBox.Show("URL is not exists.", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                System.Diagnostics.Process.Start(txt_URL.Text.Trim());
            }

            //web_Br.ScriptErrorsSuppressed = true;
            //web_Br.Navigate(sURL_txt); Application.DoEvents();
        }

        private void cmd_Child_View_Click(object sender, EventArgs e)
        {
            //int iHap, iResult;
            string txtURL = "";

            txtURL = txt_URL.Text.Trim();

            System.Diagnostics.Process.Start(txtURL);

            //web_Br.ScriptErrorsSuppressed = true;
            //web_Br.Navigate(txtURL); Application.DoEvents();

            //frmWebSite_extend frm = new frmWebSite_extend();
            //frm.web_Br.ScriptErrorsSuppressed = true;
            //frm.web_Br.Navigate(txt_URL.Text.Trim());
            //frm.Show();
        }

        private void cmd_Insert_Click(object sender, EventArgs e)
        {
            DataTable dt_1 = new DataTable();
            SqlDataReader dr_1 = null;
            
            string stxt_ID = null, stxt_URL = null, stxt_Site = null, stxt_Company_id = null;
            string stxt_Password = null, stxt_Carr_liner = null, stxt_Web_No = null ;

            int iResult=0;
            int iWeb_No=0;

            stxt_ID = txt_ID.Text.Trim();
            stxt_URL = txt_URL.Text.Trim();
            stxt_Site = txt_Web_Site.Text.Trim();
            stxt_Company_id = txt_Company_ID.Text.Trim();
            stxt_Password = txt_Password.Text.Trim();
            stxt_Carr_liner = txt_Carr_Liner.Text.Trim();

            if (stxt_Site == "")
            {
                XtraMessageBox.Show("Please enter [Web-Site] name.        ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_Web_Site.Focus();
                return;
            }

            dt_1 = f_om_web_info.selectOne_Web_Info(stxt_Site);
            if (dt_1.Rows.Count > 0)
            {
                XtraMessageBox.Show("["+stxt_Site+"] is already exists.", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                dr_1 = f_om_web_info.get_Web_Info_Max_No();
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    if (dr_1["web_no"].ToString().Trim() != "")
                    {
                        iWeb_No = int.Parse(dr_1["web_no"].ToString().Trim()) + 1;
                        stxt_Web_No = iWeb_No.ToString("000").Trim();
                    }
                }
                else
                {
                    iWeb_No = 1;
                    stxt_Web_No = iWeb_No.ToString("000").Trim();
                }
                dr_1.Close();

                iResult = f_om_web_info.insert_Web_Info(stxt_Web_No, stxt_Site, stxt_URL, stxt_ID, stxt_Company_id, stxt_Password, stxt_Carr_liner);

                if (iResult > 0)
                {
                    MessageBox.Show("Insert successful");

                    txt_Web_No.Text = "";
                    txt_ID.Text = "";
                    txt_URL.Text = "";
                    txt_Web_Site.Text = "";
                    txt_Company_ID.Text = "";
                    txt_Password.Text = "";
                    txt_Carr_Liner.Text = "";

                    frmWebSite_Load(null, null);
                }
                else
                {
                    XtraMessageBox.Show("Insert failed. Please try again.", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            dt_1.Dispose();
            if (dr_1 != null) dr_1.Dispose();

        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //===== [2018.01.04 조현아]
            string sDept_ID = null;
            string sWeb_site = null;
            string sWeb_No = null;
            string sResult = null;
            
            //=====
            sDept_ID = Common.comVarUserDEPT;
            sWeb_site = lst_WebSite.Text.Trim();
            sWeb_No = txt_Web_No.Text.Trim();

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            if (sWeb_site.Length > 0)
            {
                if (sDept_ID == "운영팀" || sDept_ID == "전산팀" || sDept_ID == "해외영업팀" || Common.comVarUserDEPT == "해운수출팀" || Common.comVarUserDEPT == "해운수입팀")
                {
                    //======
                    if (XtraMessageBox.Show("Are you sure you want to delete ["+sWeb_site+"] ?     ", "[ Delete Web Site ]", MessageBoxButtons.YesNo,MessageBoxIcon.Stop) == DialogResult.Yes)
                    {
                        sResult = f_om_web_info.delete_Web_Info_No(sWeb_No);
                        if (sResult == "DELETE")
                        {
                            XtraMessageBox.Show("Delete successful.....!     ", "[ Delete Web Site ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            //MessageBox.Show("Delete successful");
                            frmWebSite_Load(null, null);

                            txt_Web_No.Text = "";
                            txt_Web_Site.Text = "";
                            txt_ID.Text = "";
                            txt_Password.Text = "";
                            txt_URL.Text = "";
                            txt_Company_ID.Text = "";
                            txt_Carr_Liner.Text = "";
                        }
                        else
                        {
                            XtraMessageBox.Show("Delete failed. Please try again.", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                }
                else
                {
                    XtraMessageBox.Show("No Delete privilege.....!   ", "[ Delete ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void lst_WebSite_Click(object sender, EventArgs e)
        {
            //=====
            search_WebSite();
        }

        private void cmdModify_Click(object sender, EventArgs e)
        {
            SqlDataReader dr_1 = null;

            string stxt_ID = null, stxt_URL = null, stxt_Site = null, stxt_Company_id = null;
            string stxt_Password = null, stxt_Carr_liner = null, stxt_Web_No = null;
            string sResult = null;

            stxt_Web_No = txt_Web_No.Text.Trim();
            stxt_ID = txt_ID.Text.Trim();
            stxt_URL = txt_URL.Text.Trim();
            stxt_Site = txt_Web_Site.Text.Trim();
            stxt_Company_id = txt_Company_ID.Text.Trim();
            stxt_Password = txt_Password.Text.Trim();
            stxt_Carr_liner = txt_Carr_Liner.Text.Trim();

            if (stxt_Web_No == "")
            {
                XtraMessageBox.Show("Please select [Web-Site].        ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            dr_1 = f_om_web_info.get_Web_Info_No(stxt_Web_No);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                //======
                if (XtraMessageBox.Show("Are you sure you want to modify [" + dr_1["web_site"].ToString().Trim() + "] ?     ", "[ Modify Web Site ]", MessageBoxButtons.YesNo, MessageBoxIcon.Stop) == DialogResult.Yes)
                {
                    sResult = f_om_web_info.update_Web_Info(stxt_Web_No, stxt_Site, stxt_URL, stxt_ID, stxt_Company_id, stxt_Password, stxt_Carr_liner);
                    if (sResult == "MODIFY")
                    {
                        XtraMessageBox.Show("Modify successful.....!     ", "[ Modify Web Site ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        //MessageBox.Show("Delete successful");
                        frmWebSite_Load(null, null);
                    }
                    else
                    {
                        XtraMessageBox.Show("Modify failed. Please try again.", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
            dr_1.Close();
            if (dr_1 != null) dr_1.Dispose();
        }
    }
}