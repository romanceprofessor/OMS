using DevExpress.LookAndFeel;
using DevExpress.XtraBars.Helpers;
using DevExpress.XtraEditors;
using DevExpress.XtraSplashScreen;
using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.Form;
using F_LOGIS_CODE.Form;
using F_LOGIS_CODE.SQL;
using OMS.Form;
using OMS.SQL;
using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web;
using System.Windows.Forms;


namespace OMS
{
    public partial class frmMain_view : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        //=====
        private object lockObject = new object();

        // Multi Form
        public static frmMain_view _Main_Frm;

        public static frmBookingSearch _frmBookingSearch = null;
        public static frmBookingStatus _frmBookingStatus = null;
        public static frmBookingStatus_1 _frmBookingStatus_1 = null;
        public static frmBookingInput _frmBookingInput = null;
        public static frmBookingInput_SO _frmBookingInput_SO = null;
        public static frmBookingInput_SI _frmBookingInput_SI = null;
        public static frmBookingInput_AO _frmBookingInput_AO = null;
        public static frmBookingTracing _frmBookingTracing = null;
        public static frmBookingGraphic _frmBookingGraphic = null;
        public static frmBookingDaily_Report _frmBookingDaily_Report = null;
        public static frmBooking_V_Trend _frmBooking_V_Trend = null;
        public static frmTruck_Status _frmTruck_Status = null;
        public static frmTruck_BL_Input _frmTruck_BL_Input = null;
        public static frmDashBoard_1 _frmDashBoard_1 = null;
        //public static frmDashBoard_2 _frmDashBoard_2 = null;
        public static frmDashBoard_4 _frmDashBoard_4 = null;

        //public static frmLiquidation_Status _frmLiquidation_Status = null;
        public static frmLiquidation_Status_1 _frmLiquidation_Status_1 = null;

        public static frmRate_C_Point _frmRate_C_Point = null;
        public static frmRateInput _frmRateInput = null;
        public static frmRate_CarGo_Search _frmRate_CarGo_Search = null;
        public static frmQuotation_Input _frmQuotation_Input = null;
        public static frmQuotation_Search _frmQuotation_Search = null;
        public static frmFarmSearch _frmFarmSearch = null;
        public static frmFarmInput _frmFarmInput = null;
        public static frmForman _frmForman = null;
        public static frmSales_Search _frmSales_Search = null;
        public static frmSales_Input _frmSales_Input = null;
        public static frmMailSetting _frmMailSetting = null;
        public static frmWebSite _frmWebSite = null;
        public static frmUser _frmUser = null;
        public static frmCustomer _frmCustomer = null;
        public static frmAirPortCode _frmAirPortCode = null;
        public static frmSeaPortCode _frmSeaPortCode = null;
        public static frmAreaCode _frmAreaCode = null;
        public static frmNationCode _frmNationCode = null;
        public static frmCurrencyCode _frmCurrencyCode = null;
        public static frmFreightCode _frmFreightCode = null;
        public static frmItemCode _frmItemCode = null;
        public static frmShedCode _frmShedCode = null;
        public static frmExchangeCode _frmExchangeCode = null;
        public static frmVersion _frmVersion = null;
        public static frmNot_Close_Status _frmNot_Close_Status = null;
        public static frmBooking_Unused _frmBooking_Unused = null;

        //=====
        private const int WM_POWERBROADCAST = 0x218;
        private const int PBT_APMQUERYSUSPEND = 0x0;
        private const int PBT_APMRESUMESUSPEND = 0x7;
        private const int PBT_APMSUSPEND = 0x4;

        private int iBlock_count = 0;

        static public SqlConnection Conn;

           
     

        //=====
        Point PanelMouseDownLocation;

        // 배경화면 변경
        const int SPI_SETDESKWALLPAPER = 20;
        const int SPIF_UPDATEINIFILE = 0x01;
        const int SPIF_SENDWININICHANGE = 0x02;

        [DllImport("user32.dll", CharSet = CharSet.Auto)]

        static extern int SystemParametersInfo(int uAction, int uParam, string lpvParam, int fuWinIni);

        public enum Style : int
        {
            Tiled,
            Centered,
            Stretched
        }

        public static void Set(string wpaper, Style style)
        {
            System.Drawing.Image img = Properties.Resources.bg_black;
            string tempPath = Path.Combine(Path.GetTempPath(), "wallpaper.bmp");
            img.Save(tempPath, System.Drawing.Imaging.ImageFormat.Bmp);

            Microsoft.Win32.RegistryKey key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Control Panel\Desktop", true);
            if (style == Style.Stretched)
            {
                key.SetValue(@"WallpaperStyle", 2.ToString());
                key.SetValue(@"TileWallpaper", 0.ToString());
            }
            if (style == Style.Centered)
            {
                key.SetValue(@"WallpaperStyle", 1.ToString());
                key.SetValue(@"TileWallpaper", 0.ToString());
            }
            if (style == Style.Tiled)
            {
                key.SetValue(@"WallpaperStyle", 1.ToString());
                key.SetValue(@"TileWallpaper", 1.ToString());
            }
            SystemParametersInfo(SPI_SETDESKWALLPAPER, 0, tempPath, SPIF_UPDATEINIFILE | SPIF_SENDWININICHANGE);
        }

        protected override void WndProc(ref Message m)
        {
            switch (m.Msg)
            {
                case WM_POWERBROADCAST: //전원관리 메세지
                    switch (m.WParam.ToInt32())
                    {
                        case PBT_APMQUERYSUSPEND:
                        case PBT_APMRESUMESUSPEND: //절전모드 복귀시
                            LoadDB();
                            break;
                    }
                    break;
            }
            base.WndProc(ref m);
        }

        public frmMain_view()
        {
            //=====
            InitializeComponent();
            //=====
            //this.Size = new System.Drawing.Size(1295, 900);
        }

          

        private void frmMain_Load(object sender, EventArgs e)
    {
            //=====
            string sChk_Multi_Window = "";
            _Main_Frm = this;
            //=====
            DevExpress.UserSkins.BonusSkins.Register();
            DefaultLookAndFeel defaultLF = new DefaultLookAndFeel();
            UserLookAndFeel.Default.SkinName = Properties.Settings.Default.SkinName;
            defaultLF.LookAndFeel.Style = LookAndFeelStyle.Skin;

            //UserLookAndFeel.Default.SkinName = Properties.Settings.Default.SkinName;

            //DevExpress.UserSkins.BonusSkins.Register();
            ////DefaultLookAndFeel defaultLF = new DefaultLookAndFeel();
            ////////defaultLF.LookAndFeel.SkinName = "Caramel";
            ////////defaultLF.LookAndFeel.SkinName = "Black";
            ////defaultLF.LookAndFeel.Style = LookAndFeelStyle.Skin;

            //=====
            try
            {
                //=====
                Ribbon.Focus();
                //Ribbon.SelectedPage.Name = "ribbonPage1";
                Ribbon.Enabled = false;

            }
            catch
            {

            }

            //=====
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false);

            //=====
            LoadDB();
            
            //=====
            txtUserID.Text = Properties.Settings.Default.UserID;
            if (txtUserID.Text.Trim() == "")
                txtUserID.Focus();
            else
                txtUserPassword.Focus();

            //=====
            sChk_Multi_Window = Properties.Settings.Default.Multi_Window;
            if (sChk_Multi_Window.Trim() == "Y")
                chk_Multi_Window.Checked = true;
            else
                chk_Multi_Window.Checked = false;

            //=====
            SplashScreenManager.CloseForm(false);            

            //===== OMS Version 가져오기
            SqlDataReader dr_version = null;
            string sCurrentDirectory = System.Environment.CurrentDirectory + @"\OMS.exe";
            string sUpdate_URL = "";
            DateTime Modification = File.GetLastWriteTime(sCurrentDirectory);
            DateTime Version_Date;

            dr_version = f_co_system_version.get_Version();
            if (dr_version.HasRows)
            {
                dr_version.Read();
                Version_Date = DateTime.ParseExact(dr_version["oms_version"].ToString(), "yyyy-MM-dd HH:mm", null);
                sUpdate_URL = dr_version["server_url"].ToString();
                Modification = TimeZoneInfo.ConvertTimeBySystemTimeZoneId(Modification, "Korea Standard Time");//==== 한국 표준 시간으로 변경
                //MessageBox.Show("Modification:" + Modification);
                if (DateTime.Compare(Version_Date, Modification) > 0)
                {
                    DialogResult sYesNo = XtraMessageBox.Show("There are important updates. \r\n Please use the system after updating.", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() != "Cancel")
                    {
                        if (sUpdate_URL != "")
                        {
                            sCurrentDirectory = System.Environment.CurrentDirectory;
                            this.Close();
                            System.Diagnostics.Process.Start("F_LOGIS_UPDATE.EXE", sUpdate_URL + " " + sCurrentDirectory + " " + "OMS.exe");
                        }
                    }
                    else
                    {
                        this.Close();
                    }
                }
            }
            dr_version.Close();
        }

    
        public void LoadDB()
        {
            //=====
            string sVersion;

            //=====
            string sCurrentDirectory = System.Environment.CurrentDirectory + @"\OMS.exe";
            DateTime Modification = File.GetLastWriteTime(sCurrentDirectory);  

            //=====
            DB_connect();
            Modification = TimeZoneInfo.ConvertTimeBySystemTimeZoneId(Modification, "Korea Standard Time");//==== 한국 표준 시간으로 변경
            bar_DB.Caption = "FORMAN Database Connect... OK   " + "Compile Date : " + Modification.ToString();

            //===== 기초 Datatable Load
            f_co_user.Get_USER_Full();

            //=====
            sVersion = f_co_version.get_Version("OMS");
            if (Common.comVersion != sVersion)
            {
                SplashScreenManager.CloseForm(false);
                cmd_OK.Enabled = false;
                XtraMessageBox.Show("OMS 프로그램 버젼이 상이 합니다.   전산팀에 문의 바랍니다....!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }

        }

        static void DB_connect()
        {
            //=====
            Common.Conn = new SqlConnection(); //DB클래스의 Static멤버를 설정. 이후에 어디에서든 접근 가능.
            
            ////===== Old Network
            //Common.Conn.ConnectionString = "server=61.33.194.130,8200;uid=FLOGIS;pwd=!F_logis;database=FLOGIS;MultipleActiveResultSets=True";

            //===== New Network
            Common.Conn.ConnectionString = "server=203.242.219.178,8200;uid=FLOGIS;pwd=!F_logis;database=FLOGIS;MultipleActiveResultSets=True";
            
            Common.Conn.Open(); //어플리케이션이 살아 있는 동아 계속 유지 됨.
        }

        

        private void cmd_Cancel_Click(object sender, EventArgs e)
        {
            //=====
            try
            {
                Common.Conn.Close();
                Application.Exit();
            }
            catch
            {
                Common.Conn.Close();
            }
        }

        private void cmd_OK_Click(object sender, EventArgs e)
        {

            //=====
            string password = null;
            string sWin_Height, sWin_Width, sX;

            //===== 환율 변수
            DayOfWeek dtm = DateTime.Now.DayOfWeek;
            string sBack_Date = null;
            string sNow_Date = null;

            //===== 로그인차단 & 비밀번호 변경 변수
            string sBlock_user = null;
            string sChangeDay = null;
            string sW_Login = null;
            DateTime dt_ch_pass;
            DateTime dt_ch_login;
            string sCID_USER = "", sCID_ID = "", sCID_PASS = "", sCID_TEL = "";
            //int iBlock_count = 0;
            
            //=====
            Cursor.Current = Cursors.WaitCursor;

            try
            {
                //===== Password 검증
                DataRow[] dr_Imsi = f_co_user.dt_User_Full.Select("USER_ID = " + "'" + txtUserID.Text.Trim() + "'");
                if (dr_Imsi.Length > 0)
                {
                    password = dr_Imsi[0]["USER_PASSWORD"].ToString().Trim();
                    Common.comVarUser_K_Name = dr_Imsi[0]["USER_KNAME"].ToString();
                    Common.comVarUser_E_Name = dr_Imsi[0]["USER_ENAME"].ToString();
                    Common.comVarMenu_ACL = dr_Imsi[0]["M_ACL_1"].ToString();
                    Common.comVarOMS_Close_ACL = dr_Imsi[0]["OMS_CLOSE_ACL"].ToString();
                    Common.comVarCode_ACL = dr_Imsi[0]["CODE_ACL"].ToString();
                    Common.comVarUserDEPT = dr_Imsi[0]["DEPT_NAME"].ToString();
                    Common.comVarUserPosition = dr_Imsi[0]["POSITION_NAME"].ToString();
                    Common.comVarUserEMail = dr_Imsi[0]["EMAIL"].ToString();
                    Common.comVarUser_TEL = dr_Imsi[0]["TEL"].ToString();
                    Common.comVarUser_Mobile = dr_Imsi[0]["MOBILE"].ToString();
                    Common.comVarUser_Fax = dr_Imsi[0]["FAX"].ToString();
                    Common.comVarUser_Info_Check = dr_Imsi[0]["INFO_CHECK"].ToString();
                    Common.comVarWeb_Used_ACL = dr_Imsi[0]["WEB_ACL"].ToString();
                    Common.comVarUser_ACL = dr_Imsi[0]["USER_REG"].ToString();
                    Common.comVarShipMethod = "OMS";
                    sCID_USER = dr_Imsi[0]["CID_USER"].ToString().Trim();
                    sCID_ID = dr_Imsi[0]["CID_ID"].ToString().Trim();
                    sCID_PASS = dr_Imsi[0]["CID_PASS"].ToString().Trim();
                    sCID_TEL = dr_Imsi[0]["CID_TEL"].ToString().Trim();
                }
                //password = SQL.f_co_user.getPassword(txtUserID.Text);

                if (password == "")
                {
                    XtraMessageBox.Show("Please enter your Password...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txtUserPassword.Focus();
                    return;
                }

                //===== OMS 사용 User 인지 Check
                if (Common.comVarMenu_ACL == "")
                {
                    XtraMessageBox.Show("There is not an authority(Null)...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }

                if (Common.comVarMenu_ACL.Substring(0, 1) != "O")
                {
                    XtraMessageBox.Show("There is not an authority...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txtUserID.Focus();
                    return;
                }

                //===== 차단된 회원인지 검사.
                sBlock_user = f_co_user.get_Block_USER(txtUserID.Text.Trim());//block_user에 뭐있는지 확인.
                if (sBlock_user == "Y") //===== 'Y'면 차단.
                {
                    XtraMessageBox.Show("You have blocked the login attempt count has exceeded...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop); //로그인 횟수 초과로 차단된 회원입니다.
                    txtUserID.Focus();
                }
                else
                {
                    if (password == txtUserPassword.Text.Trim())
                    {
                        //===== Gloval 변수 Setting
                        Common.comVarUserID = txtUserID.Text.Trim();
                        Common.comVarUserDate = Common.GetSystemDate();

                        //===== 비밀번호 변경주기 확인.
                        SqlDataReader dr_1 = null;

                        dr_1 = f_co_user.get_USER(Common.comVarUserID);
                        if (dr_1.HasRows)
                        {
                            dr_1.Read();
                            
                            sChangeDay = dr_1["CH_PASS_DT"].ToString(); //yyyyMMdd형식의 문자열로 출력.
                            sW_Login = dr_1["W_LOGIN"].ToString().Trim();

                            if (sW_Login == null || sW_Login=="") sW_Login = Common.comVarUserDate;

                            sChangeDay = (sChangeDay.Substring(0, 4) + "-" + sChangeDay.Substring(4, 2) + "-" + sChangeDay.Substring(6, 2));
                            sW_Login = (sW_Login.Substring(0, 4) + "-" + sW_Login.Substring(4, 2) + "-" + sW_Login.Substring(6, 2));

                        }
                        dr_1.Close();

                        //===== 3달동안 비로그인시 차단 확인. [2018.03.16 조현아]
                         dt_ch_login = DateTime.Parse(sW_Login);
                        if (dt_ch_login.AddDays(90) < DateTime.Now) //최근 로그인 날짜가 이전 90일이 넘었다면, 차단.
                        {
                            XtraMessageBox.Show("It is blocked because there is no login history for a long time...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop); //로그인 횟수 초과로 차단된 회원입니다.
                            f_co_user.set_Block_USER(txtUserID.Text.Trim(), "Y");
                        }
                        else //최근 로그인 날짜가 이전 90일이 넘지 않았다면.
                        {
                            //=====비밀번호 변경일이 90일이 지났는지 확인. [2018.03.19 조현아]
                            dt_ch_pass = DateTime.Parse(sChangeDay);

                            if (dt_ch_pass.AddDays(90) < DateTime.Now)
                            {
                                XtraMessageBox.Show("You have changed your password 3 months ago. Please change your password...!\0\0\0\0\0" + "   ", "[ Change Password ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

                                frmPassword_Change frm_ch = new frmPassword_Change();
                                frm_ch.Size = new System.Drawing.Size(372, 254);
                                frm_ch.ShowDialog();

                            }
                            else
                            {
                                //=====암호 유효기간 7일전에 변경일자 안내. [2016.03.14 조현아]
                                if (DateTime.Now.AddDays(-7) < dt_ch_pass.AddDays(83) && DateTime.Now > dt_ch_pass.AddDays(83))
                                {
                                    XtraMessageBox.Show("Please change your password by " + dt_ch_pass.AddDays(90).ToShortDateString() + "...!\0\0\0\0\0", "[ Change Password ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                                }

                                //=====
                                pnl_UserPass_Check.Visible = false;
                                pnl_Popup.Visible = false;

                                Application.DoEvents();

                                //=====
                                if (chk_UserID.Checked == true)
                                    Properties.Settings.Default.UserID = txtUserID.Text.Trim();
                                else
                                    Properties.Settings.Default.UserID = "";

                                //===== Muliti Window
                                if (chk_Multi_Window.Checked == true)
                                    Properties.Settings.Default.Multi_Window = "Y";
                                else
                                    Properties.Settings.Default.Multi_Window = "N";

                                //===== Dash-Board 임원, 전산팀, 부서장 정병옥, 전승진, 정헌영, 채은아, 전미경, 김은영, 이소영 접근
                                //if (Common.comVarUserDEPT == "임원" || Common.comVarUserDEPT == "전산팀" || Common.comVarUserID == "JBO" || Common.comVarUserID == "JSJ" || Common.comVarUserID == "JHY" ||
                                //    Common.comVarUserID == "CEA" || Common.comVarUserID == "JMK" || Common.comVarUserID == "KEY" || Common.comVarUserID == "LSY")
                                //{
                                //    frmDashBoard frm = new frmDashBoard();
                                //    frm.MdiParent = this;
                                //    frm.Show();
                                //}

                                //===== User Table Version 업데이트                                       
                                string sCurrentDirectory = "";
                                DateTime Modification;
                                string sOMS_Version = "";
                                string sMANAGER_Version = "";
                                string sACCOUNT_Version = "";
                                string sSEA_Version = "";
                                string sAIR_Version = "";
                                string sUPDATE_Version = "";

                                sCurrentDirectory = System.Environment.CurrentDirectory + @"\OMS.exe";
                                if (File.Exists(sCurrentDirectory))
                                {
                                    Modification = File.GetLastWriteTime(sCurrentDirectory);
                                    Modification = TimeZoneInfo.ConvertTimeBySystemTimeZoneId(Modification, "Korea Standard Time");//==== 한국 표준 시간으로 변경
                                    sOMS_Version = Modification.ToString();
                                }

                                sCurrentDirectory = System.Environment.CurrentDirectory + @"\F_LOGIS_MANAGER.exe";
                                if (File.Exists(sCurrentDirectory))
                                {
                                    Modification = File.GetLastWriteTime(sCurrentDirectory);
                                    Modification = TimeZoneInfo.ConvertTimeBySystemTimeZoneId(Modification, "Korea Standard Time");//==== 한국 표준 시간으로 변경
                                    sMANAGER_Version = Modification.ToString();
                                }

                                sCurrentDirectory = System.Environment.CurrentDirectory + @"\F_LOGIS_ACCOUNT.exe";
                                if (File.Exists(sCurrentDirectory))
                                {
                                    Modification = File.GetLastWriteTime(sCurrentDirectory);
                                    Modification = TimeZoneInfo.ConvertTimeBySystemTimeZoneId(Modification, "Korea Standard Time");//==== 한국 표준 시간으로 변경
                                    sACCOUNT_Version = Modification.ToString();
                                }

                                sCurrentDirectory = System.Environment.CurrentDirectory + @"\F_LOGIS_SEA.exe";
                                if (File.Exists(sCurrentDirectory))
                                {
                                    Modification = File.GetLastWriteTime(sCurrentDirectory);
                                    Modification = TimeZoneInfo.ConvertTimeBySystemTimeZoneId(Modification, "Korea Standard Time");//==== 한국 표준 시간으로 변경
                                    sSEA_Version = Modification.ToString();
                                }

                                sCurrentDirectory = System.Environment.CurrentDirectory + @"\F_LOGIS_AIR.exe";
                                if (File.Exists(sCurrentDirectory))
                                {
                                    Modification = File.GetLastWriteTime(sCurrentDirectory);
                                    Modification = TimeZoneInfo.ConvertTimeBySystemTimeZoneId(Modification, "Korea Standard Time");//==== 한국 표준 시간으로 변경
                                    sAIR_Version = Modification.ToString();
                                }

                                sCurrentDirectory = System.Environment.CurrentDirectory + @"\F_LOGIS_UPDATE.exe";
                                if (File.Exists(sCurrentDirectory))
                                {
                                    Modification = File.GetLastWriteTime(sCurrentDirectory);
                                    Modification = TimeZoneInfo.ConvertTimeBySystemTimeZoneId(Modification, "Korea Standard Time");//==== 한국 표준 시간으로 변경
                                    sUPDATE_Version = Modification.ToString();
                                }

                                f_co_user.set_Login_Full_Version(txtUserID.Text.Trim(), sAIR_Version, sSEA_Version, sACCOUNT_Version, sMANAGER_Version, sOMS_Version, sUPDATE_Version); 


                                //=====로그인 성공했으니 Block Count를 0으로 초기화    [2018.02.06 조현아]
                                f_co_user.set_Block_Count(txtUserID.Text.Trim(), 0);

                                 //=====로그인 성공했으니 w_login을 오늘날짜로 초기화.  [2018.03.16 조현아]
                                f_co_user.set_Login_Date(txtUserID.Text.Trim(), Common.comVarUserDate);

                                //=====로그인 성공했으니 현재 ip 업데이트  [2025.07.17 김준] 굳이 필요없을것 같아 일단 보류
                                //f_co_user.set_Login_IP(txtUserID.Text.Trim(), Common.comVarUserDate);
                                //Console.WriteLine("내 IP: " + System.Net.Dns.GetHostEntry("").AddressList[1]);

                                try
                                {
                                    // 소켓통신 push
                                    PushService pushService   = new PushService(Common.comVarUserDEPT, "OMS");
                                    pushService.PushReceived += new PushService.PushReceivedHandler(ShowPushMessage);
                                    pushService.Start();
                                }
                                catch
                                {

                                }
                               

                                if (Common.comVarUserDEPT == "해운수입팀")
                                {
                                    frmBookingInput_SI omsbooking = new frmBookingInput_SI();
                                    omsbooking.MdiParent = this;
                                    omsbooking.Show(); Application.DoEvents();

                                    frmDashBoard_4 frm_5 = new frmDashBoard_4();
                                    frm_5.MdiParent = this;
                                    frm_5.Show();
                                }
                                else if (Common.comVarUserDEPT == "해운수출팀")
                                {
                                    frmBookingInput_SO omsbooking = new frmBookingInput_SO();
                                    omsbooking.MdiParent = this;
                                    omsbooking.Show(); Application.DoEvents();

                                    frmDashBoard_4 frm_5 = new frmDashBoard_4();
                                    frm_5.MdiParent = this;
                                    frm_5.Show();
                                }
                                else if (Common.comVarUserDEPT == "항공팀")
                                {
                                    frmBookingInput_AO omsbooking = new frmBookingInput_AO();
                                    omsbooking.MdiParent = this;
                                    omsbooking.Show(); Application.DoEvents();

                                    frmBookingInput_AO omsbooking2 = new frmBookingInput_AO();
                                    omsbooking2.MdiParent = this;
                                    omsbooking2.Show(); Application.DoEvents();
                                }
                                else if (Common.comVarUserDEPT == "영업팀")
                                {
                                    frmSales_Input sales = new frmSales_Input();
                                    sales.MdiParent = this;
                                    sales.Show();
                                }

                                //## 화면 출력 
                                frmForman frm_home = new frmForman();
                                frm_home.MdiParent = this;
                                frm_home.Show();

                             //  formiforman forman = new formiforman();
                             //  forman.MdiParent = this;
                             //  forman.Show(); Application.DoEvents();

                                //===== 구 버전
                                /*
                                if (Common.comVarUserID == "SBJ")
                                {
                                    //===== 사장님 Login
                                    pnl_Wait.Visible = true; Application.DoEvents();

                                    frmCop_CAR_Sch frm_2 = new frmCop_CAR_Sch();
                                    frm_2.MdiParent = this;
                                    frm_2.Show(); Application.DoEvents();

                                    frmCop_Card_Search frm_1 = new frmCop_Card_Search();
                                    frm_1.MdiParent = this;
                                    frm_1.Show(); Application.DoEvents();
                                    frm_1.pop_FM_Sales.Text = "";
                                    frm_1.txt_FM_Sales_Name.Text = "";
                                    frm_1.cmd_Search_Click(null, null);

                                    frmSales_Search frm = new frmSales_Search();
                                    frm.MdiParent = this;
                                    frm.Show(); Application.DoEvents();

                                    frm.tab_Main.SelectedTabPage = frm.tab_Search_4;
                                    frm.cmd_I_Search_Click(null, null);

                                    frm.tab_Main.SelectedTabPage = frm.tab_Search_1;
                                    frm.cbo_FM_Sales_2.Text = "";
                                    frm.cmd_S_Search_Click(null, null);

                                    frmDashBoard_3 frm_4 = new frmDashBoard_3();
                                    frm_4.MdiParent = this;
                                    frm_4.Show();
                                    frm_4.cmd_Misu_Graph_Click_1(null, null);

                                    //frmDashBoard_4 frm_5 = new frmDashBoard_4();
                                    //frm_5.MdiParent = this;
                                    //frm_5.Show();

                                    //=====
                                    pnl_Wait.Visible = false; Application.DoEvents();
                                }
                                else
                                {
                                    //===== 사장님 외
                                    if (Common.comVarUserDEPT != "통관팀")
                                    {
                                        if (Common.comVarUserDEPT == "영업팀" || Common.comVarUserDEPT == "해외영업팀")
                                        {
                                            //=====
                                            if (Common.comVarUserDEPT == "영업팀")
                                            {
                                                if (Common.comVarUserID == "HHK")
                                                {
                                                    frmDashBoard_3 frm_4 = new frmDashBoard_3();      //===== 국내 미수금
                                                    frm_4.MdiParent = this;
                                                    frm_4.Show();

                                                    frm_4.cmd_Search_Click(null, null);

                                                    barLinkContainerItem2.Enabled=false;
                                                    cmd_Booking_MNG.Enabled=false;
                                                    cmd_ETC.Enabled=false;
                                                    cmd_Rate_C_Porint.Enabled=false;
                                                    barSubItem2.Enabled=false;
                                                    barSubItem3.Enabled=false;
                                                    cmd_Farm_Search.Enabled=false;
                                                    cmd_Farm_MNG.Enabled=false;
                                                    cmd_Sales_Search.Enabled=false;
                                                    cmd_Sales_MNG.Enabled=false;
                                                    mnu_Comp_Card.Enabled=false;
                                                    mnu_Comp_Car.Enabled=false;
                                                    mnu_PTN_Mail_MNG.Enabled=false;
                                                    cmd_Mail_Setting.Enabled=false;
                                                    cmd_Misu_Oversea.Enabled = false;
                                                }
                                                else
                                                {
                                                    frmDashBoard_1 frm = new frmDashBoard_1();        //===== 운송현황
                                                    frm.MdiParent = this;
                                                    frm.Show();

                                                    frmDashBoard_4 frm_5 = new frmDashBoard_4();      //===== 업무 Dash-Board
                                                    frm_5.MdiParent = this;
                                                    frm_5.Show();

                                                    frmCop_CAR_Sch frm_3 = new frmCop_CAR_Sch();      //===== 차량 배차
                                                    frm_3.MdiParent = this;
                                                    frm_3.Show();

                                                    frmDashBoard_3 frm_4 = new frmDashBoard_3();      //===== 국내 미수금
                                                    frm_4.MdiParent = this;
                                                    frm_4.Show();

                                                    frm_4.cmd_Search_Click(null, null);
                                                }   
                                            }

                                            if (Common.comVarUserDEPT == "해외영업팀")
                                            {
                                                frmDashBoard_1 frm = new frmDashBoard_1();        //===== 운송현황
                                                frm.MdiParent = this;
                                                frm.Show();

                                                frmDashBoard_3 frm_4 = new frmDashBoard_3();      //===== 국내 미수금
                                                frm_4.MdiParent = this;
                                                frm_4.Show();
                                                frm_4.cmd_Search_Click(null, null);                                              
                                            }

                                            if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT == "관리팀" || Common.comVarUserDEPT == "해외영업팀" || Common.comVarUserID == "RKM")
                                            {
                                                frmMisu_Oversea frm_6 = new frmMisu_Oversea(); //===== 해외 파트너 미수금
                                                frm_6.MdiParent = this;
                                                frm_6.Show();
                                            }
                                        }
                                        else
                                        {
                                            //===== 일반 User Login 
                                            frmDashBoard_1 frm = new frmDashBoard_1();            //===== 운송현황
                                            frm.MdiParent = this;
                                            frm.Show();

                                            //===== 구 Job Process Check
                                            //frmDashBoard_2 frm_2 = new frmDashBoard_2();
                                            //frm_2.MdiParent = this;
                                            //frm_2.Show();

                                            frmDashBoard_4 frm_5 = new frmDashBoard_4();          //===== 업무 Dash-Board
                                            frm_5.MdiParent = this;
                                            frm_5.Show();

                                            frmDashBoard_3 frm_4 = new frmDashBoard_3();          //===== 국내 미수금
                                            frm_4.MdiParent = this;
                                            frm_4.Show();

                                            frm_4.cmd_Search_Click(null, null);

                                            //=====
                                            if (Common.comVarUserID == "RKM" || Common.comVarUserDEPT == "전산팀")
                                            {
                                                //=====
                                                frmCop_CAR_Sch frm_3 = new frmCop_CAR_Sch();      //===== 차량 배차
                                                frm_3.MdiParent = this;
                                                frm_3.Show();                                               
                                            }

                                            if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT == "관리팀" || Common.comVarUserDEPT == "해외영업팀" || Common.comVarUserID == "RKM")
                                            {
                                                frmMisu_Oversea frm_6 = new frmMisu_Oversea(); //===== 해외 파트너 미수금
                                                frm_6.MdiParent = this;
                                                frm_6.Show();
                                            }
                                        }
                                    }
                                }
                                 */
                                
                                //=====
                                SqlDataReader dr;

                                //===== System 공지사항
                                //dr = f_co_alert.get_Alert("OMS", Common.comVarUserID);    //===== 공지사항을 확인적 있는지 검증 
                                //if (dr.HasRows)
                                //{
                                //    //=====
                                //    dr.Close();ㅎ
                                //}
                                //else
                                //{
                                //    //=====
                                //    dr.Close();

                                //    dr = f_co_alert.get_Alert("OMS");

                                //    s_Alert_Message = "";
                                //    if (dr.HasRows)
                                //    {
                                //        dr.Read();
                                //        s_Alert_Message = dr["A_CONTENT"].ToString().Trim();
                                //    }

                                //    dr.Close();

                                //    if (s_Alert_Message != "")
                                //    {
                                //        frmAlert _frm = new frmAlert();
                                //        _frm.lbl_Mode.Text = "Mode : OMS";
                                //        _frm.mom_Alert.Text = s_Alert_Message;
                                //        _frm.FormBorderEffect = DevExpress.XtraEditors.FormBorderEffect.Default;
                                //        _frm.ShowDialog();
                                //    }
                                //}

                                //=====
                                this.Text = "[ FORMAN - OSMS(Order Sales Management System) version:" + Common.comVersion + " ]";

                                bar_User.Caption = "[ User ID : " + txtUserID.Text.Trim() + " " + Common.comVarUser_K_Name + Common.comVarUserPosition + " " + Common.comVarUserDEPT + " ] " +
                                                    "OMS_Close:" + Common.comVarOMS_Close_ACL + " " + "Code_ACL:" + Common.comVarCode_ACL;                               

                                // 환율표
                                switch (dtm)
                                {
                                    case DayOfWeek.Monday:
                                        sBack_Date = DateTime.Now.AddDays(-3).ToString("yyyyMMdd");
                                        sNow_Date = DateTime.Now.ToString("yyyyMMdd");
                                        break;
                                    case DayOfWeek.Saturday:
                                        sBack_Date = DateTime.Now.AddDays(-2).ToString("yyyyMMdd");
                                        sNow_Date = DateTime.Now.AddDays(-1).ToString("yyyyMMdd");
                                        break;
                                    case DayOfWeek.Sunday:
                                        sBack_Date = DateTime.Now.AddDays(-3).ToString("yyyyMMdd");
                                        sNow_Date = DateTime.Now.AddDays(-2).ToString("yyyyMMdd");
                                        break;
                                    default:
                                        sBack_Date = DateTime.Now.AddDays(-1).ToString("yyyyMMdd");
                                        sNow_Date = DateTime.Now.ToString("yyyyMMdd");
                                        break;
                                }

                                // 어제
                                dr = f_co_exchange.get_Exchange_1(sBack_Date, "USD", 1);

                                if (dr.HasRows)
                                {
                                    dr.Read();
                                    lbl_back_DT.Text = sBack_Date.Substring(4, 2) + "/" + sBack_Date.Substring(6, 2);
                                    txt_Back_DT.Text = dr["tt_selling"].ToString();
                                }

                                dr.Close();

                                // 오늘
                                dr = f_co_exchange.get_Exchange_1(sNow_Date, "USD", 1);

                                if (dr.HasRows)
                                {
                                    dr.Read();
                                    lbl_Now_DT.Text = sNow_Date.Substring(4, 2) + "/" + sNow_Date.Substring(6, 2);
                                    txt_Now_DT.Text = dr["tt_selling"].ToString();
                                }

                                dr.Close();

                                //===== CID 기능 사용자 체크   
                                if (sCID_USER == "Y")
                                {
                                    //===== CID 기능 실행            
                                    if (File.Exists(System.Environment.CurrentDirectory + @"\FM_CID.exe"))
                                    {
                                        System.Diagnostics.Process.Start(System.Environment.CurrentDirectory + @"\FM_CID.exe", sCID_ID + " " + sCID_PASS + " " + sCID_TEL);
                                        Application.DoEvents();
                                        //System.Threading.Thread.Sleep(3000);
                                        //Delay(5000);
                                        
                                    }
                                    else
                                    {
                                        XtraMessageBox.Show("Failed to execute because there is no CID file...!\0\0\0\0\0", "[ CID Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                                    }
                                }

                                //===== Popup Windows 띄우기
                                if (Common.comVarUserID == "RKM" || Common.comVarUserID == "SBJ" || Common.comVarUserID == "LYS" || Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT == "통관팀")
                                {
                                   // sWin_Height = this.Size.Height.ToString();
                                   // sWin_Width = this.Size.Width.ToString();
                                   //
                                   // sX = (double.Parse(sWin_Width) - 450).ToString();
                                   //
                                   // pnl_Popup.Location = new Point(int.Parse(sX), 190);
                                   // pnl_Popup.Visible = true;
                                   // pnl_Popup.Enabled = true;

                                   // pic_Liq_Dev_Staus_Click(null, null);
                                }
                                else
                                {
                                    pnl_Popup.Visible = false;
                                }
                                
                                Application.DoEvents();

                                //=====
                                rib_Main.Enabled = true;

                                //===== 통관팀은 수책만 보고 Menu 도 Fales
                                if (Common.comVarUserDEPT == "통관팀") rib_Main.Enabled = false;

                                //===== Backup-Office 권한 제어 (Code Management 메뉴 안보이게)
                                if (Common.comVarUser_E_Name == "BACKUP-OFFICE")
                                {
                                    barSubItem1.Enabled = false;
                                }

                                // 배경화면 변경
                                //if (!(Common.comVarUserID == "BACK1" || Common.comVarUserID == "BACK2" || Common.comVarUserID == "BACK3" || Common.comVarUserID == "LYJ"))
                                //{
                                //    Set("", Style.Stretched);
                                //}
                            }
                        }//최근 로그인 날짜 90일 안넘었다면,,, else문 끝.
                        
                    }
                    else
                    {
                        
                        string message;

                        //SqlDataReader dr_1 = null;
                        //==== 로그인 시도 3회 오류시부터 로그인 차단한다는 알림. [2018.01.02 조현아]
                        //==== 누적 차단코드임..

                        //dr_1 = f_co_user.get_USER(txtUserID.Text.Trim());
                        //if (dr_1.HasRows)
                        //{
                        //    dr_1.Read();

                        //    if ( dr_1["BLOCK_COUNT"].ToString()=="")    //처음 틀린 사용자라면.
                        //    {
                        //        iBlock_count = 1;
                        //    }
                        //    else
                        //    {
                        //        iBlock_count = int.Parse(dr_1["BLOCK_COUNT"].ToString()) + 1;
                        //    }
                        //}
                        
                        //f_co_user.set_Block_Count(txtUserID.Text.Trim(), iBlock_count);
                        // dr_1.Close();

                        iBlock_count++;

                        message = "Password Error " + iBlock_count + " Times...!\0\0\0\0\0";
                        if (iBlock_count< 3)
                        {
                            XtraMessageBox.Show(message + "  3 Failures will block you from logging in...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        }
                        else
                        {
                            XtraMessageBox.Show(message + "Login is Blocked....!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                            f_co_user.set_Block_USER(txtUserID.Text.Trim(), "Y");
                        }

                        txtUserPassword.Text = "";
                        txtUserPassword.Focus();
                    }
                }
                    
            }
            finally
            {
                Cursor.Current = Cursors.Default;
            }          
        }

        private static DateTime Delay(int MS)
        {
            DateTime ThisMoment = DateTime.Now;
            TimeSpan duration = new TimeSpan(0, 0, 0, 0, MS);
            DateTime afterMoment = ThisMoment.Add(duration);
            while (afterMoment >= ThisMoment)
            {
                System.Windows.Forms.Application.DoEvents();
                ThisMoment = DateTime.Now;
            }
            return DateTime.Now;
        }

        //private void cmd_Test_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        //{
        //    //=====
        //    frmTest frm = new frmTest();
        //    frm.MdiParent = this;
        //    frm.Show();
        //}

        private void cmd_Menu_Quit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            try
            {
                Common.Conn.Close();
                Application.Exit();
            }
            catch
            {
                Common.Conn.Close();
            }
        }

        private void cmd_Booking_MNG_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmBookingInput == null) _frmBookingInput = new frmBookingInput();
            if (_frmBookingInput.IsDisposed == true) _frmBookingInput = new frmBookingInput();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmBookingInput.GetType(), this))
                {
                    _frmBookingInput = new frmBookingInput();

                    _frmBookingInput.MdiParent = this;
                    _frmBookingInput.Show();
                }
                else
                {
                    _frmBookingInput.MdiParent = this;
                    _frmBookingInput.Show();
                }
            }
            else
            {
                //=====
                frmBookingInput frm = new frmBookingInput();
                frm.MdiParent = this;
                frm.Show();
            }
        }

        private void cmd_Skin_Setting_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                var gallery = new DevExpress.XtraBars.Ribbon.GalleryDropDown();
                gallery.Manager = new DevExpress.XtraBars.BarManager();
                SkinHelper.InitSkinGalleryDropDown(gallery);
                gallery.ShowPopup(MousePosition);
            }
            catch
            {
                MessageBox.Show("Error");
            }
        }

        private void cmd_Web_Site_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmWebSite == null) _frmWebSite = new frmWebSite();
            if (_frmWebSite.IsDisposed == true) _frmWebSite = new frmWebSite();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmWebSite.GetType(), this))
                {
                    _frmWebSite = new frmWebSite();

                    _frmWebSite.MdiParent = this;
                    _frmWebSite.Show();
                }
                else
                {
                    _frmWebSite.MdiParent = this;
                    _frmWebSite.Show();
                }
            }
            else
            {
                //=====
                frmWebSite frm = new frmWebSite();
                frm.MdiParent = this;
                frm.Show();
            }

         
        }

        private void frmMain_FormClosing(object sender, FormClosingEventArgs e)
        {
            //=====
            Properties.Settings.Default.SkinName = UserLookAndFeel.Default.SkinName;
            Properties.Settings.Default.Save();
        }

        private void cmd_Area_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmAreaCode == null) _frmAreaCode = new frmAreaCode();
            if (_frmAreaCode.IsDisposed == true) _frmAreaCode = new frmAreaCode();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmAreaCode.GetType(), this))
                {
                    _frmAreaCode = new frmAreaCode();

                    _frmAreaCode.MdiParent = this;
                    _frmAreaCode.Show();
                }
                else
                {
                    _frmAreaCode.MdiParent = this;
                    _frmAreaCode.Show();
                }
            }
            else
            {
                //=====
                frmAreaCode frm = new frmAreaCode();
                frm.MdiParent = this;
                frm.Show();
            }

          
        }

        private void cmd_Nation_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmNationCode == null) _frmNationCode = new frmNationCode();
            if (_frmNationCode.IsDisposed == true) _frmNationCode = new frmNationCode();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmNationCode.GetType(), this))
                {
                    _frmNationCode = new frmNationCode();

                    _frmNationCode.MdiParent = this;
                    _frmNationCode.Show();
                }
                else
                {
                    _frmNationCode.MdiParent = this;
                    _frmNationCode.Show();
                }
            }
            else
            {
                //=====
                frmNationCode frm = new frmNationCode();
                frm.MdiParent = this;
                frm.Show();
            }

          
        }

        private void com_Currency_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmCurrencyCode == null) _frmCurrencyCode = new frmCurrencyCode();
            if (_frmCurrencyCode.IsDisposed == true) _frmCurrencyCode = new frmCurrencyCode();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmCurrencyCode.GetType(), this))
                {
                    _frmCurrencyCode = new frmCurrencyCode();

                    _frmCurrencyCode.MdiParent = this;
                    _frmCurrencyCode.Show();
                }
                else
                {
                    _frmCurrencyCode.MdiParent = this;
                    _frmCurrencyCode.Show();
                }
            }
            else
            {
                //=====
                frmCurrencyCode frm = new frmCurrencyCode();
                frm.MdiParent = this;
                frm.Show();
            }

          
        }

        //private void cmd_Booking_Tracing_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        //{
        //    //=====
        //    frmBookingTracing frm = new frmBookingTracing();
        //    frm.MdiParent = this;
        //    frm.Show();
        //}

        private void cmd_User_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmUser == null) _frmUser = new frmUser();
            if (_frmUser.IsDisposed == true) _frmUser = new frmUser();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmUser.GetType(), this))
                {
                    _frmUser = new frmUser();

                    _frmUser.MdiParent = this;
                    _frmUser.Show();
                }
                else
                {
                    _frmUser.MdiParent = this;
                    _frmUser.Show();
                }
            }
            else
            {
                //=====
                frmUser frm = new frmUser();
                frm.MdiParent = this;
                frm.Show();
            }

         
        }

        private void cmd_Customer_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (!(Common.comVarUserDEPT == "영업팀" || Common.comVarUserDEPT == "해외영업팀" || Common.comVarUserDEPT == "운영팀" || Common.comVarUserDEPT == "관리팀" || Common.comVarUserDEPT == "전산팀" || Common.comVarUserID == "SMS" || Common.comVarUserID == "SWJ1" || Common.comVarUserDEPT == "해운수출팀" || Common.comVarUserDEPT == "해운수입팀"))
            {
                XtraMessageBox.Show("권한이 없습니다. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            //=====
            if (_frmCustomer == null) _frmCustomer = new frmCustomer();
            if (_frmCustomer.IsDisposed == true) _frmCustomer = new frmCustomer();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmCustomer.GetType(), this))
                {
                    _frmCustomer = new frmCustomer();

                    _frmCustomer.MdiParent = this;
                    _frmCustomer.Show();
                }
                else
                {
                    _frmCustomer.MdiParent = this;
                    _frmCustomer.Show();
                }
            }
            else
            {
                //=====
                frmCustomer frm = new frmCustomer();
                frm.MdiParent = this;
                frm.Show();
            }

           
        }

        private void cmd_AIR_Port_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmAirPortCode == null) _frmAirPortCode = new frmAirPortCode();
            if (_frmAirPortCode.IsDisposed == true) _frmAirPortCode = new frmAirPortCode();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmAirPortCode.GetType(), this))
                {
                    _frmAirPortCode = new frmAirPortCode();

                    _frmAirPortCode.MdiParent = this;
                    _frmAirPortCode.Show();
                }
                else
                {
                    _frmAirPortCode.MdiParent = this;
                    _frmAirPortCode.Show();
                }
            }
            else
            {
                //=====
                frmAirPortCode frm = new frmAirPortCode();
                frm.MdiParent = this;
                frm.Show();
            }

           
        }

        private void cmd_SEA_Port_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmSeaPortCode == null) _frmSeaPortCode = new frmSeaPortCode();
            if (_frmSeaPortCode.IsDisposed == true) _frmSeaPortCode = new frmSeaPortCode();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmSeaPortCode.GetType(), this))
                {
                    _frmSeaPortCode = new frmSeaPortCode();

                    _frmSeaPortCode.MdiParent = this;
                    _frmSeaPortCode.Show();
                }
                else
                {
                    _frmSeaPortCode.MdiParent = this;
                    _frmSeaPortCode.Show();
                }
            }
            else
            {
                //=====
                frmSeaPortCode frm = new frmSeaPortCode();
                frm.MdiParent = this;
                frm.Show();
            }

        
        }

        private void cmd_Shed_MNG_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmShedCode == null) _frmShedCode = new frmShedCode();
            if (_frmShedCode.IsDisposed == true) _frmShedCode = new frmShedCode();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmShedCode.GetType(), this))
                {
                    _frmShedCode = new frmShedCode();

                    _frmShedCode.MdiParent = this;
                    _frmShedCode.Show();
                }
                else
                {
                    _frmShedCode.MdiParent = this;
                    _frmShedCode.Show();
                }
            }
            else
            {
                //=====
                frmShedCode frm = new frmShedCode();
                frm.MdiParent = this;
                frm.Show();
            }

           
        }

        private void cmd_Graphics_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmBookingGraphic == null) _frmBookingGraphic = new frmBookingGraphic();
            if (_frmBookingGraphic.IsDisposed == true) _frmBookingGraphic = new frmBookingGraphic();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmBookingGraphic.GetType(), this))
                {
                    _frmBookingGraphic = new frmBookingGraphic();

                    _frmBookingGraphic.MdiParent = this;
                    _frmBookingGraphic.Show();
                }
                else
                {
                    _frmBookingGraphic.MdiParent = this;
                    _frmBookingGraphic.Show();
                }
            }
            else
            {
                //=====
                frmBookingGraphic frm = new frmBookingGraphic();
                frm.MdiParent = this;
                frm.Show();
            }
        }

        private void cmd_Daily_Report_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmBookingDaily_Report == null) _frmBookingDaily_Report = new frmBookingDaily_Report();
            if (_frmBookingDaily_Report.IsDisposed == true) _frmBookingDaily_Report = new frmBookingDaily_Report();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmBookingDaily_Report.GetType(), this))
                {
                    _frmBookingDaily_Report = new frmBookingDaily_Report();

                    _frmBookingDaily_Report.MdiParent = this;
                    _frmBookingDaily_Report.Show();
                }
                else
                {
                    _frmBookingDaily_Report.MdiParent = this;
                    _frmBookingDaily_Report.Show();
                }
            }
            else
            {
                //=====
                frmBookingDaily_Report frm = new frmBookingDaily_Report();
                frm.MdiParent = this;
                frm.Show();
            }

          
        }

        private void trb_transp_Scroll(object sender, EventArgs e)
        {
            //=====
            this.trb_transp.SetRange(0, 90);
            this.Opacity = 1.0 - (this.trb_transp.Value / 100.0);
        }

        private void cmd_Rate_C_Porint_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmRate_C_Point == null) _frmRate_C_Point = new frmRate_C_Point();
            if (_frmRate_C_Point.IsDisposed == true) _frmRate_C_Point = new frmRate_C_Point();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmRate_C_Point.GetType(), this))
                {
                    //=====
                    _frmRate_C_Point = new frmRate_C_Point();
                    _frmRate_C_Point.MdiParent = this;
                    _frmRate_C_Point.Show();
                }
                else
                {
                    _frmRate_C_Point.MdiParent = this;
                    _frmRate_C_Point.Show();
                }
            }
            else
            {
                //=====
                frmRate_C_Point frm = new frmRate_C_Point();
                frm.MdiParent = this;
                frm.Show();
            }

           
        }

        private void cmd_Mail_Setting_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //frmTruck_BL_Input _frm = new frmTruck_BL_Input();

            //_frm.MdiParent = this;
            //_frm.Show();

            //=====
            if (_frmMailSetting == null) _frmMailSetting = new frmMailSetting();
            if (_frmMailSetting.IsDisposed == true) _frmMailSetting = new frmMailSetting();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmMailSetting.GetType(), this))
                {
                    //=====
                    _frmMailSetting = new frmMailSetting();
                    _frmMailSetting.MdiParent = this;
                    _frmMailSetting.Show();
                }
                else
                {
                    _frmMailSetting.MdiParent = this;
                    _frmMailSetting.Show();
                }
            }
            else
            {
                //=====
                frmMailSetting frm = new frmMailSetting();
                frm.MdiParent = this;
                frm.Show();
            }
        }

        private void cmd_Rate_Search_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmRate_CarGo_Search == null) _frmRate_CarGo_Search = new frmRate_CarGo_Search();
            if (_frmRate_CarGo_Search.IsDisposed == true) _frmRate_CarGo_Search = new frmRate_CarGo_Search();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmRate_CarGo_Search.GetType(), this))
                {
                    //=====
                    _frmRate_CarGo_Search = new frmRate_CarGo_Search();
                    _frmRate_CarGo_Search.MdiParent = this;
                    _frmRate_CarGo_Search.Show();
                }
                else
                {
                    _frmRate_CarGo_Search.MdiParent = this;
                    _frmRate_CarGo_Search.Show();
                }
            }
            else
            {
                //=====
                frmRate_CarGo_Search frm = new frmRate_CarGo_Search();
                frm.MdiParent = this;
                frm.Show();
            }

           
        }

        private void cmd_Rate_MNG_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmRateInput == null) _frmRateInput = new frmRateInput();
            if (_frmRateInput.IsDisposed == true) _frmRateInput = new frmRateInput();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmRateInput.GetType(), this))
                {
                    //=====
                    _frmRateInput = new frmRateInput();
                    _frmRateInput.MdiParent = this;
                    _frmRateInput.Show();
                }
                else
                {
                    _frmRateInput.MdiParent = this;
                    _frmRateInput.Show();
                }
            }
            else
            {
                //=====
                frmRateInput frm = new frmRateInput();
                frm.MdiParent = this;
                frm.Show();
            }

         
        }

        private void cmd_Password_Change_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmPassword_Change frm = new frmPassword_Change();
            frm.Size = new System.Drawing.Size(372, 254);
            frm.ShowDialog();
        }

        private void cmd_B_Search_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmBookingSearch == null) _frmBookingSearch = new frmBookingSearch();
            if (_frmBookingSearch.IsDisposed == true) _frmBookingSearch = new frmBookingSearch();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmBookingSearch.GetType(), this))
                {
                    _frmBookingSearch = new frmBookingSearch();

                    _frmBookingSearch.MdiParent = this;
                    _frmBookingSearch.Show();
                }
                else
                {
                    _frmBookingSearch.MdiParent = this;
                    _frmBookingSearch.Show();
                }
            }
            else
            {
                //=====
                frmBookingSearch frm = new frmBookingSearch();
                frm.MdiParent = this;
                frm.Show();
            }
        }

        private void cmd_B_Status_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmBookingStatus == null) _frmBookingStatus = new frmBookingStatus();
            if (_frmBookingStatus.IsDisposed == true) _frmBookingStatus = new frmBookingStatus();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmBookingStatus.GetType(), this))
                {
                    _frmBookingStatus = new frmBookingStatus();

                    _frmBookingStatus.MdiParent = this;
                    _frmBookingStatus.Show();
                }
                else
                {
                    _frmBookingStatus.MdiParent = this;
                    _frmBookingStatus.Show();
                }
            }
            else
            {
                //=====
                frmBookingStatus frm = new frmBookingStatus();
                frm.MdiParent = this;
                frm.Show();
            }
        }

        private void cmd_Rate_Estimation_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmQuotation_Input == null) _frmQuotation_Input = new frmQuotation_Input();
            if (_frmQuotation_Input.IsDisposed == true) _frmQuotation_Input = new frmQuotation_Input();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmQuotation_Input.GetType(), this))
                {
                    //=====
                    _frmQuotation_Input = new frmQuotation_Input();
                    _frmQuotation_Input.MdiParent = this;
                    _frmQuotation_Input.Show();
                }
                else
                {
                    _frmQuotation_Input.MdiParent = this;
                    _frmQuotation_Input.Show();
                }
            }
            else
            {
                frmQuotation_Input frm = new frmQuotation_Input();
                frm.MdiParent = this;
                frm.Show();
            }
        }

        private void cmd_Farm_MNG_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmFarmInput == null) _frmFarmInput = new frmFarmInput();
            if (_frmFarmInput.IsDisposed == true) _frmFarmInput = new frmFarmInput();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmFarmInput.GetType(), this))
                {
                    //=====
                    _frmFarmInput = new frmFarmInput();
                    _frmFarmInput.MdiParent = this;
                    _frmFarmInput.Show();
                }
                else
                {
                    _frmFarmInput.MdiParent = this;
                    _frmFarmInput.Show();
                }
            }
            else
            {
                //=====
                frmFarmInput frm = new frmFarmInput();
                frm.MdiParent = this;
                frm.Show();
            }

           
        }

        private void cmd_Search_Quotation_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmQuotation_Search == null) _frmQuotation_Search = new frmQuotation_Search();
            if (_frmQuotation_Search.IsDisposed == true) _frmQuotation_Search = new frmQuotation_Search();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmQuotation_Search.GetType(), this))
                {
                    //=====
                    _frmQuotation_Search = new frmQuotation_Search();
                    _frmQuotation_Search.MdiParent = this;
                    _frmQuotation_Search.Show();
                }
                else
                {
                    _frmQuotation_Search.MdiParent = this;
                    _frmQuotation_Search.Show();
                }
            }
            else
            {
                //=====
                frmQuotation_Search frm = new frmQuotation_Search();
                frm.MdiParent = this;
                frm.Show();
            }
        }

        private void cmd_Farm_Search_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmFarmSearch == null) _frmFarmSearch = new frmFarmSearch();
            if (_frmFarmSearch.IsDisposed == true) _frmFarmSearch = new frmFarmSearch();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmFarmSearch.GetType(), this))
                {
                    //=====
                    _frmFarmSearch = new frmFarmSearch();
                    _frmFarmSearch.MdiParent = this;
                    _frmFarmSearch.Show();
                }
                else
                {
                    _frmFarmSearch.MdiParent = this;
                    _frmFarmSearch.Show();
                }
            }
            else
            {
                //=====
                frmFarmSearch frm = new frmFarmSearch();
                frm.MdiParent = this;
                frm.Show();
            }
        }

        private void cmd_Item_MNG_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmItemCode == null) _frmItemCode = new frmItemCode();
            if (_frmItemCode.IsDisposed == true) _frmItemCode = new frmItemCode();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmItemCode.GetType(), this))
                {
                    _frmItemCode = new frmItemCode();

                    _frmItemCode.MdiParent = this;
                    _frmItemCode.Show();
                }
                else
                {
                    _frmItemCode.MdiParent = this;
                    _frmItemCode.Show();
                }
            }
            else
            {
                //=====
                frmItemCode frm = new frmItemCode();
                frm.MdiParent = this;
                frm.Show();
            }

            
        }

        private void cmd_V_Trend_Report_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (Common.comVarUserID == "JBO" || Common.comVarUserID == "WDK")
            {
                //=====
                if (_frmBooking_V_Trend == null) _frmBooking_V_Trend = new frmBooking_V_Trend();
                if (_frmBooking_V_Trend.IsDisposed == true) _frmBooking_V_Trend = new frmBooking_V_Trend();

                if (Properties.Settings.Default.Multi_Window != "Y")
                {
                    if (Common.formIsExist(_frmBooking_V_Trend.GetType(), this))
                    {
                        _frmBooking_V_Trend = new frmBooking_V_Trend();

                        _frmBooking_V_Trend.MdiParent = this;
                        _frmBooking_V_Trend.Show();
                    }
                    else
                    {
                        _frmBooking_V_Trend.MdiParent = this;
                        _frmBooking_V_Trend.Show();
                    }

                }
                else
                {
                    frmBooking_V_Trend frm = new frmBooking_V_Trend();
                    frm.MdiParent = this;
                    frm.Show();
                }

            }
            else
            {
                XtraMessageBox.Show("There is not an authority...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }
        }

        private void cmd_Status_T_Setting_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmStatus_T_Setting frm = new frmStatus_T_Setting();
            frm.ShowDialog();
        }

        private void cmd_New_NOMI_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmNew_Nomi_Fileling frm = new frmNew_Nomi_Fileling();
            frm.MdiParent = this;
            frm.Show();
        }

        private void cmd_System_Alert_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            string s_Alert_Message;

            //=====
            if (Common.comVarUserDEPT == "전산팀")
            {
                
            }
            else
            {
                XtraMessageBox.Show("There is not an authority...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            SqlDataReader dr = f_co_alert.get_Alert("OMS");

            s_Alert_Message = "";
            if (dr.HasRows)
            {
                dr.Read();
                s_Alert_Message = dr["A_CONTENT"].ToString().Trim();
            }

            dr.Close();

            //=====
            frmAlert frm = new frmAlert();
            frm.mom_Alert.Properties.ReadOnly = false;
            frm.mom_Alert.Text = s_Alert_Message;
            frm.lbl_Mode.Text = "Mode : OMS";
            frm.cmd_Save.Visible = true;
            frm.cmd_Check.Visible = false;
            frm.MdiParent = this;
            frm.Show();
        }

        private void cmd_Sales_MNG_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {

            if (!(Common.comVarUserDEPT == "영업팀" || Common.comVarUserDEPT == "전산팀" || Common.comVarUserID == "SBJ"))
            {
                XtraMessageBox.Show("권한이 없습니다. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            frmSales_Input frm = new frmSales_Input();
            frm.MdiParent = this;
            frm.Show();

           
        }

        private void cmd_Sales_Search_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmSales_Search == null) _frmSales_Search = new frmSales_Search();
            if (_frmSales_Search.IsDisposed == true) _frmSales_Search = new frmSales_Search();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmSales_Search.GetType(), this))
                {
                    //=====
                    _frmSales_Search = new frmSales_Search();
                    _frmSales_Search.MdiParent = this;
                    _frmSales_Search.Show();
                }
                else
                {
                    _frmSales_Search.MdiParent = this;
                    _frmSales_Search.Show();
                }
            }
            else
            {
                //=====
                frmSales_Search frm = new frmSales_Search();
                frm.MdiParent = this;
                frm.Show();
            }

         
        }

        private void cmd_Booking_Tracing_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmBookingTracing == null) _frmBookingTracing = new frmBookingTracing();
            if (_frmBookingTracing.IsDisposed == true) _frmBookingTracing = new frmBookingTracing();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmBookingTracing.GetType(), this))
                {
                    _frmBookingTracing = new frmBookingTracing();

                    _frmBookingTracing.MdiParent = this;
                    _frmBookingTracing.Show();
                }
                else
                {
                    _frmBookingTracing.MdiParent = this;
                    _frmBookingTracing.Show();
                }
            }
            else
            {
                //=====
                frmBookingTracing _frm = new frmBookingTracing();
                _frm.MdiParent = this;
                _frm.Show();
            }
        }

        private void cmd_Ex_Change_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmExchangeCode == null) _frmExchangeCode = new frmExchangeCode();
            if (_frmExchangeCode.IsDisposed == true) _frmExchangeCode = new frmExchangeCode();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmExchangeCode.GetType(), this))
                {
                    _frmExchangeCode = new frmExchangeCode();

                    _frmExchangeCode.MdiParent = this;
                    _frmExchangeCode.Show();
                }
                else
                {
                    _frmExchangeCode.MdiParent = this;
                    _frmExchangeCode.Show();
                }
            }
            else
            {
                //=====
                frmExchangeCode _frm = new frmExchangeCode();
                _frm.MdiParent = this;
                _frm.Show();
            }

            
        }

        private void cmd_Exchange_GO_Click(object sender, EventArgs e)
        {
            //=====
            try
            {
                if (_frmExchangeCode == null) _frmExchangeCode = new frmExchangeCode();
                if (_frmExchangeCode.IsDisposed == true) _frmExchangeCode = new frmExchangeCode();

                if (Properties.Settings.Default.Multi_Window != "Y")
                {
                    if (Common.formIsExist(_frmExchangeCode.GetType(), this))
                    {
                        //=====
                        frmExchangeCode _frm = new frmExchangeCode();
                        _frmExchangeCode.MdiParent = this;
                        _frmExchangeCode.txt_Ex_Date.Text = Common.comVarUserDate;
                        _frmExchangeCode.cmdSearch_Click(null, null);
                        _frmExchangeCode.Show();
                    }
                    else
                    {
                        _frmExchangeCode.MdiParent = this;
                        _frmExchangeCode.txt_Ex_Date.Text = Common.comVarUserDate;
                        _frmExchangeCode.cmdSearch_Click(null, null);
                        _frmExchangeCode.Show();
                    }
                }
                else
                {
                    //=====
                    frmExchangeCode _frm = new frmExchangeCode();
                    _frm.MdiParent = this;
                    _frm.txt_Ex_Date.Text = Common.comVarUserDate;
                    _frm.cmdSearch_Click(null, null);
                    _frm.Show();
                }
            }
            catch
            {

            }
        }

        private void cmd_ABC_Truck_EDI_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmTruck_Status == null) _frmTruck_Status = new frmTruck_Status();
            if (_frmTruck_Status.IsDisposed == true) _frmTruck_Status = new frmTruck_Status();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmTruck_Status.GetType(), this))
                {
                    _frmTruck_Status = new frmTruck_Status();
                    _frmTruck_Status.MdiParent = this;
                    _frmTruck_Status.Show();

                    _frmTruck_Status.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                    _frmTruck_Status.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                    _frmTruck_Status.cmd_Search_Click(null, null);
                }
                else
                {
                    _frmTruck_Status.MdiParent = this;
                    _frmTruck_Status.Show();

                    _frmTruck_Status.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                    _frmTruck_Status.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                    _frmTruck_Status.cmd_Search_Click(null, null);
                }
            }
            else
            {
                frmTruck_Status _frm = new frmTruck_Status();
                _frm.MdiParent = this;
                _frm.Show();

                _frm.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                _frm.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                _frm.cmd_Search_Click(null, null);
            }

           
        }

        private void cmd_Layout_Clear_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            frmLayoutClear _frm = new frmLayoutClear();
            _frm.ShowDialog();
        }

        private void cmd_FRT_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmFreightCode == null) _frmFreightCode = new frmFreightCode();
            if (_frmFreightCode.IsDisposed == true) _frmFreightCode = new frmFreightCode();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmFreightCode.GetType(), this))
                {
                    _frmFreightCode = new frmFreightCode();

                    _frmFreightCode.MdiParent = this;
                    _frmFreightCode.Show();
                }
                else
                {
                    _frmFreightCode.MdiParent = this;
                    _frmFreightCode.Show();
                }
            }
            else
            {
                frmFreightCode _frm = new frmFreightCode();
                _frm.MdiParent = this;
                _frm.Show();
            }

           
        }

        private void BMG_SEA_Outbound_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmBookingInput_SO == null) _frmBookingInput_SO = new frmBookingInput_SO();
            if (_frmBookingInput_SO.IsDisposed == true) _frmBookingInput_SO = new frmBookingInput_SO();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmBookingInput_SO.GetType(), this))
                {
                    _frmBookingInput_SO = new frmBookingInput_SO();

                    _frmBookingInput_SO.MdiParent = this;
                    _frmBookingInput_SO.Show();
                }
                else
                {
                    _frmBookingInput_SO.MdiParent = this;
                    _frmBookingInput_SO.Show();
                }
            }
            else
            {
                //=====
                frmBookingInput_SO frm = new frmBookingInput_SO();
                frm.MdiParent = this;
                frm.Show();
            }
        }

        private void cmd_Job_Process_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmDashBoard_4 == null) _frmDashBoard_4 = new frmDashBoard_4();
            if (_frmDashBoard_4.IsDisposed == true) _frmDashBoard_4 = new frmDashBoard_4();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmDashBoard_4.GetType(), this))
                {
                    //=====
                    _frmDashBoard_4 = new frmDashBoard_4();
                    _frmDashBoard_4.MdiParent = this;
                    _frmDashBoard_4.Show();
                }
                else
                {
                    _frmDashBoard_4.MdiParent = this;
                    _frmDashBoard_4.Show();
                }
            }
            else
            {
                //=====
                frmDashBoard_4 _frm = new frmDashBoard_4();
                _frm.MdiParent = this;
                _frm.Show();
            }

          
        }

        private void cmd_Job_Process_Check_Status_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmBookingStatus_1 == null) _frmBookingStatus_1 = new frmBookingStatus_1();
            if (_frmBookingStatus_1.IsDisposed == true) _frmBookingStatus_1 = new frmBookingStatus_1();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmBookingStatus_1.GetType(), this))
                {
                    _frmBookingStatus_1 = new frmBookingStatus_1();

                    _frmBookingStatus_1.MdiParent = this;
                    _frmBookingStatus_1.Show();
                }
                else
                {
                    _frmBookingStatus_1.MdiParent = this;
                    _frmBookingStatus_1.Show();
                }
            }
            else
            {
                //=====
                frmBookingStatus_1 frm = new frmBookingStatus_1();
                frm.MdiParent = this;
                frm.Show();
            }
        }

        private void BMG_AIR_Outbound_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmBookingInput_AO == null) _frmBookingInput_AO = new frmBookingInput_AO();
            if (_frmBookingInput_AO.IsDisposed == true) _frmBookingInput_AO = new frmBookingInput_AO();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmBookingInput_AO.GetType(), this))
                {
                    _frmBookingInput_AO = new frmBookingInput_AO();

                    _frmBookingInput_AO.MdiParent = this;
                    _frmBookingInput_AO.Show();
                }
                else
                {
                    _frmBookingInput_AO.MdiParent = this;
                    _frmBookingInput_AO.Show();
                }
            }
            else
            {
                //=====
                frmBookingInput_AO frm = new frmBookingInput_AO();
                frm.MdiParent = this;
                frm.Show();
            }
        }

        private void cmd_Truck_Account_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmTruck_BL_Input == null) _frmTruck_BL_Input = new frmTruck_BL_Input();
            if (_frmTruck_BL_Input.IsDisposed == true) _frmTruck_BL_Input = new frmTruck_BL_Input();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmTruck_BL_Input.GetType(), this))
                {
                    _frmTruck_BL_Input = new frmTruck_BL_Input();

                    _frmTruck_BL_Input.MdiParent = this;
                    _frmTruck_BL_Input.Show();
                }
                else
                {
                    _frmTruck_BL_Input.MdiParent = this;
                    _frmTruck_BL_Input.Show();
                }
            }
            else
            {
                //=====
                frmTruck_BL_Input frm = new frmTruck_BL_Input();
                frm.MdiParent = this;
                frm.Show();
            }
        }

        private void txtUserPassword_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (txtUserID.Text.Trim() == "") return;
            if (txtUserPassword.Text.Trim() == "") return;

            if (e.KeyCode == Keys.Enter)
            {
                cmd_OK_Click(null, null);
            }
        }

        private void BMG_SEA_Inbound_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmBookingInput_SI == null) _frmBookingInput_SI = new frmBookingInput_SI();
            if (_frmBookingInput_SI.IsDisposed == true) _frmBookingInput_SI = new frmBookingInput_SI();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmBookingInput_SI.GetType(), this))
                {
                    _frmBookingInput_SI = new frmBookingInput_SI();

                    _frmBookingInput_SI.MdiParent = this;
                    _frmBookingInput_SI.Show();
                }
                else
                {
                    _frmBookingInput_SI.MdiParent = this;
                    _frmBookingInput_SI.Show();
                }
            }
            else
            {
                //=====
                frmBookingInput_SI frm = new frmBookingInput_SI();
                frm.MdiParent = this;
                frm.Show();
            }
        }

        private void cmd_Comp_Card_Input_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmCop_Card_Input _frm = new frmCop_Card_Input();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_Comp_Card_Search_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmCop_Card_Search _frm = new frmCop_Card_Search();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_Comp_Car_Arr_Status_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmCop_CAR_Sch _frm = new frmCop_CAR_Sch();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_Comp_Car_Arr_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmCop_CAR_Input _frm = new frmCop_CAR_Input(null,"g");
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_Comp_Car_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            frmCop_CAR_Kind _frm = new frmCop_CAR_Kind();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_Comp_Car_OP_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            frmCop_CAR_Operation _frm = new frmCop_CAR_Operation();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_Rate_FCL_Input_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmRate_Input_FCL _frm = new frmRate_Input_FCL();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_Rate_Search_1_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmRate_Search_1 _frm = new frmRate_Search_1();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_Version_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmVersion == null) _frmVersion = new frmVersion();
            if (_frmVersion.IsDisposed == true) _frmVersion = new frmVersion();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmVersion.GetType(), this))
                {
                    _frmVersion = new frmVersion();

                    _frmVersion.MdiParent = this;
                    _frmVersion.Show();
                }
                else
                {
                    _frmVersion.MdiParent = this;
                    _frmVersion.Show();
                }
            }
            else
            {
                //=====
                frmVersion _frm = new frmVersion();
                _frm.MdiParent = this;
                _frm.Show();
            }
        }

        private void cmd_Update_Click(object sender, EventArgs e)
        {
           
                SqlDataReader dr_version = null;
                string sUpdate_URL = "";
                string sUpdateServer1_URL = "", sUpdateServer2_URL = "", sTextValue = "";
                dr_version = f_co_system_version.get_Version();
                if (dr_version.HasRows)
                {
                    dr_version.Read();
                    if (dr_version["server_url"].ToString() != "")
                    {
                        sUpdate_URL = dr_version["server_url"].ToString();
                        string sCurrentDirectory = System.Environment.CurrentDirectory;

                        //===== Update_Server.txt 파일이 존재하는 경우 파일 업데이트 진행                    
                        if (File.Exists(sCurrentDirectory + @"\Update_Server.txt")) //===
                        {
                            //=====
                            dr_version = f_co_system_version.get_Version();
                            if (dr_version.HasRows)
                            {
                                dr_version.Read();
                                sUpdateServer1_URL = dr_version["server_url"].ToString();
                                sUpdateServer2_URL = dr_version["server_url2"].ToString();
                            }
                            dr_version.Close();

                            //===== F_LOGIS_UPDATE 파일 업데이트  
                            sTextValue = System.IO.File.ReadAllText(sCurrentDirectory + @"\Update_Server.txt").Trim();
                            if (sTextValue == "1")
                            {
                                if (File.Exists(sCurrentDirectory + "\\" + "F_LOGIS_UPDATE.exe"))
                                    File.Delete(sCurrentDirectory + "\\" + "F_LOGIS_UPDATE.exe");
                                File.Copy(sUpdateServer1_URL + "\\" + "F_LOGIS_UPDATE.exe", sCurrentDirectory + "\\" + "F_LOGIS_UPDATE.exe");
                            }
                            else
                            {
                                if (File.Exists(sCurrentDirectory + "\\" + "F_LOGIS_UPDATE.exe"))
                                    File.Delete(sCurrentDirectory + "\\" + "F_LOGIS_UPDATE.exe");
                                File.Copy(sUpdateServer2_URL + "\\" + "F_LOGIS_UPDATE.exe", sCurrentDirectory + "\\" + "F_LOGIS_UPDATE.exe");
                            }
                        } 

                        this.Close();
                        System.Diagnostics.Process.Start("F_LOGIS_UPDATE.EXE", sUpdate_URL + " " + sCurrentDirectory + " " + "OMS.exe");
                    }
                }
                dr_version.Close();
            
        }

        private void cmd_Update2_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            DialogResult sYesNo = XtraMessageBox.Show("You must close the system to update... ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() != "Cancel")
            {
                SqlDataReader dr_version = null;
                string sUpdate_URL = "";
                string sUpdateServer1_URL = "", sUpdateServer2_URL = "", sTextValue = "";
                dr_version = f_co_system_version.get_Version();
                if (dr_version.HasRows)
                {
                    dr_version.Read();
                    if (dr_version["server_url"].ToString() != "")
                    {
                        sUpdate_URL = dr_version["server_url"].ToString();
                        string sCurrentDirectory = System.Environment.CurrentDirectory;

                        //===== Update_Server.txt 파일이 존재하는 경우 파일 업데이트 진행                    
                        if (File.Exists(sCurrentDirectory + @"\Update_Server.txt")) //===
                        {
                            //=====
                            dr_version = f_co_system_version.get_Version();
                            if (dr_version.HasRows)
                            {
                                dr_version.Read();
                                sUpdateServer1_URL = dr_version["server_url"].ToString();
                                sUpdateServer2_URL = dr_version["server_url2"].ToString();
                            }
                            dr_version.Close();

                            //===== F_LOGIS_UPDATE 파일 업데이트  
                            sTextValue = System.IO.File.ReadAllText(sCurrentDirectory + @"\Update_Server.txt").Trim();
                            if (sTextValue == "1")
                            {
                                if (File.Exists(sCurrentDirectory + "\\" + "F_LOGIS_UPDATE.exe"))
                                    File.Delete(sCurrentDirectory + "\\" + "F_LOGIS_UPDATE.exe");
                                File.Copy(sUpdateServer1_URL + "\\" + "F_LOGIS_UPDATE.exe", sCurrentDirectory + "\\" + "F_LOGIS_UPDATE.exe");
                            }
                            else
                            {
                                if (File.Exists(sCurrentDirectory + "\\" + "F_LOGIS_UPDATE.exe"))
                                    File.Delete(sCurrentDirectory + "\\" + "F_LOGIS_UPDATE.exe");
                                File.Copy(sUpdateServer2_URL + "\\" + "F_LOGIS_UPDATE.exe", sCurrentDirectory + "\\" + "F_LOGIS_UPDATE.exe");
                            }
                        } 

                        this.Close();
                        System.Diagnostics.Process.Start("F_LOGIS_UPDATE.EXE", sUpdate_URL + " " + sCurrentDirectory + " " + "OMS.exe");
                    }
                }
                dr_version.Close();
            }
        }

        private void cmd_PTN_MNG_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            XtraMessageBox.Show("사용중지 되었습니다. New Version을 사용하세요. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);            
            //=====
            //frmPTN_MNG _frm = new frmPTN_MNG();
            //_frm.MdiParent = this;
            //_frm.Show();
        }

        private void cmd_PTN_Auto_Mail_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            XtraMessageBox.Show("사용중지 되었습니다. New Version을 사용하세요. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);       
            
            //=====
            //frmPTN_Mail_Send _frm = new frmPTN_Mail_Send();
            //_frm.MdiParent = this;
            //_frm.Show();
        }

        private void cmd_PTN_MNG2_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (!(Common.comVarUserDEPT == "영업팀" || Common.comVarUserDEPT == "해외영업팀" || Common.comVarUserDEPT == "관리팀" || Common.comVarUserDEPT == "전산팀"))
            {
                XtraMessageBox.Show("권한이 없습니다. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);       
                return;
            }

            frmPTN_MNG_4 _frm = new frmPTN_MNG_4();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_PTN_Group_Mail_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmPTN_Group_MNG _frm = new frmPTN_Group_MNG();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_PTN_Rating_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmPTN_Rating_2 _frm = new frmPTN_Rating_2();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_PTN_Auto_Mail_New_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmPTN_Mail_Send_2 _frm = new frmPTN_Mail_Send_2();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_PTN_Select_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmPTN_Select_3 _frm = new frmPTN_Select_3();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_PTN_Select2_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmPTN_Select_2 _frm = new frmPTN_Select_2();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_Popup_Quit_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Popup.Visible = false;
        }

        private void pnl_Popup_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_Popup_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Popup.Left += e.X - PanelMouseDownLocation.X;
                pnl_Popup.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void cmd_Dashboard_3_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmDashBoard_3 frm_4 = new frmDashBoard_3();
            frm_4.MdiParent = this;
            frm_4.Show();

            frm_4.cmd_Search_Click(null, null);
        }

        private void pic_Liq_Dev_Staus_Click(object sender, EventArgs e)
        {
            //=====
            if (_frmLiquidation_Status_1 == null) _frmLiquidation_Status_1 = new frmLiquidation_Status_1();
            if (_frmLiquidation_Status_1.IsDisposed == true) _frmLiquidation_Status_1 = new frmLiquidation_Status_1();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmLiquidation_Status_1.GetType(), this))
                {
                    //=====
                    _frmLiquidation_Status_1 = new frmLiquidation_Status_1();
                    _frmLiquidation_Status_1.MdiParent = this;
                    _frmLiquidation_Status_1.Show();
                }
                else
                {
                    _frmLiquidation_Status_1.MdiParent = this;
                    _frmLiquidation_Status_1.Show();
                }
            }
            else
            {
                //=====
                frmLiquidation_Status_1 _frm = new frmLiquidation_Status_1();
                _frm.MdiParent = this;
                _frm.Show();
            }
        }

        private void cmd_Misu_Oversea_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT == "관리팀" || Common.comVarUserDEPT == "해외영업팀" || Common.comVarUserID == "RKM")
            {
                frmMisu_Oversea frm_6 = new frmMisu_Oversea(); //===== 해외 파트너 미수금
                frm_6.MdiParent = this;
                frm_6.Show();
            }           
        }

        private void cmd_Expense_Input_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmOM_Expense_Input _frm = new frmOM_Expense_Input();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_Expense_Search_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            frmOM_Expense_Search _frm = new frmOM_Expense_Search();
            _frm.MdiParent = this;
            _frm.Show();

            _frm.dtm_Date1.Text = Common.comVarUserDate;
            _frm.dtm_Date2.Text = Common.comVarUserDate;
        }

        private void BMG_Unused_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (_frmBooking_Unused == null) _frmBooking_Unused = new frmBooking_Unused();
            if (_frmBooking_Unused.IsDisposed == true) _frmBooking_Unused = new frmBooking_Unused();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmBooking_Unused.GetType(), this))
                {
                    _frmBooking_Unused = new frmBooking_Unused();

                    _frmBooking_Unused.MdiParent = this;
                    _frmBooking_Unused.Show();
                }
                else
                {
                    _frmBooking_Unused.MdiParent = this;
                    _frmBooking_Unused.Show();
                }
            }
            else
            {
                //=====
                frmBooking_Unused frm = new frmBooking_Unused();
                frm.MdiParent = this;
                frm.Show();
                
            }
        }

        private void cmd_Weekly_Work_Report_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT == "영업팀" || Common.comVarUserDEPT == "해외영업팀" ||
                Common.comVarUser_K_Name == "서봉진" || Common.comVarUser_K_Name == "나경문" || Common.comVarUser_K_Name == "서용호" ||
                Common.comVarUser_K_Name == "김승현" || Common.comVarUser_K_Name == "전승진" || Common.comVarUser_K_Name == "황해경" ||
                Common.comVarUser_K_Name == "이윤서" || Common.comVarUser_K_Name == "황두연" || Common.comVarUser_K_Name == "채은아" || Common.comVarUser_K_Name == "강환곤")
            {
                frmWeekly_Work_Report _frm = new frmWeekly_Work_Report();
                _frm.MdiParent = this;
                _frm.Show();
            }
        }

        private void cmd_WebFmolsLog_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (Common.comVarUserDEPT == "전산팀" || Common.comVarUser_K_Name == "나경문" || Common.comVarUser_K_Name == "전승진")
            {
                frmWebFmolsLog _frm = new frmWebFmolsLog();
                _frm.MdiParent = this;
                _frm.Show();
            }
        }

        private void cmd_WebFmolsLog_Kakao_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (Common.comVarUserDEPT == "전산팀" || Common.comVarUser_K_Name == "나경문" || Common.comVarUser_K_Name == "전승진")
            {
                frmWebFmolsLog_Kakao _frm = new frmWebFmolsLog_Kakao();
                _frm.MdiParent = this;
                _frm.Show();
            }
        }

        private void pic_Weekly_Report_Click(object sender, EventArgs e)
        {
            //=====
            frmWeekly_Work_Report _frm = new frmWeekly_Work_Report();
            _frm.MdiParent = this;
            _frm.Show();
        }

        private void cmd_Customer_HyperlinkClick(object sender, DevExpress.Utils.HyperlinkClickEventArgs e)
        {

        }

        private void cmd_forman_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            _frmForman = new frmForman();
            _frmForman.MdiParent = this;
            _frmForman.Show();
        }

        private void ShowPushMessage(string scode)
        {
            var mainForm = Application.OpenForms[0];

            if (mainForm.InvokeRequired)
            {
                mainForm.Invoke(new MethodInvoker(delegate()
                {
                    F_LOGIS_CODE.Form.frmPush.ShowPush(scode);
                }));
            }
            else
            {
                F_LOGIS_CODE.Form.frmPush.ShowPush(scode);
            }
        }


        class AutoClosingMessageBox
        {
            [System.Runtime.InteropServices.DllImport("user32.dll", SetLastError = true)]

            static extern IntPtr FindWindow(string lpClassName, string lpWindowName);
            [System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Auto)]


            static extern IntPtr SendMessage(IntPtr hWnd, UInt32 Msg, IntPtr wParam, IntPtr lParam);

            System.Threading.Timer _timeoutTimer; //쓰레드 타이머 

            string _caption; const int WM_CLOSE = 0x0010; //close 명령 


            AutoClosingMessageBox(string text, string caption, int timeout)
            {
                _caption = caption;
                _timeoutTimer = new System.Threading.Timer(OnTimerElapsed, null, timeout, System.Threading.Timeout.Infinite);
                MessageBox.Show(text, caption);
            }

            //생성자 함수 
            public static void Show(string text, string caption, int timeout)
            {
                new AutoClosingMessageBox(text, caption, timeout);
            }

            //시간이 다되면 close 메세지를 보냄 

            void OnTimerElapsed(object state)
            {
                IntPtr mbWnd = FindWindow(null, _caption);
                if (mbWnd != IntPtr.Zero)
                    SendMessage(mbWnd, WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
                _timeoutTimer.Dispose();
            }


        }
         


    }
}
