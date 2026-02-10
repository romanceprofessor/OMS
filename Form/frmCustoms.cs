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
using System.Xml;

using System.Data.SqlClient;

using OMS.SQL;
using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmCustoms : DevExpress.XtraEditors.XtraForm
    {
        //=====
        frmBookingInput_SO _frmBookingInput_SO = null;
        frmBookingInput_AO _frmBookingInput_AO = null;
        frmBookingInput _frmBookingInput = null;

        DataTable dt_1 = new DataTable();
        DataTable _tbl_B = new DataTable();
        DataTable _tbl_I = new DataTable();
        DataTable _tbl_O = new DataTable();

        SqlDataReader dr_1;


        private DataTable create_Table_Customs_I()
        {
            //=====
            _tbl_I.Columns.Add("number", typeof(string));                   // Count Number                
            _tbl_I.Columns.Add("cargtrcnrelabsoptpcd", typeof(string));     // 처리단계
            _tbl_I.Columns.Add("prcsdttm", typeof(string));                 // 처리일시
            _tbl_I.Columns.Add("shedsgn", typeof(string));                  // 장치장/장치장위치
            _tbl_I.Columns.Add("shednm", typeof(string));                   // 장치장명
            _tbl_I.Columns.Add("pckgcnt", typeof(string));                  // 포장개수
            _tbl_I.Columns.Add("wght", typeof(string));                     // 중량
            _tbl_I.Columns.Add("rlbrdttm", typeof(string));                 // 반출입(처리)일시
            _tbl_I.Columns.Add("rlbrcn", typeof(string));                   // 반출입(처리)내용
            _tbl_I.Columns.Add("dclrno", typeof(string));                   // 신고번호
            _tbl_I.Columns.Add("rlbrbssno", typeof(string));                // 반출입근거번호
            return _tbl_I;
        }

        private DataTable create_Table_Customs_O()
        {
            //=====
            _tbl_O.Columns.Add("number", typeof(string));                   // Count Number
            _tbl_O.Columns.Add("exppnconm", typeof(string));                // 수출자
            _tbl_O.Columns.Add("acptdt", typeof(string));                   // 수리일자
            _tbl_O.Columns.Add("csclpckgcnt", typeof(string));              // 통관포장
            _tbl_O.Columns.Add("expdclrno", typeof(string));                // 수출신고
            _tbl_O.Columns.Add("loaddtytmlm", typeof(string));              // 적재의무
            _tbl_O.Columns.Add("csclwght", typeof(string));                 // 통관중량
            _tbl_O.Columns.Add("mrn", typeof(string));                      // 적하목록관리번호
            _tbl_O.Columns.Add("shpmairptportnm", typeof(string));          // 선기적지
            _tbl_O.Columns.Add("shpmpckgcnt", typeof(string));              // 선기적포장개수
            _tbl_O.Columns.Add("dvdewdrw", typeof(string));                 // 분할회수
            _tbl_O.Columns.Add("tkofdt", typeof(string));                   // 출항일자
            _tbl_O.Columns.Add("shpmwght", typeof(string));                 // 선기적중량
            _tbl_O.Columns.Add("shpmcmplyn", typeof(string));               // 선기적완료여부
            return _tbl_O;
        }


        public frmCustoms()
        {
            InitializeComponent();
            //======
            grd_List2.DataSource = create_Table_Customs_I();
            grd_List3.DataSource = create_Table_Customs_O();
        }

        public void search_Booking_Note()
        {
            string sDate1 = null, sDate2 = null;

            //=====
            sDate1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            dr_1 = f_om_booking.getBooking_J_2(sDate1, sDate2);

            dt_1.Clear();
            dt_1.Load(dr_1);
            dr_1.Close();

            grd_List.DataSource = dt_1;
        }

        public void search_Customs_I(string sArg_b_ref_no, string sArg_HBL_No, string sArg_Year, string sArg_MBL_No)
        {
            //======
            string sCargoMtNo = "", sPrgStts, sShcoFlco, sMBLNo = "", sHBLNo = "", sMHBLNo, sCargTp, sShipNm, sCsclPrgsStts, sPrcsDttm, sShipNatNm, sAgnc, sPrnm, sLdprCd, sPckGcnt;
            string sTtWg, sDsprCd, sEtprCstm, sMsrm, sBlPtNm, sEtprDt, sVydf, sMtrgtCargYnNm, sCntrGcnt, sSpcnCargCd, sCntrNo;
            string sCargTrcnRelaBsopTpcd, sShedSgn, sShedNm, sWght, sRlbrDttm, sRlbrCn, sDclrNo, sRlbrBssNo, wghtUt;
            string URLString = null;
            string sResult = null;
            string sCheck = null;
            int rowHandle;

            xtraTabControl1.SelectedTabPage = Import_Customs;
            clear_Form_I();
            Application.DoEvents();

            //=====
            URLString = @"https://unipass.customs.go.kr:38010/ext/rest/cargCsclPrgsInfoQry/retrieveCargCsclPrgsInfo?crkyCn=v200y146a087q141c060m070m0&hblNo=" + sArg_HBL_No + "&blYy=" + sArg_Year + "";

            XmlDocument doc1 = new XmlDocument();
            doc1.Load(URLString);
            XmlElement root = doc1.DocumentElement;

            string sCount = root.SelectSingleNode("/cargCsclPrgsInfoQryRtnVo/tCnt").InnerText;

            if (sCount == "-1" || sCount == "0")
            {
                XtraMessageBox.Show("Customs Information not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }
            XmlNodeList nodes = root.SelectNodes("/cargCsclPrgsInfoQryRtnVo/cargCsclPrgsInfoQryVo");

            //=====
            foreach (XmlNode node in nodes)
            {
                sCargoMtNo = node["cargMtNo"].InnerText;                           // 화물관리번호
                sPrgStts = node["prgsStts"].InnerText;                              // 진행상태
                sShcoFlco = node["shcoFlco"].InnerText;                            // 선사항공사

                sMBLNo = node["mblNo"].InnerText;                                  // 마스터
                sHBLNo = node["hblNo"].InnerText;                                  // 하우스
                sMHBLNo = sMBLNo + "-" + sHBLNo;                                   //마스터, 하우스 BL
                sCargTp = node["cargTp"].InnerText;                                // 화물구분
                sShipNm = node["shipNm"].InnerText;                                // 선박항공편명
                sCsclPrgsStts = node["csclPrgsStts"].InnerText;                    // 통관진행상태
                sPrcsDttm = node["prcsDttm"].InnerText;                            // 처리일시
                sShipNatNm = node["shipNatNm"].InnerText;                          // 선박국적
                sAgnc = node["agnc"].InnerText;                                    // 선박대리점
                sPrnm = node["prnm"].InnerText;                                    // 품명
                sLdprCd = node["ldprCd"].InnerText;                                // 적재항
                sPckGcnt = node["pckGcnt"].InnerText + node["pckUt"].InnerText;    // 포장개수
                sTtWg = node["ttwg"].InnerText + node["wghtUt"].InnerText;         // 총중량
                sDsprCd = node["dsprCd"].InnerText + node["dsprNm"].InnerText;     // 양륙항
                sEtprCstm = node["etprCstm"].InnerText;                            // 입항세관
                sMsrm = node["msrm"].InnerText;                                    // 용적
                sBlPtNm = node["blPtNm"].InnerText;                                // BL 유형
                sEtprDt = node["etprDt"].InnerText;                                // 입항일
                sVydf = node["vydf"].InnerText;                                    // 항차
                sMtrgtCargYnNm = node["mtTrgtCargYnNm"].InnerText;                 // 관리대상지정여부
                sCntrGcnt = node["cntrGcnt"].InnerText;                            // 컨테이너개수
                //string 반출의무과태료 = node["mtTrgtCargYnNm"].InnerText;
                //string 신고지연가산세 = node["mtTrgtCargYnNm"].InnerText;
                sSpcnCargCd = node["spcnCargCd"].InnerText;                        // 특수화물코드
                sCntrNo = node["cntrNo"].InnerText;                                // 컨테이너번호

                //=====
                if (sPrcsDttm != "")
                    sPrcsDttm = sPrcsDttm.Substring(0, 4) + "-" + sPrcsDttm.Substring(4, 2) + "-" + sPrcsDttm.Substring(6, 2) + " " + sPrcsDttm.Substring(8, 2) + ":" + sPrcsDttm.Substring(10, 2) + ":" + sPrcsDttm.Substring(12, 2);

                if (sEtprDt != "")
                    sEtprDt = sEtprDt.Substring(0, 4) + "-" + sEtprDt.Substring(4, 2) + "-" + sEtprDt.Substring(6, 2);

                //=====
                txt_N1.Text = sCargoMtNo;
                txt_N2.Text = sPrgStts;
                txt_N3.Text = sShcoFlco;
                txt_N4.Text = sMHBLNo;
                txt_N5.Text = sCargTp;
                txt_N6.Text = sShipNm;
                txt_N7.Text = sCsclPrgsStts;
                txt_N8.Text = sPrcsDttm;
                txt_N9.Text = sShipNatNm;
                txt_N10.Text = sAgnc;
                txt_N11.Text = sPrnm;
                txt_N12.Text = sLdprCd;
                txt_N13.Text = sPckGcnt;
                txt_N14.Text = sTtWg;
                txt_N15.Text = sDsprCd;
                txt_N16.Text = sEtprCstm;
                txt_N17.Text = sMsrm;
                txt_N18.Text = sBlPtNm;
                txt_N19.Text = sEtprDt;
                txt_N20.Text = sVydf;
                txt_N21.Text = sMtrgtCargYnNm;
                txt_N22.Text = sCntrGcnt;
                //txt_N23.Text = 반출의무과태료;
                //txt_N24.Text = 신고지연가산세;
                txt_N25.Text = sSpcnCargCd;
                txt_N26.Text = sCntrNo;
            }
            //=====
            XmlNodeList nodes2 = root.SelectNodes("/cargCsclPrgsInfoQryRtnVo/cargCsclPrgsInfoDtlQryVo");
            foreach (XmlNode node2 in nodes2)
            {
                grd_List_View2.AddNewRow();
                int iRowHandle = grd_List_View2.GetRowHandle(grd_List_View2.DataRowCount);

                sCargTrcnRelaBsopTpcd = node2["cargTrcnRelaBsopTpcd"].InnerText;  // 처리단계
                sPrcsDttm = node2["prcsDttm"].InnerText;                          // 처리일시
                sShedSgn = node2["shedSgn"].InnerText;                            // 장치장장치위치
                sShedNm = node2["shedNm"].InnerText;                              // 장치장명
                sPckGcnt = node2["pckGcnt"].InnerText + node2["pckUt"].InnerText; // 포장개수
                sWght = node2["wght"].InnerText;                                  // 중량
                wghtUt = node2["wghtUt"].InnerText;                               // 중량단위
                sRlbrDttm = node2["rlbrDttm"].InnerText;                          // 반출입처리일시
                sRlbrCn = node2["rlbrCn"].InnerText;                              // 반출입처리내용
                sDclrNo = node2["dclrNo"].InnerText;                              // 신고번호
                sRlbrBssNo = node2["rlbrBssNo"].InnerText;                        // 반출입근거번호

                if (sPrcsDttm != "")
                    sPrcsDttm = sPrcsDttm.Substring(0, 4) + "-" + sPrcsDttm.Substring(4, 2) + "-" + sPrcsDttm.Substring(6, 2) + " " + sPrcsDttm.Substring(8, 2) + ":" + sPrcsDttm.Substring(10, 2) + ":" + sPrcsDttm.Substring(12, 2);

                if (sWght != "")
                    sWght = string.Format("{0:#,##0.##}", double.Parse(sWght));

                sWght = sWght + wghtUt;

                //=====
                grd_List_View2.SetRowCellValue(iRowHandle, grd_List_View2.Columns["number"], sCount);
                grd_List_View2.SetRowCellValue(iRowHandle, grd_List_View2.Columns["cargtrcnrelabsoptpcd"], sCargTrcnRelaBsopTpcd);
                grd_List_View2.SetRowCellValue(iRowHandle, grd_List_View2.Columns["prcsdttm"], sPrcsDttm);
                grd_List_View2.SetRowCellValue(iRowHandle, grd_List_View2.Columns["shedsgn"], sShedSgn);
                grd_List_View2.SetRowCellValue(iRowHandle, grd_List_View2.Columns["shednm"], sShedNm);
                grd_List_View2.SetRowCellValue(iRowHandle, grd_List_View2.Columns["pckgcnt"], sPckGcnt);
                grd_List_View2.SetRowCellValue(iRowHandle, grd_List_View2.Columns["wght"], sWght);
                grd_List_View2.SetRowCellValue(iRowHandle, grd_List_View2.Columns["rlbrdttm"], sRlbrDttm);
                grd_List_View2.SetRowCellValue(iRowHandle, grd_List_View2.Columns["rlbrcn"], sRlbrCn);
                grd_List_View2.SetRowCellValue(iRowHandle, grd_List_View2.Columns["dclrno"], sDclrNo);
                grd_List_View2.SetRowCellValue(iRowHandle, grd_List_View2.Columns["rlbrbssno"], sRlbrBssNo);

                sCount = (Int32.Parse(sCount) - 1).ToString();
            }

            //=====
            grd_List_View2.RefreshData();
            Application.DoEvents();


            if (grd_List_View.IsEmpty)
                return;

            //=====
            if (sArg_HBL_No != "")
            {
                sCheck = f_co_customs.check_Data_HBL_No(sArg_HBL_No);

                if (sCheck == "Y")
                {
                    sResult = f_co_customs_i_main.update_Customs_I_Main(txt_N1.Text.Trim(), txt_N2.Text.Trim(), txt_N3.Text.Trim(), sMBLNo, sHBLNo, txt_N5.Text.Trim(), txt_N6.Text.Trim(),
                                                                        txt_N7.Text.Trim(), txt_N8.Text.Trim(), txt_N9.Text.Trim(), txt_N10.Text.Trim(), txt_N11.Text.Trim(), txt_N12.Text.Trim(), txt_N13.Text.Trim(),
                                                                        txt_N14.Text.Trim(), txt_N15.Text.Trim(), txt_N16.Text.Trim(), txt_N17.Text.Trim(), txt_N18.Text.Trim(), txt_N19.Text.Trim(), txt_N20.Text.Trim(),
                                                                        txt_N21.Text.Trim(), txt_N22.Text.Trim(), txt_N25.Text.Trim(), txt_N26.Text.Trim());

                    save_Customs_I_Sub(txt_N1.Text.Trim(), sMBLNo, sHBLNo);

                    rowHandle = grd_List_View.FocusedRowHandle;

                    if (!grd_List_View2.IsEmpty)
                    {
                        if (grd_List_View2.GetRowCellValue(0, grd_List_View2.Columns["rlbrcn"]).ToString() == "수입신고 수리후 반출")
                        {
                            sResult = f_co_customs.update_Customs(sArg_HBL_No, "최종반출완료");
                            grd_List_View.SetRowCellValue(rowHandle, grd_List_View.Columns["STATUS"], "최종반출완료");
                        }
                        else
                        {
                            sResult = f_co_customs.update_Customs(sArg_HBL_No, txt_N2.Text.Trim());
                            grd_List_View.SetRowCellValue(rowHandle, grd_List_View.Columns["STATUS"], txt_N2.Text.Trim());
                        }

                        //grd_List.RefreshDataSource();
                        //grd_List_View.RefreshData();
                    }
                }
                else
                {
                    sResult = f_co_customs_i_main.save_Customs_I_Main(txt_N1.Text.Trim(), txt_N2.Text.Trim(), txt_N3.Text.Trim(), sMBLNo, sHBLNo, txt_N5.Text.Trim(), txt_N6.Text.Trim(),
                                                                      txt_N7.Text.Trim(), txt_N8.Text.Trim(), txt_N9.Text.Trim(), txt_N10.Text.Trim(), txt_N11.Text.Trim(), txt_N12.Text.Trim(), txt_N13.Text.Trim(),
                                                                      txt_N14.Text.Trim(), txt_N15.Text.Trim(), txt_N16.Text.Trim(), txt_N17.Text.Trim(), txt_N18.Text.Trim(), txt_N19.Text.Trim(), txt_N20.Text.Trim(),
                                                                      txt_N21.Text.Trim(), txt_N22.Text.Trim(), txt_N25.Text.Trim(), txt_N26.Text.Trim());

                    save_Customs_I_Sub(txt_N1.Text.Trim(), sMBLNo, sHBLNo);

                    rowHandle = grd_List_View.FocusedRowHandle;

                    if (grd_List_View2.GetRowCellValue(0, grd_List_View2.Columns["rlbrcn"]).ToString() == "수입신고 수리후 반출")
                    {
                        sResult = f_co_customs.save_Customs(sArg_b_ref_no, sArg_MBL_No, sArg_HBL_No, "최종반출완료");
                        grd_List_View.SetRowCellValue(rowHandle, grd_List_View.Columns["STATUS"], "최종반출완료");
                    }
                    else
                    {
                        sResult = f_co_customs.save_Customs(sArg_b_ref_no, sArg_MBL_No, sArg_HBL_No, txt_N2.Text.Trim());
                        grd_List_View.SetRowCellValue(rowHandle, grd_List_View.Columns["STATUS"], txt_N2.Text.Trim());
                    }

                    //grd_List.RefreshDataSource();
                    //grd_List_View.RefreshData();
                }
            }

            grd_List.RefreshDataSource();
            grd_List_View.RefreshData();

        }

        private void save_Customs_I_Sub(string sArg_cargMtNo, string sArg_MBL_No, string sArg_HBL_No)
        {
            //=====
            string sResult, sSeq = "", sCargTrcnRelaBsopTpcd = "";
            string sPrcsDttm = "", sShedSgn = "", sShedNm = "", sPckGcnt = "", sWght = "", sRlbrDttm = "", sRlbrCn = "";
            string sDclrNo = "", sRlbrBssNo = "";

            //=====
            sResult = f_co_customs_i_sub.delete_Customs_I_Sub(sArg_cargMtNo);

            for (int i = 0; i <= grd_List_View2.DataRowCount - 1; i++)
            {
                if (grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["number"]).ToString().Trim() != "")
                    sSeq = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["number"]).ToString().Trim();

                if (grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["cargtrcnrelabsoptpcd"]).ToString().Trim() != "")
                    sCargTrcnRelaBsopTpcd = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["cargtrcnrelabsoptpcd"]).ToString().Trim();

                if (grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["prcsdttm"]).ToString().Trim() != "")
                    sPrcsDttm = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["prcsdttm"]).ToString().Trim();

                if (grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["shedsgn"]).ToString().Trim() != "")
                    sShedSgn = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["shedsgn"]).ToString().Trim();

                if (grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["shednm"]).ToString().Trim() != "")
                    sShedNm = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["shednm"]).ToString().Trim();

                if (grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["pckgcnt"]).ToString().Trim() != "")
                    sPckGcnt = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["pckgcnt"]).ToString().Trim();

                if (grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["wght"]).ToString().Trim() != "")
                    sWght = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["wght"]).ToString().Trim();

                if (grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["rlbrdttm"]).ToString().Trim() != "")
                    sRlbrDttm = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["rlbrdttm"]).ToString().Trim();

                if (grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["rlbrcn"]).ToString().Trim() != "")
                    sRlbrCn = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["rlbrcn"]).ToString().Trim();

                if (grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["dclrno"]).ToString().Trim() != "")
                    sDclrNo = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["dclrno"]).ToString().Trim();

                if (grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["rlbrbssno"]).ToString().Trim() != "")
                    sRlbrBssNo = grd_List_View2.GetRowCellValue(i, grd_List_View2.Columns["rlbrbssno"]).ToString().Trim();


                sResult = f_co_customs_i_sub.save_Customs_I_Sub(sSeq, sArg_cargMtNo, sArg_MBL_No, sArg_HBL_No, sCargTrcnRelaBsopTpcd, sPrcsDttm, sShedSgn, sShedNm,
                                                                sPckGcnt, sWght, sRlbrDttm, sRlbrCn, sDclrNo, sRlbrBssNo);
            }
        }



        private void search_Customs_O(string sArg_HBL_No, string sArg_MBL_No, string sArg_b_ref_no)
        {
            //======
            string sExppnConm, sAcptDt, sCsclPckGcnt, sExpDclrNo, sLoadDtyTmlm, sCsclWght, sMrn, sShpmAirptPortNm, sShpmPckGcnt, sDvdeWdrw, sTkofDt, sShpmWght, sShpmCmplYn;
            string URLString = null;
            string sResult = null;
            string sCheck = null;
            int rowHandle;

            xtraTabControl1.SelectedTabPage = Export_Customs;
            clear_Form_O();
            Application.DoEvents();

            //======
            URLString = @"https://unipass.customs.go.kr:38010/ext/rest/expDclrNoPrExpFfmnBrkdQry/retrieveExpDclrNoPrExpFfmnBrkd?crkyCn=v240r146n067v181u000r030w0&blNo=" + sArg_HBL_No + "";

            XmlDocument doc1 = new XmlDocument();
            doc1.Load(URLString);
            XmlElement root = doc1.DocumentElement;

            string sCount = root.SelectSingleNode("/expDclrNoPrExpFfmnBrkdQryRtnVo/tCnt").InnerText;

            if (sCount == "-1" || sCount == "0")
            {
                XtraMessageBox.Show("Customs Information not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }
            XmlNodeList nodes = root.SelectNodes("/expDclrNoPrExpFfmnBrkdQryRtnVo/expDclrNoPrExpFfmnBrkdBlNoQryRsltVo");

            //======
            foreach (XmlNode node in nodes)
            {
                grd_List_View3.AddNewRow();
                int iRowHandle = grd_List_View3.GetRowHandle(grd_List_View3.DataRowCount);

                sExppnConm = node["exppnConm"].InnerText;                                   // 수출자
                sAcptDt = node["acptDt"].InnerText;                                         // 수리일자
                sCsclPckGcnt = node["csclPckGcnt"].InnerText + node["csclPckUt"].InnerText; // 통관포장개수
                sExpDclrNo = node["expDclrNo"].InnerText;                                   // 수출신고번호
                sLoadDtyTmlm = node["loadDtyTmlm"].InnerText;                               // 적재의무기한
                sCsclWght = node["csclWght"].InnerText;                                     // 통관중량
                sMrn = node["mrn"].InnerText;                                               // 적하목록관리번호
                sShpmAirptPortNm = node["shpmAirptPortNm"].InnerText;                       // 선기적지
                sShpmPckGcnt = node["shpmPckGcnt"].InnerText;                               // 선기적포장개수
                sDvdeWdrw = node["dvdeWdrw"].InnerText;                                     // 분할회수
                sTkofDt = node["tkofDt"].InnerText;                                         // 출항일자
                sShpmWght = node["shpmWght"].InnerText;                                     // 선기적중량
                sShpmCmplYn = node["shpmCmplYn"].InnerText;                                 // 선기적완료여부

                //======
                if (sExpDclrNo != "")
                    sExpDclrNo = sExpDclrNo.Substring(0, 5) + "-" + sExpDclrNo.Substring(5, 2) + "-" + sExpDclrNo.Substring(7, 7);

                if (sAcptDt != "")
                    sAcptDt = sAcptDt.Substring(0, 4) + "-" + sAcptDt.Substring(4, 2) + "-" + sAcptDt.Substring(6, 2);

                if (sLoadDtyTmlm != "")
                    sLoadDtyTmlm = sLoadDtyTmlm.Substring(0, 4) + "-" + sLoadDtyTmlm.Substring(4, 2) + "-" + sLoadDtyTmlm.Substring(6, 2);

                if (sTkofDt != "")
                    sTkofDt = sTkofDt.Substring(0, 4) + "-" + sTkofDt.Substring(4, 2) + "-" + sTkofDt.Substring(6, 2);

                if (sCsclWght != "")
                    sCsclWght = string.Format("{0:#,##0.##}", double.Parse(sCsclWght));

                if (sShpmWght != "")
                    sShpmWght = string.Format("{0:#,##0.##}", double.Parse(sShpmWght));

                if (sShpmCmplYn == "Y")
                    sShpmCmplYn = "YES";

                //======
                if (grd_List_View3.DataRowCount == 0)
                {
                    txt_Importer.Text = sExppnConm;
                    txt_Accept_DT.Text = sAcptDt;
                    txt_Custom_P_C.Text = sCsclPckGcnt;
                    txt_Import_No.Text = sExpDclrNo;
                    txt_Load_DT.Text = sLoadDtyTmlm;
                    txt_Custom_WT.Text = sCsclWght;
                    txt_MRN_No.Text = sMrn;
                    txt_Loading_Place.Text = sShpmAirptPortNm;
                    txt_Loading_P_C.Text = sShpmPckGcnt;
                    txt_Seg_C.Text = sDvdeWdrw;
                    txt_Dep_DT.Text = sTkofDt;
                    txt_Loading_WT.Text = sShpmWght;
                    txt_Loading_Comp.Text = sShpmCmplYn;
                }

                //======
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["number"], sCount);
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["exppnconm"], sExppnConm);
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["acptdt"], sAcptDt);
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["csclpckgcnt"], sCsclPckGcnt);
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["expdclrno"], sExpDclrNo);
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["loaddtytmlm"], sLoadDtyTmlm);
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["csclwght"], sCsclWght);
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["mrn"], sMrn);
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["shpmairptportnm"], sShpmAirptPortNm);
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["shpmpckgcnt"], sShpmPckGcnt);
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["dvdewdrw"], sDvdeWdrw);
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["tkofdt"], sTkofDt);
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["shpmwght"], sShpmWght);
                grd_List_View3.SetRowCellValue(iRowHandle, grd_List_View3.Columns["shpmcmplyn"], sShpmCmplYn);

                sCount = (Int32.Parse(sCount) - 1).ToString();
            }

            //======
            grd_List_View3.RefreshData();
            grd_List_View3.Focus();
            grd_List_View3.SelectRow(0);
            Application.DoEvents();

            //=====
            sCheck = f_co_customs.check_Data_HBL_No(sArg_HBL_No);

            if (sCheck != "Y")
            {
                save_Customs_O_Main(sArg_HBL_No, sArg_MBL_No);

                sResult = f_co_customs.save_Customs(sArg_b_ref_no, "", sArg_HBL_No, "OK");
                rowHandle = grd_List_View.FocusedRowHandle;
                grd_List_View.SetRowCellValue(rowHandle, grd_List_View.Columns["STATUS"], "OK");

                grd_List.RefreshDataSource();
                grd_List_View.RefreshData();
            }

        }

        private void save_Customs_O_Main(string sArg_HBL_No, string sArg_MBL_No)
        {
            //=====
            string sResult, sSeq = "", sExppnconm = "", sAcptdt = "", sCsclpckgcnt = "", sExpdclrno = "", sTkofdt = "";
            string sLoaddtytmlm = "", sCsclwght = "", sMrn = "", sShpmairptportnm = "", sDvdewdrw = "", sShpmwght = "", sShpmcmplyn = "", sShpmpkgcnt = "";

            //=====
            sResult = f_co_customs_o_main.delete_Customs_O_Main(sArg_HBL_No);

            for (int i = 0; i <= grd_List_View3.DataRowCount - 1; i++)
            {
                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["number"]).ToString().Trim() != "")
                    sSeq = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["number"]).ToString().Trim();

                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["exppnconm"]).ToString().Trim() != "")
                    sExppnconm = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["exppnconm"]).ToString().Trim();

                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["acptdt"]).ToString().Trim() != "")
                    sAcptdt = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["acptdt"]).ToString().Trim();

                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["csclpckgcnt"]).ToString().Trim() != "")
                    sCsclpckgcnt = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["csclpckgcnt"]).ToString().Trim();

                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["expdclrno"]).ToString().Trim() != "")
                    sExpdclrno = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["expdclrno"]).ToString().Trim();

                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["loaddtytmlm"]).ToString().Trim() != "")
                    sLoaddtytmlm = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["loaddtytmlm"]).ToString().Trim();

                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["csclwght"]).ToString().Trim() != "")
                    sCsclwght = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["csclwght"]).ToString().Trim();

                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["mrn"]).ToString().Trim() != "")
                    sMrn = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["mrn"]).ToString().Trim();

                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["shpmairptportnm"]).ToString().Trim() != "")
                    sShpmairptportnm = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["shpmairptportnm"]).ToString().Trim();

                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["shpmpckgcnt"]).ToString().Trim() != "")
                    sShpmpkgcnt = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["shpmpckgcnt"]).ToString().Trim();

                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["dvdewdrw"]).ToString().Trim() != "")
                    sDvdewdrw = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["dvdewdrw"]).ToString().Trim();

                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["tkofdt"]).ToString().Trim() != "")
                    sTkofdt = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["tkofdt"]).ToString().Trim();

                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["shpmwght"]).ToString().Trim() != "")
                    sShpmwght = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["shpmwght"]).ToString().Trim();

                if (grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["shpmcmplyn"]).ToString().Trim() != "")
                    sShpmcmplyn = grd_List_View3.GetRowCellValue(i, grd_List_View3.Columns["shpmcmplyn"]).ToString().Trim();

                sResult = f_co_customs_o_main.save_Customs_O_Main(sArg_MBL_No, sArg_HBL_No, sSeq, sExppnconm, sAcptdt, sCsclpckgcnt, sExpdclrno, sLoaddtytmlm,
                                                                  sCsclwght, sMrn, sShpmairptportnm, sShpmpkgcnt, sDvdewdrw, sTkofdt, sShpmwght, sShpmcmplyn);
            }
        }

        private void grd_List_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sI_O = null;
            string sb_ref_no = null, sMBL_No = null, sHBL_No = null;
            string sETD = null;
            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_List_View.FocusedRowHandle;
            if (rowHandle >= 0)
            {
                //=====
                sb_ref_no = grd_List_View.GetRowCellValue(rowHandle, "B_REF_NO").ToString();
                sI_O = grd_List_View.GetRowCellValue(rowHandle, "SHIP_TYPE").ToString();
                sMBL_No = grd_List_View.GetRowCellValue(rowHandle, "MBL_NO").ToString();
                sHBL_No = grd_List_View.GetRowCellValue(rowHandle, "HBL_NO").ToString();
                sETD = grd_List_View.GetRowCellValue(rowHandle, "PORT_1_ETD").ToString();

                if (sHBL_No != "")
                {
                    if (sI_O == "I")
                    {
                        //======
                        clear_Form_I();
                        clear_Form_O();

                        //int iPos = sHBL_No.IndexOf(",");

                        //if (iPos > 0)
                            //search_Customs_I(sHBL_No.Substring(0, iPos).Replace("-", ""), sETD.Substring(0, 4).Trim(), sb_ref_no, sMBL_No);
                        //else
                            search_Customs_I(sb_ref_no, sHBL_No.Replace("-", ""), sETD.Substring(0, 4).Trim(), sMBL_No);

                        xtraTabControl1.SelectedTabPage = Import_Customs;
                    }
                    else
                    {
                        //=======
                        clear_Form_I();
                        clear_Form_O();

                        //int iPos = sHBL_No.IndexOf(",");

                        //if (iPos > 0)
                            //search_Customs_O(sHBL_No.Substring(0, iPos).Replace("-", ""), sMBL_No, sb_ref_no);
                        //else
                            search_Customs_O(sHBL_No.Replace("-", ""), sMBL_No, sb_ref_no);

                        xtraTabControl1.SelectedTabPage = Export_Customs;
                    }
                }
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void clear_Form_I()
        {
            //========
            txt_N1.Text = "";
            txt_N2.Text = "";
            txt_N3.Text = "";
            txt_N4.Text = "";
            txt_N5.Text = "";
            txt_N6.Text = "";
            txt_N7.Text = "";
            txt_N8.Text = "";
            txt_N9.Text = "";
            txt_N10.Text = "";
            txt_N11.Text = "";
            txt_N12.Text = "";
            txt_N13.Text = "";
            txt_N14.Text = "";
            txt_N15.Text = "";
            txt_N16.Text = "";
            txt_N17.Text = "";
            txt_N18.Text = "";
            txt_N19.Text = "";
            txt_N20.Text = "";
            txt_N21.Text = "";
            txt_N22.Text = "";
            txt_N23.Text = "";
            txt_N24.Text = "";
            txt_N25.Text = "";
            txt_N26.Text = "";

            _tbl_I.Clear();
            grd_List2.DataSource = null;
            grd_List2.DataSource = _tbl_I;
        }

        private void clear_Form_O()
        {
            txt_Importer.Text = "";
            txt_Accept_DT.Text = "";
            txt_Custom_P_C.Text = "";
            txt_Import_No.Text = "";
            txt_Load_DT.Text = "";
            txt_Custom_WT.Text = "";
            txt_MRN_No.Text = "";
            txt_Loading_Place.Text = "";
            txt_Loading_P_C.Text = "";
            txt_Seg_C.Text = "";
            txt_Dep_DT.Text = "";
            txt_Loading_WT.Text = "";
            txt_Loading_Comp.Text = "";

            _tbl_O.Clear();
            grd_List3.DataSource = null;
            grd_List3.DataSource = _tbl_O;
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor;

            if (dtm_Date1.Text != "" && dtm_Date2.Text != "")
            {
                search_Booking_Note();
            }
            else
            {
                //=====
                string sIN_OUT = null;
                sIN_OUT = cbo_IN_OUT.Text.Trim();

                switch (sIN_OUT)
                {
                    case "Inbound":
                        //======
                        dt_1.Clear();
                        grd_List.DataSource = null;
                        grd_List_View.RefreshData();
                        Application.DoEvents();
                        clear_Form_I();
                        clear_Form_O();
                        search_Customs_I("",txt_HBL.Text.Trim().Replace("-", ""), cbo_ETD_ETA_Year.Text.Trim(), "");
                        break;
                    case "Outbound":
                        //=======
                        dt_1.Clear();
                        grd_List.DataSource = null;
                        grd_List_View.RefreshData();
                        Application.DoEvents();
                        clear_Form_I();
                        clear_Form_O();
                        search_Customs_O(txt_HBL.Text.Trim().Replace("-", "").Replace("-", ""), "", "");
                        break;
                }
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void grd_List3_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_List_View3.FocusedRowHandle;
            if (rowHandle >= 0)
            {
                //=====
                txt_Importer.Text = grd_List_View3.GetRowCellValue(rowHandle, "exppnconm").ToString();
                txt_Accept_DT.Text = grd_List_View3.GetRowCellValue(rowHandle, "acptdt").ToString();
                txt_Custom_P_C.Text = grd_List_View3.GetRowCellValue(rowHandle, "csclpckgcnt").ToString();
                txt_Import_No.Text = grd_List_View3.GetRowCellValue(rowHandle, "expdclrno").ToString();
                txt_Load_DT.Text = grd_List_View3.GetRowCellValue(rowHandle, "loaddtytmlm").ToString();
                txt_Custom_WT.Text = grd_List_View3.GetRowCellValue(rowHandle, "csclwght").ToString();
                txt_MRN_No.Text = grd_List_View3.GetRowCellValue(rowHandle, "mrn").ToString();
                txt_Loading_Place.Text = grd_List_View3.GetRowCellValue(rowHandle, "shpmairptportnm").ToString();
                txt_Loading_P_C.Text = grd_List_View3.GetRowCellValue(rowHandle, "shpmpckgcnt").ToString();
                txt_Seg_C.Text = grd_List_View3.GetRowCellValue(rowHandle, "dvdewdrw").ToString();
                txt_Dep_DT.Text = grd_List_View3.GetRowCellValue(rowHandle, "tkofdt").ToString();
                txt_Loading_WT.Text = grd_List_View3.GetRowCellValue(rowHandle, "shpmwght").ToString();
                txt_Loading_Comp.Text = grd_List_View3.GetRowCellValue(rowHandle, "shpmcmplyn").ToString();
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void frmCustoms_Load(object sender, EventArgs e)
        {
            dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
            dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
        }

        private void dtm_Date1_Enter(object sender, EventArgs e)
        {
            cbo_ETD_ETA_Year.Text = "";
            cbo_IN_OUT.Text = "";
            txt_HBL.Text = "";
        }

        private void dtm_Date2_Enter(object sender, EventArgs e)
        {
            cbo_ETD_ETA_Year.Text = "";
            cbo_IN_OUT.Text = "";
            txt_HBL.Text = "";
        }

        private void cbo_ETD_ETA_Year_Enter(object sender, EventArgs e)
        {
            dtm_Date1.Text = "";
            dtm_Date2.Text = "";
        }

        private void cbo_IN_OUT_Enter(object sender, EventArgs e)
        {
            dtm_Date1.Text = "";
            dtm_Date2.Text = "";
        }

        private void txt_HBL_Enter(object sender, EventArgs e)
        {
            dtm_Date1.Text = "";
            dtm_Date2.Text = "";
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void txt_HBL_Leave(object sender, EventArgs e)
        {
            cmd_Search.Focus();
        }

        private void grd_List_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            string sChk_Data = null;

            if (e.Column.FieldName == "STATUS")
            {
                sChk_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "STATUS");

                if (sChk_Data != "")
                {
                    e.Appearance.BackColor = Color.OrangeRed;
                    e.Appearance.ForeColor = Color.White;
                }

                if (sChk_Data == "반출완료")
                {
                    e.Appearance.BackColor = Color.Green;
                    e.Appearance.ForeColor = Color.White;
                }

                if (sChk_Data == "최종반출완료")
                {
                    e.Appearance.BackColor = Color.Blue;
                    e.Appearance.ForeColor = Color.White;
                }

                if (sChk_Data == "OK")
                {
                    e.Appearance.BackColor = Color.DarkGreen;
                    e.Appearance.ForeColor = Color.White;
                }
            }
        }

        private void cmd_Booking_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sb_ref_no = "", sShip_Method = "", sShip_Type = "";

            int rowHandle = grd_List_View.FocusedRowHandle;
            if (rowHandle >= 0)
            {
                //=====
                sb_ref_no = grd_List_View.GetRowCellValue(rowHandle, "B_REF_NO").ToString().Trim();
                sShip_Method = grd_List_View.GetRowCellValue(rowHandle, "ship_method").ToString().Trim();
                sShip_Type = grd_List_View.GetRowCellValue(rowHandle, "ship_type").ToString().Trim();

                if (sShip_Method == "S" && sShip_Type == "O")
                {
                    if (_frmBookingInput_SO == null) _frmBookingInput_SO = new frmBookingInput_SO();
                    if (_frmBookingInput_SO.IsDisposed == true) _frmBookingInput_SO = new frmBookingInput_SO();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput_SO.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            _frmBookingInput_SO = new frmBookingInput_SO();
                            _frmBookingInput_SO.MdiParent = this.MdiParent;
                            _frmBookingInput_SO.txt_B_REF_No.Text = sb_ref_no;
                            _frmBookingInput_SO.Show();
                            _frmBookingInput_SO.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            _frmBookingInput_SO.MdiParent = this.MdiParent;
                            _frmBookingInput_SO.txt_B_REF_No.Text = sb_ref_no;
                            _frmBookingInput_SO.Show();
                            _frmBookingInput_SO.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        //=====
                        frmBookingInput_SO _frm = new frmBookingInput_SO();
                        _frm.MdiParent = this.MdiParent;
                        _frm.txt_B_REF_No.Text = sb_ref_no;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
                    }
                }
                else if (sShip_Method == "A" && sShip_Type == "O")
                {
                    if (_frmBookingInput_AO == null) _frmBookingInput_AO = new frmBookingInput_AO();
                    if (_frmBookingInput_AO.IsDisposed == true) _frmBookingInput_AO = new frmBookingInput_AO();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput_AO.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            _frmBookingInput_AO = new frmBookingInput_AO();
                            _frmBookingInput_AO.MdiParent = this.MdiParent;
                            _frmBookingInput_AO.txt_B_REF_No.Text = sb_ref_no;
                            _frmBookingInput_AO.Show();
                            _frmBookingInput_AO.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            _frmBookingInput_AO.MdiParent = this.MdiParent;
                            _frmBookingInput_AO.txt_B_REF_No.Text = sb_ref_no;
                            _frmBookingInput_AO.Show();
                            _frmBookingInput_AO.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        //=====
                        frmBookingInput_AO _frm = new frmBookingInput_AO();
                        _frm.MdiParent = this.MdiParent;
                        _frm.txt_B_REF_No.Text = sb_ref_no;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
                    }
                }
                else
                {
                    if (_frmBookingInput == null) _frmBookingInput = new frmBookingInput();
                    if (_frmBookingInput.IsDisposed == true) _frmBookingInput = new frmBookingInput();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            _frmBookingInput = new frmBookingInput();
                            _frmBookingInput.MdiParent = this.MdiParent;
                            _frmBookingInput.txt_B_REF_No.Text = sb_ref_no;
                            _frmBookingInput.Show();
                            _frmBookingInput.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            _frmBookingInput.MdiParent = this.MdiParent;
                            _frmBookingInput.txt_B_REF_No.Text = sb_ref_no;
                            _frmBookingInput.Show();
                            _frmBookingInput.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        frmBookingInput frm = new frmBookingInput();
                        frm.MdiParent = this.MdiParent;
                        frm.Show();
                        frm.txt_B_REF_No.Text = sb_ref_no;
                        frm.cmd_Search_Click(null, null);
                    }
                }

            }
        }

    }
}