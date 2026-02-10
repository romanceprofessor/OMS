using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using DevExpress.XtraEditors;
using System.IO;
using System.Net.Mime;
using System.Net.Mail;
using System.Net;
namespace OMS.CommonA
{
    class Mail2
    {
        public static string Mail_Send_Form(string sArg_ID,          string sArg_PW,       string sArg_Sub,
                                            string sArg_Receiver,    string sArg_CC,       string sArg_Content1,
                                            string sArg_Content2,    string sArg_Content3,
                                            string sArg_POL_POD,     string sArg_LINE,     string sArg_VESSEL_NAME, string sArg_SIZE_QTY,
                                            string sArg_DOC_TIME,    string sArg_ETD,      string sArg_ETA,
                                            string sArg_CARGO_TIME,  string sArg_BOOKING_NUMBER,
                                            string sArg_DATE,        string sArg_PLACE,    string sArg_UP_PLACE,    string sArg_DOWN_PLACE)
        {

            MailMessage mail = new MailMessage();

            mail.From = new MailAddress(sArg_ID, "FORMAN_SYSTEM", System.Text.Encoding.UTF8);
            mail.To.Add(sArg_Receiver);

            //=====
            if (sArg_CC != "")
                mail.CC.Add(sArg_CC);

            mail.Subject = sArg_Sub;
            mail.IsBodyHtml = true;
            mail.Body = "<font size=2 face=Tahoma>" +
                    sArg_Content1 +
            "<p>" + sArg_Content2 +
            "<p>" + sArg_Content3 +
            "</font>" +
          "<table border=0 cellspacing=0 cellpadding=0 width=747 style='width:560.0pt;margin-left:-1.5pt;border-collapse:collapse'>" +
          "<tr style='height:24.95pt'>" +
            "<td width=187 nowrap colspan=2 style='width:140.0pt;border-top:windowtext 1.5pt;border-left:windowtext 1.5pt;border-bottom:windowtext 1.0pt;border-right:black 1.0pt;border-style:solid;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>" +
            "POL - POD" +
            "</span>" +
            "</p>" +
            "</td>" +
          "<td width=187 nowrap style='width:140.0pt;border-top:solid windowtext 1.5pt;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>"
                    + sArg_POL_POD +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=187 nowrap colspan=2 style='width:140.0pt;border-top:solid windowtext 1.5pt;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>" +
            "LINE" +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=187 nowrap colspan=2 style='width:140.0pt;border-top:solid windowtext 1.5pt;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'><span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>"
                    + sArg_LINE +
            "</span>" +
            "</p>" +
            "</td>" +
            "</tr>" +
            "<tr style='height:24.95pt'>" +
            "<td width=187 nowrap colspan=2 style='width:140.0pt;border-top:none;border-left:solid windowtext 1.5pt;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>" +
            "VESSEL NAME" +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=187 style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>"
                    + sArg_VESSEL_NAME +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=187 nowrap colspan=2 style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>" +
            "SIZE/QTY" +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=187 nowrap colspan=2 style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'><span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>"
                    + sArg_SIZE_QTY +
            "</span>" +
            "</p>" +
            "</td>" +
            "</tr>" +
            "<tr style='height:24.95pt'>" +
            "<td width=106 nowrap rowspan=2 style='width:79.35pt;border-top:none;border-left:solid windowtext 1.5pt;border-bottom:solid black 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>" +
            "CLS TIME" +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=81 nowrap style='width:60.65pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>" +
            "DOC" +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=187 nowrap style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>"
                    + sArg_DOC_TIME +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=72 nowrap rowspan=2 style='width:53.8pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>" +
            "ETD" +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=115 nowrap rowspan=2 style='width:86.2pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>"
                    + sArg_ETD +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=55 nowrap rowspan=2 style='width:40.95pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>" +
            "ETA" +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=132 nowrap rowspan=2 style='width:99.05pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>"
                    + sArg_ETA +
            "</span>" +
            "</p>" +
            "</td>" +
            "</tr>" +
            "<tr style='height:24.95pt'>" +
            "<td width=81 nowrap style='width:60.65pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana',sans-serif'>" +
            "CARGO" +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=187 nowrap style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>"
                    + sArg_CARGO_TIME +
            "</span>" +
            "</p>" +
            "</td>" +
            "</tr>" +
            "<tr style='height:24.95pt'>" +
            "<td width=187 nowrap colspan=2 style='width:140.0pt;border-top:none;border-left:solid windowtext 1.5pt;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>" +
            "BOOKING NO." +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=560 colspan=5 style='width:420.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'> " +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>"
                    + sArg_BOOKING_NUMBER +
            "</span>" +
            "</p>" +
            "</td>" +
            "</tr>" +
            "<tr style='height:24.95pt'>" +
            "<td width=106 nowrap rowspan=2 style='width:79.35pt;border-top:none;border-left:solid windowtext 1.5pt;border-bottom:solid black 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'> " +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>" +
            "DOOR" +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=81 nowrap style='width:60.65pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'> " +
            "<p align=center style='text-align:center'>" +
            "<span lang=KO style='font-size:10.0pt;font-family:'맑은 고딕'>" +
            "일시" +
            "</span>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>" +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=187 nowrap style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>"
                   + sArg_DATE +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=72 nowrap style='width:53.8pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'> " +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<span lang=KO style='font-size:10.0pt;font-family:'맑은 고딕'>" +
            "장소" +
            "</span>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'> "+
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=302 colspan=3 style='width:226.2pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<span lang=KO style='font-size:10.0pt;font-family:'맑은 고딕'>"
            + sArg_PLACE +
            "</span>" +
            "</p>" +
            "</td>" +
            "</tr>" +
            "<tr style='height:24.95pt'>" +
            "<td width=81 nowrap style='width:60.65pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<span lang=KO style='font-size:10.0pt;font-family:맑은 고딕'>" +
            "상차지" +
            "</span>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>" +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=187 style='width:140.0pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.0pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<span lang=KO style='font-size:10.0pt;font-family:'맑은 고딕'>" +
　          "</span>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'>"
                    + sArg_UP_PLACE +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=72 nowrap style='width:53.8pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;background:#C4D79B;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'> " +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<span lang=KO style='font-size:10.0pt;font-family:'맑은 고딕'>" +
            "하차지" +
            "</span>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif'> " +
            "</span>" +
            "</p>" +
            "</td>" +
            "<td width=302 colspan=3 style='width:226.2pt;border-top:none;border-left:none;border-bottom:solid windowtext 1.0pt;border-right:solid black 1.5pt;padding:0cm 4.95pt 0cm 4.95pt;height:24.95pt'>" +
            "<p class=MsoNormal align=center style='text-align:center'>" +
            "<span style='font-size:10.0pt;font-family:'Verdana','sans-serif''>"
                    + sArg_DOWN_PLACE +
            "</span> </p> </td> </tr> </table>" +
            "<font size=2 face=Tahoma>" +
            "<p>" +
            "<br>FORMAN SHIPPING CO.,LTD." +
            "<br>Room 1201, SEOULFOREST-IT VALLEY, 77, SEONGSUIL-RO," +
            "<br>SEONGDONG-GU, SEOUL 133-822 KOREA" +
            "<br>TEL : 82-2-775-9550, FAX : 82-2-775-6966" +
            "<br>Website: www.iforman.co.kr" +
            "<br>===============================================" +
            "</font>";


            mail.BodyEncoding = System.Text.Encoding.UTF8;
            mail.SubjectEncoding = System.Text.Encoding.UTF8;

            SmtpClient SmtpServer = new SmtpClient("mail.iforman.co.kr", 587);
            SmtpServer.DeliveryMethod = SmtpDeliveryMethod.Network;
            SmtpServer.Credentials = new System.Net.NetworkCredential("doyk@iforman.co.kr", sArg_PW);

            try
            {
                //=====
                SmtpServer.Send(mail);
                return "OK";
            }
            catch (SmtpException)
            {
                //=====
                //string temp = string.Format("Error : {0}", e.StatusCode);
                string FAIL = string.Format("{0}", mail.To);
                return FAIL;
            }
            finally
            {
                mail.Dispose();
            }

        }

    }
}
