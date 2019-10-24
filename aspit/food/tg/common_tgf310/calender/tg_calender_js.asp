<%
Response.Charset = "Shift_JIS"
%>
<script type="text/javascript" src="../../../food/tg/common/calender/tg_calender.js?20140722a"></script>
<%
'************************************************************************
'*  カレンダー共通部品・使い方
'*  
'*  １．csIncludeCommonJavascriptHtmlHeader関数呼び出し直後に
'*      このファイルをINCLUDE
'*  ２．cfGetTgCalenderObjでカレンダーオブジェクト取得後初期化
'*      引数：vType
'*              TANAOROSHI_COUNT : 棚卸数カレンダー
'*  ３．カレンダーボタン押下時等に、show系メソッド呼出するように実装
'*  例）
'*    //初回処理
'*    var apTanaCal = cfGetTgCalenderObj(G_CON_TG_TANAOROSHI_COUNT);
'*    apTanaCal.strCalenderId  = "idTanaoroshiCount"; // 省略可
'*    apTanaCal.intFcMode      = $("#idSelect_Common_Mode").val();
'*    apTanaCal.intTenpoKbn    = $("#idSelect_Common_TenpoKubun").val();
'*    apTanaCal.strKitenDay    = $("#idSelect_Common_KitenDay").val();
'*    apTanaCal.strKigyoId     = "idKigyoSelector";
'*    apTanaCal.strTenpoId     = "idTenpoSelector";
'*    apTanaCal.strNameFrom    = "前回棚卸日";
'*    apTanaCal.strIdFromY     = "idFromYear";
'*    apTanaCal.strIdFromM     = "idFromMonth";
'*    apTanaCal.strIdFromD     = "idFromDay";
'*    apTanaCal.intMinYearFrom = 1900
'*    apTanaCal.intMaxYearFrom = 2900
'*    apTanaCal.callbackFrom   = afGetYoubi_F;
'*    apTanaCal.strNameTo      = "今回棚卸日";
'*    apTanaCal.strIdToY       = "idToYear";
'*    apTanaCal.strIdToM       = "idToMonth";
'*    apTanaCal.strIdToD       = "idToDay";
'*    apTanaCal.intMinYearTo   = 1900;
'*    apTanaCal.intMaxYearTo   = 2900;
'*    apTanaCal.callbackTo     = afGetYoubi_T;
'*    
'*    //虫眼鏡ボタン押下時(From→To)
'*    apTanaCal.show();
'*    
'*    //カレンダーボタン押下時(From)
'*    apTanaCal.showFrom();
'*    
'*    //カレンダーボタン押下時(To)
'*    apTanaCal.showTo();
'************************************************************************
%>
