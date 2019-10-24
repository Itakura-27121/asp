<%
Response.Charset = "Shift_JIS"
%>
<script type="text/javascript" src="../../../food/tc/common/calender/tc_calender.js?20160225a"></script>
<%
'************************************************************************
'*  カレンダー共通部品・使い方
'*  
'*  １．csIncludeCommonJavaScriptHtml関数呼び出し直後に
'*      このファイルをINCLUDE
'*  ２．cfGetTcCalenderObjでカレンダーオブジェクト取得後初期化
'*      引数：vType
'*              G_CON_TC_SEISAN_PLANED_ACTUAL : 生産計画・実績カレンダー
'*  ３．カレンダーボタン押下時等に、show系メソッド呼出するように実装
'*  例）
'*    //初回処理
'*    var apTcCal = cfGetTcCalenderObj(G_CON_TC_SEISAN_PLANED_ACTUAL);
'*    apTcCal.strCalenderId   = "idSeisanPlanedActual"; // 省略可
'*    apTcCal.intFcMode       = $("#idSelect_Common_Mode").val();
'*    apTcCal.intTenpoKbn     = $("#idSelect_Common_TenpoKubun").val();
'*    apTcCal.strKitenDay     = $("#idSelect_Common_KitenDay").val();
'*    apTcCal.strKigyoId      = "idKigyoSelector";
'*    apTcCal.strTenpoId      = "idTenpoSelector";
'*    apTcCal.strNameFrom     = "反映元とする金額を選択してください。";
'*    apTcCal.strIdFromY      = "idFromYear";
'*    apTcCal.strIdFromM      = "idFromMonth";
'*    apTcCal.strIdFromD      = "idFromDay";
'*    apTcCal.intMinYearFrom  = 1900;
'*    apTcCal.intMinMonthFrom = 1;
'*    apTcCal.intMaxYearFrom  = 2900;
'*    apTcCal.intMaxMonthFrom = 12;
'*    apTcCal.callbackFrom1   = asReflectPlannedValue;
'*    apTcCal.callbackFrom2   = asReflectActualValue;
'*    
'*    //カレンダーボタン押下時(From)
'*    apTcCal.showFrom();
'************************************************************************
%>
