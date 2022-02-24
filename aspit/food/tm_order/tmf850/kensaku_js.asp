<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 在庫基本マスタ更新画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'*  　　　　    : Rev 16.03.01 No.15_068 配送部門の振替伝票制御 by 江崎
'*  　　　　    : Rev 16.05.09 No.16_009 棚卸入力検索条件(半製品）追加 by 江崎
'*  　　　　    : Rev 16.05.30 No.16_007 ホンダ開発(病院給食) 備考追加 by 佐藤
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'*              : Rev 22.2.22 No.240  棚卸入力における半製品の評価単価自動更新（s-1100） by 川上
'************************************************************************


Sub asCreateJavascriptHtml_Zaiko()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Zaiko() 
'*  機能概要    : 在庫基本マスタ更新画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>

<%
'******
'*----- 画面ロード時の初期処理
'******
%>
$(function(){
    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
    
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $(document).on("click", "img.img_button", function() {
        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);
        <%'メッセージDivを非表示'%>
        $("div.messageBlock").hide();
        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF010)) {
                asInitialize(true);
            }
            break;
        case "imgCmdUpdate":    <%'『更新(登録)』（コマンド） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Insert()) {
                break;
            }
            <%'更新前差分MSG表示 '%>
            asCheck_Mzaiko();

            if (!confirm(MSG_COMF003)) {
                break;
            }
            <%'更新実行 '%>
            asUpdate_Mzaiko();
            break;
        case "imgCmdDisplay":       <%' 『再表示』（ボタン） '%>
            <%'再表示 '%>
            location.reload();
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });

    <%'コード・指定方法 '%>
    $("#idTankaCalcDetailMethodOff input[name=intTankaCalcDetailMethod]").click(asChangeTankaCalcDetailMethodOff);
    $("#idTankaCalcDetailMethodOn input[name=intTankaCalcDetailMethod]").click(asChangeTankaCalcDetailMethodOn);
    $("#idTanaorosiSyokuzaiMethod input[name=intTanaorosiSyokuzaiMethod]").click(asChangeTanaorosiSyokuzaiMethod);
    $("#idTanaorosiDispKubunMethod input[name=intTanaorosiDispKubunMethod]").click(asChangeTanaorosiDispKubunMethod);
    $("#idTanaorosiUseUnitMethod input[name=chkTanaorosiUseUnit_1]").click(asChangeTanaorosiUseUnitMethod);
    $("#idTanaorosiUseUnitMethod11 input[name=chkTanaorosiUseUnit_11]").click(asChangeTanaorosiUseUnitMethod11);
    $("#idTanaorosiImplementKubunMethod input[name=intTanaorosiImplementKubunMethod]").click(asChangeTanaorosiImplementKubunMethod);
    //asChangeCommonTanaoroshiRadioでの制御
    $("#idTanaorosiCalUseKubunMethod input[name=intTanaorosiCalUseKubunMethod]").click(asChangeCommonTanaoroshiRadio);
    $("#idTanaorosiEndMonthKubunMethod input[name=intTanaorosiEndMonthKubunMethod]").click(asChangeCommonTanaoroshiRadio);
    $("#idTanaorosiEndMonthOnlyMethod input[name=chkTanaorosiOnlyEndMonth]").click(asChangeCommonTanaoroshiRadio);
    $("#idTanaorosiWeekKubunMethod input[name=intTanaorosiWeekKubunMethod]").click(asChangeCommonTanaoroshiRadio);

    <%'表示初期化処理 '%>
    asInitialize(false);
})

<%
'******
'*----- 検索画面のJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    
    <%'表示制御 '%>
    asChangeTankaCalcDetailMethodOff();
    asChangeTankaCalcDetailMethodOn();
    asChangeTanaorosiSyokuzaiMethod();
    asChangeTanaorosiYobiMethod();
    asChangeTanaorosiDispKubunMethod();
    asChangeTanaorosiUseUnitMethod();
    asChangeTanaorosiUseUnitMethod11();
    asChangeTanaorosiImplementKubunMethod();
    asChangeCommonTanaoroshiRadio();
    asToggleDivKensaku(true);
    
    <%'ボタン制御 '%>
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdDisplay]").hide();
        $("img[name=imgCmdUpdate]").show();
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}


<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
}


<%
'******
'*----- 新規登録レイヤのJavascript関数
'******
%>


<%
'************************************************************************
'*  JS関数名    : afValidateInput_Insert
'*  機能概要    : 入力検索条件を検証する(新規登録レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
function afValidateInput_Insert() {

    <%'在庫締済み年月：必須チェック'%>
    var xZaikoSimeYearNm = $("#idZaikoSimeYearNm option:selected").text();
    var xZaikoSimeMonthNm = $("#idZaikoSimeMonthNm option:selected").text();
    var xSimeYearNm = "<% cwStr(apstrShimeYear) %>";
    var xSimeMonthNm = "<% cwStr(apstrShimeMonth) %>";
    var xShimeYmJudge = "<% cwStr(apintShimeYmJudge) %>";
    if (xShimeYmJudge == 0){
        if (xZaikoSimeYearNm.length < 4) {
            alert(cfReplaceMessage("在庫締済み年月を選択してください"));
            $("#idZaikoSimeYearNm").focus();
            return false; 
        }
        if (xZaikoSimeMonthNm.length < 1) {
            alert(cfReplaceMessage("在庫締済み年月を選択してください"));
            $("#idZaikoSimeMonthNm").focus();
            return false; 
        }
    }

    <%'棚卸曜日指定：必須チェック'%>
    var xTanaorosiYobiShiteiMethod1 = $("#idTanaorosiYobiShiteiMethod input[name=chkTanaorosiYoubi_1]:checked").val();
    var xTanaorosiYobiShiteiMethod2 = $("#idTanaorosiYobiShiteiMethod input[name=chkTanaorosiYoubi_2]:checked").val();
    var xTanaorosiYobiShiteiMethod3 = $("#idTanaorosiYobiShiteiMethod input[name=chkTanaorosiYoubi_3]:checked").val();
    var xTanaorosiYobiShiteiMethod4 = $("#idTanaorosiYobiShiteiMethod input[name=chkTanaorosiYoubi_4]:checked").val();
    var xTanaorosiYobiShiteiMethod5 = $("#idTanaorosiYobiShiteiMethod input[name=chkTanaorosiYoubi_5]:checked").val();
    var xTanaorosiYobiShiteiMethod6 = $("#idTanaorosiYobiShiteiMethod input[name=chkTanaorosiYoubi_6]:checked").val();
    var xTanaorosiYobiShiteiMethod7 = $("#idTanaorosiYobiShiteiMethod input[name=chkTanaorosiYoubi_7]:checked").val();
    var xTanaorosiWeekKubunMethod   = $("#idTanaorosiWeekKubunMethod input[name=intTanaorosiWeekKubunMethod]:checked").val();
    switch (xTanaorosiWeekKubunMethod) {
    case "<% cwStr(P_CON_TANAOROSI_WEEK_NOTSHITEI_VALUE) %>":
        break;
    case "<% cwStr(P_CON_TANAOROSI_WEEK_KOTEI_VALUE) %>":
        if (xTanaorosiYobiShiteiMethod1 == "1"){return true; break;}
        if (xTanaorosiYobiShiteiMethod2 == "1"){return true; break;}
        if (xTanaorosiYobiShiteiMethod3 == "1"){return true; break;}
        if (xTanaorosiYobiShiteiMethod4 == "1"){return true; break;}
        if (xTanaorosiYobiShiteiMethod5 == "1"){return true; break;}
        if (xTanaorosiYobiShiteiMethod6 == "1"){return true; break;}
        if (xTanaorosiYobiShiteiMethod7 == "1"){return true; break;}
        alert(cfReplaceMessage("棚卸曜日指定を１つ以上選択してください"));
        return false;
        break;
    case "<% cwStr(P_CON_TANAOROSI_WEEK_NINI_VALUE) %>":
        if (xTanaorosiYobiShiteiMethod1 == "1"){return true; break;}
        if (xTanaorosiYobiShiteiMethod2 == "1"){return true; break;}
        if (xTanaorosiYobiShiteiMethod3 == "1"){return true; break;}
        if (xTanaorosiYobiShiteiMethod4 == "1"){return true; break;}
        if (xTanaorosiYobiShiteiMethod5 == "1"){return true; break;}
        if (xTanaorosiYobiShiteiMethod6 == "1"){return true; break;}
        if (xTanaorosiYobiShiteiMethod7 == "1"){return true; break;}
        alert(cfReplaceMessage("棚卸曜日指定を１つ以上選択してください"));
        return false;
        break;
    }

    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asCheck_Mzaiko
'*  機能概要    : 棚卸実施区分・棚卸使用単位変更時、警告処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
function asCheck_Mzaiko() {

    var TanaorosiImplementKubunMethodPast = "<% cwStr(apintTanaorosiImplementKubunMethod) %>";
    var TanaorosiImplementKubunMethodNow = $("input[name=intTanaorosiImplementKubunMethod]:checked").val();
    var xSimeYearNm = "<% cwStr(apstrShimeYear) %>";
    if (xSimeYearNm != "") {
    
    if (TanaorosiImplementKubunMethodPast != TanaorosiImplementKubunMethodNow){
        alert("[棚卸実施区分]・[棚卸使用単位]の変更により、実績データの整合性がとれなくなる場合があります");
        return false;
    }
    var TanaorosiUseUnit_1Past = "<% cwStr(apintChkTanaorosiUseUnit_1) %>";
    var TanaorosiUseUnit_1Now = $("input[name=chkTanaorosiUseUnit_1]:checked").val();
    if (TanaorosiUseUnit_1Now != 1){
        TanaorosiUseUnit_1Now = 0;
    }
    if (TanaorosiUseUnit_1Past != TanaorosiUseUnit_1Now){
        alert("[棚卸実施区分]・[棚卸使用単位]の変更により、実績データの整合性がとれなくなる場合があります");
        return false;
    }
    var TanaorosiUseUnit_2Past = "<% cwStr(apintChkTanaorosiUseUnit_2) %>";
    var TanaorosiUseUnit_2Now = $("input[name=chkTanaorosiUseUnit_2]:checked").val();
    if (TanaorosiUseUnit_2Now != 1){
        TanaorosiUseUnit_2Now = 0;
    }
    if (TanaorosiUseUnit_2Past != TanaorosiUseUnit_2Now){
        alert("[棚卸実施区分]・[棚卸使用単位]の変更により、実績データの整合性がとれなくなる場合があります");
        return false;
    }
    var TanaorosiUseUnit_3Past = "<% cwStr(apintChkTanaorosiUseUnit_3) %>";
    var TanaorosiUseUnit_3Now = $("input[name=chkTanaorosiUseUnit_3]:checked").val();
    if (TanaorosiUseUnit_3Now != 1){
        TanaorosiUseUnit_3Now = 0;
    }
    if (TanaorosiUseUnit_3Past != TanaorosiUseUnit_3Now){
        alert("[棚卸実施区分]・[棚卸使用単位]の変更により、実績データの整合性がとれなくなる場合があります");
        return false;
    }
    var TanaorosiUseUnit_4Past = "<% cwStr(apintChkTanaorosiUseUnit_4) %>";
    var TanaorosiUseUnit_4Now = $("input[name=chkTanaorosiUseUnit_4]:checked").val();
    if (TanaorosiUseUnit_4Now != 1){
        TanaorosiUseUnit_4Now = 0;
    }
    if (TanaorosiUseUnit_4Past != TanaorosiUseUnit_4Now){
        alert("[棚卸実施区分]・[棚卸使用単位]の変更により、実績データの整合性がとれなくなる場合があります");
        return false;
    }

    }
}


<%'
'************************************************************************
'*  JS関数名    : asUpdate_Mzaiko
'*  機能概要    : 在庫基本マスタ登録(更新)処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'*  　　　　    : Rev 16.03.01 No.15_068 配送部門の振替伝票制御 by 江崎
'*  　　　　    : Rev 16.05.09 No.16_009 棚卸入力検索条件(半製品）追加 by 江崎
'*  　　　　    : Rev 16.05.30 No.16_007 ホンダ開発(病院給食) 備考追加 by 佐藤
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'************************************************************************
%>
function asUpdate_Mzaiko() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");

    var xintBikoMethod

    <%If apintBikoJudge = G_CON_BIKO_DISP_VALUE Then%>
        xintBikoMethod = $("input[name=intBikoDispMethod]:checked").val()
    <%Else%>
        xintBikoMethod = $("#intBikoDispMethod").val()
    <%End If%>
    
	var xDataMap = {
	    strLogName      	                       : "<% cwStr(apstrLogName) %>"
	   , strShimeYear		                       : "<% cwStr(apstrShimeYear) %>"
	   , strShimeMonth		                       : "<% cwStr(apstrShimeMonth) %>"
	   , strShimeYearSel	                       : $("#idZaikoSimeYearNm option:selected").text()
	   , strShimeMonthSel	                       : $("#idZaikoSimeMonthNm option:selected").text()
	   , intchkTargetTankaAraigae		           : $("input[name=chkTargetTankaAraigae]:checked").val()
	   , intTanaorosiSyokuzaiMethod		           : $("input[name=intTanaorosiSyokuzaiMethod]:checked").val()
	   , intKeihiKamokuMethod   		           : $("input[name=intKeihiKamokuMethod]:checked").val()
	   , intTankaCalcUnitMethod   		           : $("input[name=intTankaCalcUnitMethod]:checked").val()
	   , intTankaCalcKubunMethod   		           : $("input[name=intTankaCalcKubunMethod]:checked").val()
	   , intTankaCalcKubunHanSeihinMethod   	   : $("input[name=intTankaCalcKubunHanSeihinMethod]:checked").val()
	   , intTankaCalcDetailMethod   	           : $("input[name=intTankaCalcDetailMethod]:checked").val()
	   , intTankaCalcDetailMethodMonth	           : $("#intTankaCalcDetailMonthNm option:selected").text()
	   , intTanaorosiImplementUnitMethod           : $("input[name=intTanaorosiImplementUnitMethod]:checked").val()
	   , intTanaorosiImplementKubunMethod          : $("input[name=intTanaorosiImplementKubunMethod]:checked").val()
	   , intTanaorosiCalUseKubunMethod             : $("input[name=intTanaorosiCalUseKubunMethod]:checked").val()
	   , intTanaorosiEndMonthKubunMethod           : $("input[name=intTanaorosiEndMonthKubunMethod]:checked").val()
	   , intchkTanaorosiOnlyEndMonth               : $("input[name=chkTanaorosiOnlyEndMonth]:checked").val()
	   , intTanaorosiWeekKubunMethod               : $("input[name=intTanaorosiWeekKubunMethod]:checked").val()
	   , intChkTanaorosiYoubi_1                    : $("input[name=chkTanaorosiYoubi_1]:checked").val()
	   , intChkTanaorosiYoubi_2                    : $("input[name=chkTanaorosiYoubi_2]:checked").val()
	   , intChkTanaorosiYoubi_3                    : $("input[name=chkTanaorosiYoubi_3]:checked").val()
	   , intChkTanaorosiYoubi_4                    : $("input[name=chkTanaorosiYoubi_4]:checked").val()
	   , intChkTanaorosiYoubi_5                    : $("input[name=chkTanaorosiYoubi_5]:checked").val()
	   , intChkTanaorosiYoubi_6                    : $("input[name=chkTanaorosiYoubi_6]:checked").val()
	   , intChkTanaorosiYoubi_7                    : $("input[name=chkTanaorosiYoubi_7]:checked").val()
	   , intTanaorosiDispKubunMethod               : $("input[name=intTanaorosiDispKubunMethod]:checked").val()
	   , intTanaorosiDispRecentKubunMethod         : $("input[name=intTanaorosiDispRecentKubunMethod]:checked").val()
	   , intChkTanaorosiUseUnit_1                  : $("input[name=chkTanaorosiUseUnit_1]:checked").val()
	   , intChkTanaorosiUseUnit_11                 : $("input[name=chkTanaorosiUseUnit_11]:checked").val()
	   , intChkTanaorosiUseUnit_2                  : $("input[name=chkTanaorosiUseUnit_2]:checked").val()
	   , intChkTanaorosiUseUnit_3                  : $("input[name=chkTanaorosiUseUnit_3]:checked").val()
	   , intChkTanaorosiUseUnit_4                  : $("input[name=chkTanaorosiUseUnit_4]:checked").val()
	   , intChkJissekiDispKubun_1                  : $("input[name=chkJissekiDispKubun_1]:checked").val()
	   , intChkJissekiDispKubun_2                  : $("input[name=chkJissekiDispKubun_2]:checked").val()
	   , intChkJissekiDispKubun_3                  : $("input[name=chkJissekiDispKubun_3]:checked").val()
	   , intChkJissekiDispKubun_4                  : $("input[name=chkJissekiDispKubun_4]:checked").val()
	   , intTanaorosiRequiredSyokuzaiMethod        : $("input[name=intTanaorosiRequiredSyokuzaiMethod]:checked").val()
	   , intTanaorosiNumValidChkMethod             : $("input[name=intTanaorosiNumValidChkMethod]:checked").val()
	   , intHaisoAutoFurikaeMethod                 : $("input[name=intHaisoAutoFurikaeMethod]:checked").val()
	   , intHaisoFurikaeTenpoControlMethod         : $("input[name=intHaisoFurikaeTenpoControlMethod]:checked").val()
	   , intHaisoFurikaeShokuzaiControlMethod      : $("input[name=intHaisoFurikaeShokuzaiControlMethod]:checked").val()
	   , intTenpoHanseihinControl                  : $("input[name=intTenpoHanseihinControl]:checked").val()
	   , intBikoMethod                             : xintBikoMethod
       , intTanaorosiEndMonthFutureDayPermissionMethod : $("input[name=chkTanaorosiEndMonthFutureDayPermission]:checked").val()
	}
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asUpdate_Mzaiko");
    asConsoleLog("Ajax実行");
    csAspitAjax({
        name       : "asUpdate_Mzaiko"
        ,url        : "../tmf850/kensakuAjax_update.asp"
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,data       : xDataMap
        ,success    : function(text, textStatus) { // 正常系処理
            asConsoleLog(text, "asUpdate_Mzaiko");
            try {
                var xResult = $.parseJSON(text);
                <%'レイヤ内Divをクリア'%>
                $("#divKensaku").hide();
                <%'結果メッセージ表示'%>
                asShowMessage(xResult.strResultMessage);
            } catch (e) {
                asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai_Insert").html(text);
                <%End If%>
                asConsoleLog(e, "asUpdate_Mzaiko");
            }
        }
        ,error      : function(xhr, textStatus, errorThrown) { // 通信タイムアウト時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write MSG_ERR057 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(xhr);
            <%End If%>
        }
        ,complete   : function(xhr, textStatus) { // 共通後処理
            <%'コマンドボタンの表示制御 '%>
            $("img[name=imgCmdDisplay]").show();
            $("img[name=imgCmdUpdate]").hide();
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}


<%'
'************************************************************************
'*  JS関数名    : asChangeTankaCalcDetailMethodOff
'*  機能概要    : 単価計算詳細(引継期間)による
'*              : セレクトボックスの活性、非活性の切替え
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
function asChangeTankaCalcDetailMethodOff() {
    var xTankaCalcDetailMethodOff = $("#idTankaCalcDetailMethodOff input[name=intTankaCalcDetailMethod]:checked").val();
    switch (xTankaCalcDetailMethodOff) {
    case "<% cwStr(G_CON_TANKA_NOSET_VALUE) %>":
        $("#idTankaCalcDetailMonthNm :input[name=intTankaCalcDetailMonthNm]").prop("disabled", true);
        break;
    }
}


<%'
'************************************************************************
'*  JS関数名    : asChangeTankaCalcDetailMethodOn
'*  機能概要    : 単価計算詳細(引継期間)による
'*              : セレクトボックスの活性、非活性の切替え
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
function asChangeTankaCalcDetailMethodOn() {
    var xTankaCalcDetailMethodOn = $("#idTankaCalcDetailMethodOn input[name=intTankaCalcDetailMethod]:checked").val();
    switch (xTankaCalcDetailMethodOn) {
    case "<% cwStr(G_CON_TANKA_PASTMONTH_VALUE) %>":
        $("#idTankaCalcDetailMonthNm :input[name=intTankaCalcDetailMonthNm]").prop("disabled", false);
        break;
    }
}


<%'
'************************************************************************
'*  JS関数名    : asReCalc
'*  機能概要    : 単価計算詳細(引継期間)月再計算処理
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
function asReCalc() {
    var xTankaCalcDetailMonthNm = $("#idTankaCalcDetailMonthNm select[name=intTankaCalcDetailMonthNm]").val();
    xTankaCalcDetailMonthNm = parseInt(xTankaCalcDetailMonthNm) + 1;
    $("#intTankaCalcDetailReMonth").text(xTankaCalcDetailMonthNm);
}


<%'
'************************************************************************
'*  JS関数名    : asChangeTanaorosiSyokuzaiMethod
'*  機能概要    : 棚卸未入力食材の管理方法による
'*              : 棚卸実施単位の活性、非活性の切替え
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
function asChangeTanaorosiSyokuzaiMethod() {
    var xTanaorosiSyokuzaiMethod = $("#idTanaorosiSyokuzaiMethod input[name=intTanaorosiSyokuzaiMethod]:checked").val();
    switch (xTanaorosiSyokuzaiMethod) {
    case "<% cwStr(G_CON_TANAOROSI_ZERO_VALUE) %>":
        $("#idTanaorosiImplementUnitMethod :input[name=intTanaorosiImplementUnitMethod]").prop('disabled', false);
        $("#idTanaorosiImplementUnitMethod").css('color', 'black');
        break;
    case "<% cwStr(G_CON_TANAOROSI_THEORY_VALUE) %>":
        $("#idTanaorosiImplementUnitMethod :input[name=intTanaorosiImplementUnitMethod]").prop('disabled', true);
        $("#idTanaorosiImplementUnitMethod :input[name=intTanaorosiImplementUnitMethod]:first").prop('checked', true);
        $("#idTanaorosiImplementUnitMethod").css('color', 'gray');
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeCommonTanaoroshiRadio
'*  機能概要    : [棚卸カレンダー区分][月末棚卸区分][週棚卸区分]による表示制御
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'************************************************************************
%>
function asChangeCommonTanaoroshiRadio() {
    //[棚卸カレンダー使用区分]による状態処理
    asChangeTanaorosiCalUseKubunMethod();
    //[月末棚卸区分]による状態処理
    asChangeTanaorosiEndMonthKubunMethod();
    //[週棚卸区分]による状態処理
    asChangeTanaorosiYobiMethod();
}


<%'
'************************************************************************
'*  JS関数名    : asChangeTanaorosiCalUseKubunMethod
'*  機能概要    : 棚卸カレンダー使用区分による週棚卸区分の活性、非活性の切替え
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'************************************************************************
%>
function asChangeTanaorosiCalUseKubunMethod() {
    var xTanaorosiEndMonthKubunMethod = $("#idTanaorosiEndMonthKubunMethod input[name=intTanaorosiEndMonthKubunMethod]:checked").val();
    var xTanaorosiCalUseKubunMethod = $("#idTanaorosiCalUseKubunMethod input[name=intTanaorosiCalUseKubunMethod]:checked").val();
    var xTanaorosiEndMonthOnlyMethod = $("#idTanaorosiEndMonthOnlyMethod input[name=chkTanaorosiOnlyEndMonth]:checked").val();
    switch (xTanaorosiCalUseKubunMethod) {
        //--棚卸カレンダー使用しない場合の表示制御--
        case "<% cwStr(P_CON_TANAOROSI_CALENDAR_NOTUSE_VALUE) %>":
            $("#idTanaorosiWeekKubunMethod :input[name=intTanaorosiWeekKubunMethod]").prop('disabled', false);
            $("#idTanaorosiWeekKubunMethod").css('color', 'black');
            $("#idTanaorosiEndMonthOnlyMethod").show();
            $("#idTanaorosiEndMonthOnlyMethod").css('color', 'black');
            $("#idTanaorosiEndMonthOnlyMethod :input[name=chkTanaorosiOnlyEndMonth]").prop('disabled', false);
            $("#idTanaorosiEndMonthFutureDayPermissionMethod").show();
            $("#idTanaorosiEndMonthFutureDayPermissionMethod").css('color', 'black');
            $("#idTanaorosiEndMonthFutureDayPermissionMethod :input[name=chkTanaorosiEndMonthFutureDayPermission]").prop('disabled', false);
            break;

            //棚卸カレンダー使用する(企業単位・店舗単位)場合の表示制御
        case "<% cwStr(P_CON_TANAOROSI_CALENDAR_KIGYOUSE_VALUE) %>":
        case "<% cwStr(P_CON_TANAOROSI_CALENDAR_TENPOUSE_VALUE) %>":
            $("#idTanaorosiEndMonthOnlyMethod").hide();
            $("#idTanaorosiEndMonthFutureDayPermissionMethod").hide();
            $("#idTanaorosiWeekKubunMethod").css('color', 'gray');
            $("#idTanaorosiWeekKubunMethod :input[name=intTanaorosiWeekKubunMethod]").prop('disabled', true);
            $("#idTanaorosiWeekKubunMethod :input[name=intTanaorosiWeekKubunMethod]:first").prop('checked', true);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_1]").prop('disabled', true);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_2]").prop('disabled', true);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_3]").prop('disabled', true);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_4]").prop('disabled', true);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_5]").prop('disabled', true);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_6]").prop('disabled', true);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_7]").prop('disabled', true);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_1]").prop('checked', false);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_2]").prop('checked', false);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_3]").prop('checked', false);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_4]").prop('checked', false);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_5]").prop('checked', false);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_6]").prop('checked', false);
            $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_7]").prop('checked', false);
            $("#idTanaorosiYobiShiteiMethod").css('color', 'gray');
            break;
    }
}


<%'
'************************************************************************
'*  JS関数名    : asChangeTanaorosiEndMonthKubunMethod
'*  機能概要    : 月末棚卸区分による[月末のみ実施][当月末のみ未来日入力許可] の活性、非活性切替え
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'************************************************************************
%>
function asChangeTanaorosiEndMonthKubunMethod() {
    var xTanaorosiYobiMethod = $("#idTanaorosiWeekKubunMethod input[name=intTanaorosiWeekKubunMethod]:checked").val();
    var xTanaorosiCalUseKubunMethod = $("#idTanaorosiCalUseKubunMethod input[name=intTanaorosiCalUseKubunMethod]:checked").val();
    var xTanaorosiEndMonthKubunMethod = $("#idTanaorosiEndMonthKubunMethod input[name=intTanaorosiEndMonthKubunMethod]:checked").val();
    var xTanaorosiEndMonthOnlyMethod = $("#idTanaorosiEndMonthOnlyMethod input[name=chkTanaorosiOnlyEndMonth]:checked").val();
    
    //[月末棚卸区分] 
    switch (xTanaorosiEndMonthKubunMethod) {
        //[実施しない]
        case "<% cwStr(P_CON_TANAOROSI_ENDMONTH_NOTPERFORM_VALUE)  %>":
            $("#idTanaorosiEndMonthOnlyMethod :input[name=chkTanaorosiOnlyEndMonth]").prop('checked', false);
            $("#idTanaorosiEndMonthOnlyMethod :input[name=chkTanaorosiOnlyEndMonth]").prop('disabled', true);
            $("#idTanaorosiEndMonthOnlyMethod").css('color', 'gray');
            $("#idTanaorosiEndMonthFutureDayPermissionMethod :input[name=chkTanaorosiEndMonthFutureDayPermission]").prop('checked', false);
            $("#idTanaorosiEndMonthFutureDayPermissionMethod :input[name=chkTanaorosiEndMonthFutureDayPermission]").prop('disabled', true);
            $("#idTanaorosiEndMonthFutureDayPermissionMethod").css('color', 'gray');
            break;
        
        //[実施する]
        case "<% cwStr(P_CON_TANAOROSI_ENDMONTH_PERFORM_VALUE) %>":
            //[月末のみ実施]にチェックあり
            if ( xTanaorosiEndMonthOnlyMethod == <% cwStr(P_CON_TANAOROSI_ENDMONTH_ONLY_PERFORM_VALUE) %> ) {
                $("#idTanaorosiWeekKubunMethod :input[name=intTanaorosiWeekKubunMethod]:first").prop('checked', true);
                $("#idTanaorosiWeekKubunMethod :input[name=intTanaorosiWeekKubunMethod]").prop('disabled', true);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_1]").prop('disabled', true);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_2]").prop('disabled', true);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_3]").prop('disabled', true);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_4]").prop('disabled', true);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_5]").prop('disabled', true);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_6]").prop('disabled', true);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_7]").prop('disabled', true);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_1]").prop('checked', false);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_2]").prop('checked', false);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_3]").prop('checked', false);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_4]").prop('checked', false);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_5]").prop('checked', false);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_6]").prop('checked', false);
                $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_7]").prop('checked', false);
                $("#idTanaorosiWeekKubunMethod").css('color', 'gray');
            }else{
                $("#idTanaorosiEndMonthOnlyMethod :input[name=chkTanaorosiOnlyEndMonth]").prop('disabled', false);
                $("#idTanaorosiEndMonthOnlyMethod").css('color', 'black');
                $("#idTanaorosiEndMonthFutureDayPermissionMethod :input[name=chkTanaorosiEndMonthFutureDayPermission]").prop('disabled', false);
                $("#idTanaorosiEndMonthFutureDayPermissionMethod").css('color', 'black');
            }
            break;   
    }
}


<%'
'************************************************************************
'*  JS関数名    : asChangeTanaorosiYobiMethod
'*  機能概要    : 週棚卸区分による棚卸曜日指定の活性、非活性の切替え
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
function asChangeTanaorosiYobiMethod() {
    var xTanaorosiYobiMethod = $("#idTanaorosiWeekKubunMethod input[name=intTanaorosiWeekKubunMethod]:checked").val();
    switch (xTanaorosiYobiMethod) {
        //--週棚卸に曜日指定は行わない場合の表示制御--
        case "<% cwStr(P_CON_TANAOROSI_WEEK_NOTSHITEI_VALUE) %>":
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_1]").prop('checked', false);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_2]").prop('checked', false);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_3]").prop('checked', false);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_4]").prop('checked', false);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_5]").prop('checked', false);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_6]").prop('checked', false);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_7]").prop('checked', false);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_1]").prop('disabled', true);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_2]").prop('disabled', true);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_3]").prop('disabled', true);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_4]").prop('disabled', true);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_5]").prop('disabled', true);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_6]").prop('disabled', true);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_7]").prop('disabled', true);
        $("#idTanaorosiYobiShiteiMethod").css('color', 'gray');
        break;

        //--指定曜日の棚卸を実施する(固定・任意)場合の表示制御--
        case "<% cwStr(P_CON_TANAOROSI_WEEK_KOTEI_VALUE) %>":
        case "<% cwStr(P_CON_TANAOROSI_WEEK_NINI_VALUE) %>":
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_1]").prop('disabled', false);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_2]").prop('disabled', false);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_3]").prop('disabled', false);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_4]").prop('disabled', false);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_5]").prop('disabled', false);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_6]").prop('disabled', false);
        $("#idTanaorosiYobiShiteiMethod :input[name=chkTanaorosiYoubi_7]").prop('disabled', false);
        $("#idTanaorosiYobiShiteiMethod").css('color', 'black');
        break;
    }
}


<%'
'************************************************************************
'*  JS関数名    : asChangeTanaorosiDispKubunMethod
'*  機能概要    : 棚卸日表示区分による直近表示区分の活性、非活性の切替え
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
function asChangeTanaorosiDispKubunMethod() {
    var xTanaorosiDispKubunMethod = $("#idTanaorosiDispKubunMethod input[name=intTanaorosiDispKubunMethod]:checked").val();
    switch (xTanaorosiDispKubunMethod) {
    case "<% cwStr(G_CON_TANAOROSI_NOTDISP_VALUE) %>":
        $("#idTanaorosiDispRecentKubunMethod :input[name=intTanaorosiDispRecentKubunMethod]").prop('disabled', true);
        $("#idTanaorosiDispRecentKubunMethod :input[name=intTanaorosiDispRecentKubunMethod]:first").prop('checked', true);
        $("#idTanaorosiDispRecentKubunMethod").css('color', 'gray');
        break;
    case "<% cwStr(G_CON_TANAOROSI_DISP_VALUE) %>":
        $("#idTanaorosiDispRecentKubunMethod :input[name=intTanaorosiDispRecentKubunMethod]").prop('disabled', false);
        $("#idTanaorosiDispRecentKubunMethod").css('color', 'black');
        break;
    }
}


<%'
'************************************************************************
'*  JS関数名    : asChangeTanaorosiUseUnitMethod
'*  機能概要    : 棚卸使用単位による切替え
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
function asChangeTanaorosiUseUnitMethod() {
    var xTanaorosiUseUnitMethod = $("#idTanaorosiUseUnitMethod input[name=chkTanaorosiUseUnit_1]:checked").val();
    if (xTanaorosiUseUnitMethod == "1"){
        $("#idTanaorosiUseUnitMethod11 :input[name=chkTanaorosiUseUnit_11]").prop('checked', false);
    }else{
        $("#idTanaorosiUseUnitMethod11 :input[name=chkTanaorosiUseUnit_11]").prop('checked', true);
    }
}


<%'
'************************************************************************
'*  JS関数名    : asChangeTanaorosiUseUnitMethod11
'*  機能概要    : 棚卸使用単位(棚卸単位優先)による切替え
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
function asChangeTanaorosiUseUnitMethod11() {
    var xTanaorosiUseUnitMethod11 = $("#idTanaorosiUseUnitMethod11 input[name=chkTanaorosiUseUnit_11]:checked").val();
    if (xTanaorosiUseUnitMethod11 == "1"){
        $("#idTanaorosiUseUnitMethod :input[name=chkTanaorosiUseUnit_1]").prop('checked', false);
    }else{
        $("#idTanaorosiUseUnitMethod :input[name=chkTanaorosiUseUnit_1]").prop('checked', true);
    }
}


<%'
'************************************************************************
'*  JS関数名    : asChangeTanaorosiImplementKubunMethod
'*  機能概要    : 棚卸実施区分初期化処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
function asChangeTanaorosiImplementKubunMethod() {
    var xTanaJudge = "<% cwStr(apintTanaJudge) %>";
    if (xTanaJudge > 0) {
        $("#idTanaorosiImplementKubunMethod :input[name=intTanaorosiImplementKubunMethod]").prop('disabled', true);
        $("#idTanaorosiImplementKubunMethod").css('color', 'gray');
    }else{
        $("#idTanaorosiImplementKubunMethod :input[name=intTanaorosiImplementKubunMethod]").prop('disabled', false);
        $("#idTanaorosiImplementKubunMethod").css('color', 'black');
    }
}


<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
