<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.3.14  No.15_085 棚卸記入表項目追加 By 力久
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 16.3.14  No.15_085 棚卸記入表項目追加 By 力久
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    '-----------------------------------------
    '企業
    '-----------------------------------------
    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトを使用・検索レイヤを使用
        Call csIncludeKigyoSelectHeader_Param("lngKigyo", apblnConst_DebugMode)
        Call csIncludeKigyoSearchHeader_Param(false, apblnConst_DebugMode)
    End If
    '-----------------------------------------
    '店舗
    '-----------------------------------------
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("intTenpo", apblnConst_DebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, apblnConst_DebugMode)
    End If
    
    '-----------------------------------------
    '部門
    '-----------------------------------------
    '部門セレクト・検索レイヤを使用
    If( apintBumonListExistFlg = 1 )Then
	    Call csIncludeBumonSelectHeader_Param("intBumon", apblnConst_DebugMode)
	    Call csIncludeBumonSearchHeader_Param(True, apblnConst_DebugMode)
	End If
    
    '-----------------------------------------
    '発注分類
    '-----------------------------------------
    '発注分類セレクト・検索レイヤを使用
    Call csIncludeHacchuBunrui_tg_SelectHeader_Param("lngHacchuBunrui", apblnConst_DebugMode)
    Call csIncludeHacchuBunrui_tg_SearchHeader_Param(True, apblnConst_DebugMode)
    
    '-----------------------------------------
    '食材大分類
    '-----------------------------------------
    '食材大分類セレクト・検索レイヤを使用
    Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("intDaiBunrui", apblnConst_DebugMode)
    Call csIncludeDaiBunruiSearchHeader_Param(True, apblnConst_DebugMode)
    
    '-----------------------------------------
    '食材中分類
    '-----------------------------------------
    '食材中分類セレクト・検索レイヤを使用
    Call csIncludeShokuzaiChuBunruiSelectHeader_Param("intChuBunrui", apblnConst_DebugMode)
    Call csIncludeChuBunruiSearchHeader_Param(True, apblnConst_DebugMode)
    
%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apKensakuParameter;
var apMeisaiParameter;
var apInsertParameter;
var apKijunDate;
var apShimeYm;
var apShimeYm2;
var apCheckFlg;
var apResetFlg;
var apLngKigyoCdSvr;
var xHattyuSentakunasi;
var apTaisyoFrom;
var apTaisyoTo;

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
    <%'ParameterObj取得'%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apKensakuParameter.addCookieDef("intHyojijun");
    apKensakuParameter.addCookieDef("intShuturyokuTanni");
    apKensakuParameter.addCookieDef("lngOutputConf");
    apKensakuParameter.addCookieDef("intVarCode");
    apKensakuParameter.addCookieDef("intHanseihinKubun");
    apKensakuParameter.addCookieDef("lngShowHanseihinKubun");
    apKensakuParameter.addCookieDef("intIncludeKeihiKamokuShokuzai");
    apKensakuParameter.addCookieDef("lngShowKeihiKamokuShokuzai");
    apKensakuParameter.addCookieDef("blnShowOnlyZaikoPositive");
    apKensakuParameter.addCookieDef("blnFilterNoUseShokuzai");
    apKensakuParameter.addCookieDef("intMonthOfNoUseForFilter");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apKijunDate = cfCreateDateObj("dateKijunDate", "基準日",null,<%cwStr(P_CON_MIN_YEAR)%>,<%cwStr(P_CON_MAX_YEAR)%>);
    
    apResetFlg = 0;
    apCheckFlg = 0;
    
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $(document).on("click", "img.img_button", function() {
        
        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);
        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgKijunDate_Calender":   <%' 『基準日』（カレンダー） '%>
        	apKijunDate.showCalendar();
        	break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                apResetFlg = 1;
                asInitialize(true);
            }
            break;
        case "imgCmdPreview": <%'プレビューボタン '%>
            $(window).scrollTop(0);
            apCheckFlg = 1;
            
            $("img[name=imgCmdPreview]").prop("disabled", true);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'プレビュー実行'%>
            asPreview(this);

            $("img[name=imgCmdPreview]").prop("disabled", false);

            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'基準日セレクトボックス(年)：発注分類再表示(使用開始日終了日絞込み) '%>
    $("#dateKijunDate_Y").change(function() {
        afChangeHattyuBunrui();
    });    
    <%'基準日セレクトボックス(月)：発注分類再表示(使用開始日終了日絞込み) '%>
    $("#dateKijunDate_M").change(function() {
        afChangeHattyuBunrui();
    });    
    <%'基準日セレクトボックス(日)：発注分類再表示(使用開始日終了日絞込み) '%>
    $("#dateKijunDate_D").change(function() {
        afChangeHattyuBunrui();
    });        
    
    <%'発注分類セレクト変更時処理：選択無しの場合、未設定食材検索条件は非活性'%>
    $("#lngHacchuBunrui").change(function(){
        <%'選択無しが選ばれているか判定'%>
        xHattyuSentakunasi = 0;
        var bunruilist = $(this).val();
        <%'発注分類リスト内を全て探索。選択無しがあればフラグをたてる'%>
        for ( var i = 0; i < bunruilist.length; ++i ) {
            if (bunruilist[i] == 0){
                xHattyuSentakunasi = 1;
            }
        }
        <%'複数選択時も選択無しが選ばれていれば未設定食材検索条件は非活性とする'%>
        $("#blnShowOnlyZaikoPositive, #blnFilterNoUseShokuzai").prop("disabled", (xHattyuSentakunasi == 1));
        if (xHattyuSentakunasi == 1){
            $("#divblnFilterNoUseShokuzai :input[name=intMonthOfNoUseForFilter]").attr("disabled", true);
        }else{
            $("#divblnShowOnlyZaikoPositive").css('color', 'black');
            $("#divblnFilterNoUseShokuzai").css('color', 'black');
            if ($('#divblnFilterNoUseShokuzai :input[name=blnFilterNoUseShokuzai]').is(':checked') === true ) {
                $("#divblnFilterNoUseShokuzai :input[name=intMonthOfNoUseForFilter]").attr("disabled", false);
            }
        }
        $("#blnFilterNoUseShokuzai").trigger("change");
    });      
    
    <%'部門セレクトボックス '%>
    if (apblnIsTenpo) {
    } else {
        $("#intTenpo").change(function() {
            <%'FCｼﾞｰｻﾞｰSVR時は、画面制御情報を取得'%>
            if ( (apintFcMode == <% cwStr(G_CON_FC_MODE_SEE) %>) || (apintFcMode == <% cwStr(G_CON_FC_MODE_SER) %>) || (apintFcMode == <% cwStr(G_CON_FC_MODE_SVR) %>) ){
                <%'在庫ｺﾝﾄﾛｰﾙ情報で検索条件表示変更'%>
                afChangeKensakuDisp();
            }else{
                <%'店舗変更時に部門または発注分類セレクトが変更されるように手動で紐付'%>
                <% If apintBumonListExistFlg Then %>
                    cfLoadSelect_intBumon();
                <% Else %>
                    cfLoadSelect_lngHacchuBunrui();
                <% End If %>
            }
        });
    }

    <%'発注分類セレクトボックス '%>
    <% If apintBumonListExistFlg Then %>
        <%'部門変更時に発注分類セレクトが変更されるように手動で紐付'%>
        $("#intBumon").change(function() {
            cfLoadSelect_lngHacchuBunrui();
        });
    <% End If %>

    <%'当月を含む動きのある食材 '%>
    $("#blnFilterNoUseShokuzai").change(function(){
        if ($('#divblnFilterNoUseShokuzai :input[name=blnFilterNoUseShokuzai]').is(':checked') === true ) {
            if (xHattyuSentakunasi == 1){
                $("#divblnFilterNoUseShokuzai :input[name=intMonthOfNoUseForFilter]").attr("disabled", true);
            }else{
                $("#divblnFilterNoUseShokuzai :input[name=intMonthOfNoUseForFilter]").attr("disabled", false);
            }
        }else{
            if (xHattyuSentakunasi == 1){
                $("#divblnFilterNoUseShokuzai :input[name=intMonthOfNoUseForFilter]").attr("disabled", true);
            }else{
                $("#divblnFilterNoUseShokuzai :input[name=intMonthOfNoUseForFilter]").attr("disabled", true);
            }
        }    
    });      

    <%'リセット時処理に部門セレクト・発注分類セレクトの初期化前処理を紐付'%>
    $("#frmKensaku").bind("reset", function() {
        <% If apintBumonListExistFlg Then %>
            cfOnReset_intBumon(false);
        <% End If %>
        cfOnReset_lngHacchuBunrui(false);
    });
    
    <%'コード・指定方法 '%>
    $("#idOutputConf input[name=lngOutputConf]").click(asChangeOutputConf);
    
    <%'カレンダーの設定 '%>
    $("#dateKijunDate_Y, #dateKijunDate_M, #dateKijunDate_D").change(apKijunDate.setWeekName);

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
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 16.3.14  No.15_085 棚卸記入表項目追加 By 力久
'************************************************************************
%>
function asInitialize(vResetFlg) {
    var xValue;
    var xIdx ;

    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();

        <%'リセットボタン押下初期化(活性非活性等form.reset以外)'%>
        <%'出力単位'%>
    	$("#intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>").prop("disabled",true);
        $("#divShuturyokuTaniShoku").css('color', 'gray');
        
        <%'バーコード出力区分'%>
        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO) %>").prop('disabled', true);
        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_HACCHU_BUNRUI) %>").prop('disabled', true);
        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO_HACCHU_BUNRUI) %>").prop('disabled', true);
        $("#idVarCode").css('color', 'gray');
        $("#idVarCode2").css('color', 'gray');

        <%'現在庫数>0表示'%>
        $("input[name=blnShowOnlyZaikoPositive]").prop('checked', true);

        <%'当月～含む～'%>
        $("input[name=blnFilterNoUseShokuzai]").prop('checked', false);
        
        <%'当月～含む～月数'%>
        document.forms["frmKensaku"].elements["intMonthOfNoUseForFilter"].selectedIndex=0;

        <%'店舗ﾛｸﾞｲﾝ時は、店舗リストが無いので、発注分類リスト初期化イベントを起こす%>
        <% If apblnIsTenpo Then %>
            asHacchubunruiBumonRendoSetting();
        <% End If %>

        <%'クッキー値の適用 '%>
        xIdx = csLoadCookie("intHyojijun", <% cwStr(apintHyojijun) %>);
        $("#intHyojijun_" + xIdx).prop('checked', true);
        xIdx = csLoadCookie("intShuturyokuTanni", <% cwStr(apintShuturyokuTanni) %>);
        $("#intShuturyokuTanni_" + xIdx).prop('checked', true);
        xIdx = csLoadCookie("intVarCode", <% cwStr(apintVarCode) %>);
        $("#intVarCode_" + xIdx).prop('checked', true);
        
        <%'表示制御 '%>
        asChangeHyojijun();
        return false;
    }

    <%'クッキー値の適用 '%>
    $("input[name=lngOutputConf]").val([csLoadCookie("lngOutputConf", <% cwStr(aplngOutputConf) %>)]);
    $("input[name=intHanseihinKubun]").val([csLoadCookie("intHanseihinKubun", <% cwStr(apintHanseihinKubun) %>)]);
    $("input[name=intIncludeKeihiKamokuShokuzai]").val([csLoadCookie("intIncludeKeihiKamokuShokuzai", <% cwStr(apintIncludeKeihiKamokuShokuzai) %>)]);
    xIdx = csLoadCookie("intHyojijun", <% cwStr(apintHyojijun) %>);
    $("#intHyojijun_" + xIdx).prop('checked', true);
    xIdx = csLoadCookie("intShuturyokuTanni", <% cwStr(apintShuturyokuTanni) %>);
    $("#intShuturyokuTanni_" + xIdx).prop('checked', true);
    xIdx = csLoadCookie("intVarCode", <% cwStr(apintVarCode) %>);
    $("#intVarCode_" + xIdx).prop('checked', true);

    <%'表示制御 '%>
    apKijunDate.setWeekName();
    asChangeHyojijun();
    asChangeOutputConf();
    asToggleDivKensaku(true);
    
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        <%'コマンドボタン：プレビュー '%>
        $("img[name=imgCmdPreview]").show();
        <%'コマンドボタン：帳票設定 '%>
        $("img[name=imgPdfBase]").show();
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }

    <%'部門セレクト・発注分類セレクトの初期化を行う%>
    <% If( apintBumonListExistFlg = 1 )Then %>
    cfOnReset_intBumon();
    <% End If %>
    cfOnReset_lngHacchuBunrui();
    
    <%'店舗ﾛｸﾞｲﾝ時は、店舗リストが無いので、発注分類リスト初期化イベントを起こす%>
    <% If apblnIsTenpo Then %>
        asHacchubunruiBumonRendoSetting();
    <% End If %>

}


<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'************************************************************************
%>
function afValidateInput(){    
    <%'基準日：日付妥当性チェック'%>
    var $xKijunDateY = $("#dateKijunDate_Y");
    var $xKijunDateM = $("#dateKijunDate_M");
    var $xKijunDateD = $("#dateKijunDate_D");

    var xShimeCheckMsg = '';
    
    if (!cfValidateIsBlank_jQueryObj($xKijunDateY, "基準日")) {
        return false;
    }
    if (!cfValidateIsBlank_jQueryObj($xKijunDateM, "基準日")) {
        return false;
    }
    if (!cfValidateIsBlank_jQueryObj($xKijunDateD, "基準日")) {
        return false;
    }
    if (!cfValidateIsDate_jQueryObj($xKijunDateY, $xKijunDateM, $xKijunDateD)) {
        return false;
    }
    var xKijunDate  = $xKijunDateY.val() + "/" + $xKijunDateM.val() + "/" + $xKijunDateD.val();
    
    <%'FCｼﾞｰｻﾞｰ時は、各選択企業の締年月で日付チェック'%>
    if ( (apintFcMode == <% cwStr(G_CON_FC_MODE_SEE) %>) || (apintFcMode == <% cwStr(G_CON_FC_MODE_SER) %>) || (apintFcMode == <% cwStr(G_CON_FC_MODE_SVR) %>)){

        <%'在庫ｺﾝﾄﾛｰﾙ情報で検索条件表示変更'%>
	    afChangeKensakuDisp();

        <%'M_在庫ｺﾝﾄﾛｰﾙ情報で締年月チェック'%>
        <%'基準日：日付範囲チェック(M_在庫ｺﾝﾄﾛｰﾙ.締年月で判定)'%>
        var xStartDay = apShimeYm + "/99";
        if (xKijunDate != "" && xStartDay != "") {
            if (xStartDay > xKijunDate){
                alert("在庫締済みの日付は指定できません");
                return false;
            }
        }
        <%'基準日：日付範囲チェック(M_在庫ｺﾝﾄﾛｰﾙ.締年月の2ヵ月後で判定)'%>
        var xEndDay = apShimeYm2;
        var xShimeYm = apTaisyoFrom;
        var xShimeYmTo = apTaisyoTo;
        xShimeCheckMsg = xShimeYm.substring(0, 4)+ "年" + xShimeYm.substring(5, 7) + "月度の在庫締が行われていないため、\n" + "指定日付での出力はできません。\n"
	    xShimeCheckMsg = xShimeCheckMsg + xShimeYm.substring(0, 4)+ "年" + xShimeYm.substring(5, 7) + "月度～";
	    xShimeCheckMsg = xShimeCheckMsg + xShimeYmTo.substring(0, 4)+ "年" + xShimeYmTo.substring(5, 7) + "月度の間で指定してください。";
        if (xKijunDate != "" && xEndDay != "") {
            if (xEndDay <= xKijunDate){
                alert(xShimeCheckMsg)
                return false;
            }
        }
    }else{    
    
        <%'基準日：日付範囲チェック(基点日より前の日付)'%>
        var xStartDay = "<%= (apstrTaisyoFrom) %>";
        if (xKijunDate != "" && xStartDay != "") {
            if (xStartDay > xKijunDate){
			    alert("在庫締済みの日付は指定できません");
                return false;
            }
        }
        <%'基準日：日付範囲チェック(基点日の2ヶ月以降の日付)'%>
        var xEndDay = "<%= (apstrTaisyoTo) %>";
        var xShimeYm = "<%= (apstrTaisyoFrom) %>";
        xShimeCheckMsg = xShimeYm.substring(0, 4)+ "年" + xShimeYm.substring(5, 7) + "月度の在庫締が行われていないため、\n" + "指定日付での出力はできません。\n"
	    xShimeCheckMsg = xShimeCheckMsg + xShimeYm.substring(0, 4)+ "年" + xShimeYm.substring(5, 7) + "月度～";
	    xShimeCheckMsg = xShimeCheckMsg + xEndDay.substring(0, 4)+ "年" + xEndDay.substring(5, 7) + "月度の間で指定してください。";
        if (xKijunDate != "" && xEndDay != "") {
            if (xEndDay < xKijunDate){
                alert(xShimeCheckMsg);
                return false;
            }
        }
    }

    <%'発注分類：条件付き必須チェック'%>
    if ($("#lngHacchuBunrui").val() == null) {
		alert("<% = Replace(MSG_ERR004,"{0}","発注分類") %>");
		csFocus($("#lngHacchuBunrui"));
        return false;
    }


    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'************************************************************************
%>
function asChangeKensakuDisplay() {
    asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}


<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
}


<%'
'************************************************************************
'*  JS関数名    : asChangeHyojijun
'*  機能概要    : 表示順ラジオボタンの変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 16.3.14  No.15_085 棚卸記入表項目追加 By 力久
'************************************************************************
%>
function asChangeHyojijun() {
    var xDisabled_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>;
    var xDisabled_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>;
	
    if ( $('#intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>').is(':disabled') === true ) {
        //出力単位が非活性ならば、ラジオボタンは動作させない	
	}else{

        //出力単位が活性ならば、通常動作
        switch( $("input[name=intHyojijun]:checked").val() ){
        case "<% cwStr(P_CON_HYOJIJUN_HACCHUBUNRUI) %>":
            $("input[name=intShuturyokuTanni]").val([<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>]);
            xDisabled_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>   = true;
            xDisabled_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>     = false;
            $("#divShuturyokuTaniShoku").css('color', 'gray');
	        break;
        case "<% cwStr(P_CON_HYOJIJUN_SHOKUZAI_CODE) %>":
            xDisabled_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>   = false;
            xDisabled_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>     = false;
	        $("#divShuturyokuTaniShoku").css('color', 'black');
	        break;
        case "<% cwStr(P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU) %>":
            xDisabled_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>   = false;
            xDisabled_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>     = false;
	        $("#divShuturyokuTaniShoku").css('color', 'black');
	        break;
        }
        $("#intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>").prop("disabled",xDisabled_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>);
        $("#intShuturyokuTanni_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>").prop("disabled",xDisabled_<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>);
        $("#divShuturyokuTanni").css('color', 'black');
    	
        //出力単位変更イベント
        asChangeShuturyokuTanni();

    }
}


<%'
'************************************************************************
'*  JS関数名    : asChangeShuturyokuTanni
'*  機能概要    : 出力単位ラジオボタンの変更時処理(店舗～食材中分類検索部の活性・非活性)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 16.3.14  No.15_085 棚卸記入表項目追加 By 力久
'************************************************************************
%>
function asChangeShuturyokuTanni() {
	var xDisabled_kigyo;
	var xDisabled_tenpo;
	var xDisabled_bumon;
	var xDisabled_hacchu_bunrui;
	var xDisabled_dai_bunrui;
	var xDisabled_chu_bunrui;
	switch( $("input[name=intShuturyokuTanni]:checked").val() ){
	case "<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>":
		xDisabled_kigyo         = false;
		xDisabled_tenpo         = false;
		xDisabled_bumon         = false;
		if( $("input[name=intHyojijun]:checked").val() == "<% cwStr(P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU) %>" ){
			xDisabled_hacchu_bunrui = true;
		}else{
			xDisabled_hacchu_bunrui = false;
		}
		xDisabled_dai_bunrui    = false;
		xDisabled_chu_bunrui    = false;
		asChangeOutputConf();
		break;
	case "<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) %>":
		xDisabled_kigyo         = false;
		xDisabled_tenpo         = false;
		xDisabled_bumon         = false;
		xDisabled_hacchu_bunrui = false;
		xDisabled_dai_bunrui    = false;
		xDisabled_chu_bunrui    = false;
		asChangeOutputConf();
		break;
	}
}


<%'
'************************************************************************
'*  JS関数名    : asChangeOutputConf
'*  機能概要    : バーコード出力設定活性/非活性切り替え処理
'*  引数        : 無し
'*  備考        : 記入表A、B時は非活性、CODE128、JAN時は活性
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 16.3.14  No.15_085 棚卸記入表項目追加 By 力久
'************************************************************************
%>
function asChangeOutputConf() {
    var xOutputConf = $("#idOutputConf select[name=lngOutputConf]").val();
	switch(xOutputConf){
	case "<% cwStr(P_CON_OUTPUT_CONF_ENTRY_A) %>":
	    $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO) %>").prop('disabled', true);
	    $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_HACCHU_BUNRUI) %>").prop('disabled', true);
	    $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO_HACCHU_BUNRUI) %>").prop('disabled', true);
	    $("#idVarCode").css('color', 'gray');
	    $("#idVarCode2").css('color', 'gray');
	    break;
	case "<% cwStr(P_CON_OUTPUT_CONF_ENTRY_B) %>":
	    $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO) %>").prop('disabled', true);
	    $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_HACCHU_BUNRUI) %>").prop('disabled', true);
	    $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO_HACCHU_BUNRUI) %>").prop('disabled', true);
	    $("#idVarCode").css('color', 'gray');
	    $("#idVarCode2").css('color', 'gray');
	    break;
	case "<% cwStr(P_CON_OUTPUT_CONF_ENTRY_VARCODE_128) %>":
	    if ($("input[name=intShuturyokuTanni]:checked").val() == "<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>"){
	        $("input[name=intVarCode]").val([<% cwStr(P_CON_OUTPUT_VARCODE_TENPO) %>]);
	        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO) %>").prop('disabled', false);
	        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_HACCHU_BUNRUI) %>").prop('disabled', true);
	        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO_HACCHU_BUNRUI) %>").prop('disabled', true);
	        $("#idVarCode").css('color', 'black');
	        $("#idVarCode2").css('color', 'gray');
	    }else{
	        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO) %>").prop('disabled', false);
	        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_HACCHU_BUNRUI) %>").prop('disabled', false);
	        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO_HACCHU_BUNRUI) %>").prop('disabled', false);
	        $("#idVarCode").css('color', 'black');
	        $("#idVarCode2").css('color', 'black');
	    }
	    break;
	case "<% cwStr(P_CON_OUTPUT_CONF_ENTRY_VARCODE_JAN) %>":
	    if ($("input[name=intShuturyokuTanni]:checked").val() == "<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>"){
	        $("input[name=intVarCode]").val([<% cwStr(P_CON_OUTPUT_VARCODE_TENPO) %>]);
	        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO) %>").prop('disabled', false);
	        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_HACCHU_BUNRUI) %>").prop('disabled', true);
	        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO_HACCHU_BUNRUI) %>").prop('disabled', true);
	        $("#idVarCode").css('color', 'black');
	        $("#idVarCode2").css('color', 'gray');
	    }else{
	        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO) %>").prop('disabled', false);
	        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_HACCHU_BUNRUI) %>").prop('disabled', false);
	        $("#intVarCode_<% cwStr(P_CON_OUTPUT_VARCODE_TENPO_HACCHU_BUNRUI) %>").prop('disabled', false);
	        $("#idVarCode").css('color', 'black');
	        $("#idVarCode2").css('color', 'black');
	    }
	    break;
	}
}


<%'
'************************************************************************
'*  JS関数名    : afChangeHattyuBunrui
'*  機能概要    : 発注分類リスト初期化処理
'*  引数        : 無し
'*  備考        : 基準日変更時、発注分類CDの使用開始日終了日を再セット
'*              : 該当発注分類を再表示
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'************************************************************************
%>
function afChangeHattyuBunrui() {

    var $xKijunDateY = $("#dateKijunDate_Y");
    var $xKijunDateM = $("#dateKijunDate_M");
    var $xKijunDateD = $("#dateKijunDate_D");
    var $xKijunDateYMD = $xKijunDateY.val() + "/" + $xKijunDateM.val() + "/" + $xKijunDateD.val()
    <%'基準日：発注分類再表示'%>
    $("#lngHacchuBunrui_UseDateFrom").val($xKijunDateYMD);
    $("#lngHacchuBunrui_UseDateTo").val($xKijunDateYMD);
    cfLoadSelect_lngHacchuBunrui();
}


<%'
'************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asPreview(vObj) {
    var xTanaorosiJissiKubun
	var xstrPdfType;
	
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    $("#strSourceId").val(vObj.name);
    switch (vObj.name) {
    case "imgCmdPreview":    <%'プレビューボタン(コマンド)'%>
	    <%'パラメータ取得 '%>
	    var xDataMap = apKensakuParameter.getDataMap();
        xDataMap["lngKigyoCdSvr"] = apLngKigyoCdSvr;
	    asDebugShowMap(xDataMap, "asPreview")
	    <%' 明細Divをクリア '%>
	    $("#divMeisai").html("");
        break;
    }

    <%' Ajax実行 '%>

    csAspitAjaxJSON({
        name       : "asPreview"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgr190/kensakuAjax_preview.asp"
        ,data       : xDataMap
        ,success    : function(xResult, textStatus) { // 正常系処理
            if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%' 帳票表示 '%>
                var xUrl = "";
                xUrl = xUrl + "../tgr190/pop_pdf.asp";
                xUrl = xUrl + "?hidPdfFileName=" + xResult.strPdfName;
                xUrl = xUrl + "&hidPdfType=" + xResult.strPdfType;
                var xOption = ""
                xOption = xOption + "width=900,height=600,left=50,top=50";
                xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                window.open(xUrl, "", xOption)
            } else {
                <%'エラーメッセージ表示'%>
                asShowMessage(xResult.strMessage);
                asToggleDivKensaku(false);
            }
        }
        ,error      : function(xhr, textStatus, errorThrown) { // 通信タイムアウト時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            asToggleDivKensaku(false);
            <%If apblnConst_DebugMode Then%>
		        <%'エラー内容を明細部に表示 '%>
		        $("#divMeisai").html(xhr.responseText);
            $("#divMeisai").show();
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr.responseText);
            asConsoleLog(errorThrown);
        }
        ,complete   : function(xhr, textStatus) { // 共通後処理
            csSessionCheck_Ajax(xhr.responseText);
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}


<%'
'************************************************************************
'*  JS関数名    : afChangeKensakuDisp
'*  機能概要    : FCジー/ザー/SVR時の検索条件表示変更処理
'*  引数        : 無し
'*  備考        : M_在庫ｺﾝﾄﾛｰﾙ情報参照し、画面表示制御を行う。
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function afChangeKensakuDisp() {

    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "afChangeKensakuDisp")
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "afChangeKensakuDisp"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgr190/kensakuAjax_redisplay.asp"
        ,data       : xDataMap
        ,success    : function(xResult, textStatus, jqXHR) { // 正常系処理
            asConsoleLog(xResult, "afChangeKensakuDisp_xResult");
            switch (xResult.intResultCode) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                asConsoleLog(xResult, "afChangeKensakuDisp_xResult");
                $("#lngKigyoCdSvr").val(xResult.lngKigyoCdSvr);
                apLngKigyoCdSvr = xResult.lngKigyoCdSvr;

                <%'M_在庫ｺﾝﾄﾛｰﾙ情報で各企業毎の締年月チェック'%>
                apShimeYm  = xResult.strShimeYmFc;
                apShimeYm2 = xResult.strShimeYmFc2;
                apTaisyoFrom = xResult.strTaisyoFrom;
                apTaisyoTo = xResult.strTaisyoTo;
                    
                <%'対象開始日、対象終了日をｾｯﾄ'%>
                $("#idSelect_Common_TaisyoFrom").val(xResult.strTaisyoFrom);
                $("#idSelect_Common_TaisyoTo").val(xResult.strTaisyoTo);
                $("#intBumon_BumonKitenDate").val(xResult.strTaisyoFrom);
                $("#lngHacchuBunrui_UseDateFrom").val(xResult.strTaisyoFrom);
                $("#lngHacchuBunrui_UseDateTo").val(xResult.strTaisyoTo);

                <%'M_在庫ｺﾝﾄﾛｰﾙ情報で検索条件画面表示制御'%>
                <%'出力単位：FCｵｰﾅｰ企業配下の全企業で分類別棚卸区分=1ならば、非表示'%>
                if (xResult.intShuturyokuTaniJudgeFlg != 1){
                    $("#trShuturyokuTani").hide();
                }else{
                    $("#trShuturyokuTani").show();
                } 
                <%'出力単位：FCｵｰﾅｰ企業配下の全企業で棚卸理論値使用区分=0ならば、非表示'%>
                if (xResult.intTanaorosiRironUseKubunFlg != 1){
                    $("#divblnShowOnlyZaikoPositive").hide();
                }else{
    	            $("#divblnShowOnlyZaikoPositive").show();
                } 

                <%'企業CD毎の画面表示制御 分類別棚卸区分=1ならば、非活性'%>
                switch (xResult.intBunruiTanaorosiKubunJudgeFlg) {
                case <% cwStr(P_CON_BUNRUI_TANAOROSI_KUBUN_NOTPERFORM) %>:
                    <%'出力単位'%>
                    $("#intShuturyokuTanni_<% = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI %>").prop("disabled",false);
                    if ($("input[name=intHyojijun]:checked").val() == <% = P_CON_HYOJIJUN_HACCHUBUNRUI %>){
                        $("#intShuturyokuTanni_<% = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI %>").prop("disabled",true);
                    }
                	$("#intShuturyokuTanni_<% = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU %>").prop("disabled",false);
                    $("#divShuturyokuTanni").css('color', 'black');
                    if ( $('#intHyojijun_<% cwStr(P_CON_HYOJIJUN_SHOKUZAI_CODE) %>').is(':checked') === true ) {
                        $("#divShuturyokuTaniShoku").css('color', 'black');
                    }
                    if ( $('#intHyojijun_<% cwStr(P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU) %>').is(':checked') === true ) {
                        $("#divShuturyokuTaniShoku").css('color', 'black');
                    }
                        
                    break;
                case <% cwStr(P_CON_BUNRUI_TANAOROSI_KUBUN_PERFORM) %>:
                    <%'出力単位'%>
                    $("#intShuturyokuTanni_<% = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI %>").prop("disabled",true);
                    $("#intShuturyokuTanni_<% = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU %>").prop("disabled",true);
                    $("#divShuturyokuTanni").css('color', 'gray');
                    $("#intShuturyokuTanni_<% = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI %>").prop('checked', false);
                    $("#intShuturyokuTanni_<% = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU %>").prop('checked', true);
                    $("#divShuturyokuTaniShoku").css('color', 'gray');

                    break;
                }
                    
                <%'プレビューやリセット時は発火処理させない'%>
                if (apResetFlg == 1 || apCheckFlg == 1) {
                }else{
        
                    <%'発注分類セレクト変更時処理'%>
                    $("#lngHacchuBunrui").change(function(){
                        if (xHattyuSentakunasi == 1){
                            <%'選択無しの場合、未設定食材検索条件は非活性'%>
                            $("#blnShowOnlyZaikoPositive, #blnFilterNoUseShokuzai").prop("disabled", (xHattyuSentakunasi == 1));
                            $("#blnFilterNoUseShokuzai").trigger("change");
                        }else{
                            <%'選択無し以外の場合、未設定食材検索条件は活性'%>
                            <%'企業CD毎の画面表示制御 棚卸理論値使用区分=1ならば、活性'%>
                            switch (xResult.intTanaorosiRironUseKubun) {
                            case <% cwStr(P_CON_TANAOROSI_RIRONTI_NOTUSE_KUBUN) %>:
                                <%'現在庫数>0'%>
                                $("input[name=blnShowOnlyZaikoPositive]").prop('disabled', true);
                                $("input[name=blnShowOnlyZaikoPositive]").prop('checked', false);
                                break;
                            case <% cwStr(P_CON_TANAOROSI_RIRONTI_USE_KUBUN) %>:
                                <%'現在庫数>0'%>
                                $("input[name=blnShowOnlyZaikoPositive]").prop('disabled', false);
                                $("#divblnShowOnlyZaikoPositive").css('color', 'black');
                                break;
                            }
                        }
                    });
    
                    <%'企業CD毎の画面表示制御 棚卸理論値使用区分=1ならば、活性'%>
                    switch (xResult.intTanaorosiRironUseKubun) {
                    case <% cwStr(P_CON_TANAOROSI_RIRONTI_NOTUSE_KUBUN) %>:
                        <%'現在庫数>0'%>
            	        $("input[name=blnShowOnlyZaikoPositive]").prop('disabled', true);
            	        $("input[name=blnShowOnlyZaikoPositive]").prop('checked', false);
                        break;
                    case <% cwStr(P_CON_TANAOROSI_RIRONTI_USE_KUBUN) %>:
                        <%'現在庫数>0'%>
            	        $("input[name=blnShowOnlyZaikoPositive]").prop('disabled', false);
            	        $("input[name=blnShowOnlyZaikoPositive]").prop('checked', false);
                        $("#divblnShowOnlyZaikoPositive").css('color', 'black');
                        break;
                    }
                }
                    
                <%'プレビューの場合、部門リストは再読込みせず、検索条件保持'%>
                if (apCheckFlg != 1){
                    <%'部門リスト、発注分類リスト：店舗CD毎の画面表示制御 棚卸実施区分=部門単位、発注分類単位で表示制御'%>
                    <% If apintBumonListExistFlg Then %>
                    <%'部門名リスト表示制御：棚卸実施区分'%>
        	        $("#intBumon_FlagNoSelect").val(xResult.intBumonFlagNoSelect);
        	        $("#intBumon_EnableNoConfig").val(xResult.intBumonEnableNoConfig);
                    $("#intBumon").show();
                    <% End If %>
                    <%'発注分類リスト表示制御：分類別棚卸区分'%>
                    $("#lngHacchuBunrui_EnableNotIncluded").val(xResult.intHattyuEnableNotIncluded);
                    $("#lngHacchuBunrui_EnableIncludedAny").val(xResult.intHattyuEnableIncludedAny);
                    $("#lngHacchuBunrui").show();
                    <%'部門または発注分類の変更処理を発火'%>
                    <% If apintBumonListExistFlg Then %>
                        cfLoadSelect_intBumon();
                    <% Else %>
                        cfLoadSelect_lngHacchuBunrui();
                    <% End If %>
                }
                <%'ﾌﾗｸﾞﾘｾｯﾄ'%>
                apCheckFlg = 0;
                apResetFlg = 0;
                    
                break;
            case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                <%'データ無し時'%>
                break;
            case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                <%'タイムアウト時'%>
                asShowMessage("<% Response.Write MSG_ERR001 %>");
                asToggleDivKensaku(false);
                asConsoleLog("SQL_NG", "afChangeKensakuDisp");
                break;
            default:
                <%'エラー時'%>
                asShowMessage("<% Response.Write MSG_ERR057 %>");
                asToggleDivKensaku(false);
                asConsoleLog("SQL_NG", "afChangeKensakuDisp");
                break;
            }

        }
        ,error      : function(xResult, textStatus, errorThrown) { // 通信タイムアウト時処理

            asShowMessage("<% Response.Write MSG_ERR057 %>");
            asToggleDivKensaku(false);

            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(xResult.responseText);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xResult);
            asConsoleLog(errorThrown);
        }
        ,complete   : function(xhr, textStatus) { // 共通後処理
            csSessionCheck_Ajax(xhr.responseText);
        }
    });

}


<%
'************************************************************************
'*  JS関数名    : asHacchubunruiBumonRendoSetting
'*  機能概要    : 店舗ﾛｸﾞｲﾝ時、M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門
'*              : の項目を元に、セレクトの連動の制御を行う
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 店舗表示(ラベル)の場合、本機能で必要情報を取得
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asHacchubunruiBumonRendoSetting(){

    <%'パラメータ取得 '%>
    var xDataMap = {
                        strLogName : $("#strLogName").val()
        ,     idSelect_Common_Mode : $("#idSelect_Common_Mode").val()
        ,                 lngKigyo : $("#lngKigyo").val()
        ,                 intTenpo : $("#intTenpo").val()
        , idSelect_Common_KitenDay : $("#idSelect_Common_KitenDay").val()
    }
    
    <% If( apintBumonListExistFlg = 1 )Then %>
    <%' Ajax実行 '%>
        csAspitAjaxJSON({
            name       : "asHacchubunruiBumonRendoSetting"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,url        : "../tgr190/kensakuAjax_GetHacchuCtrlData.asp"
            ,data       : xDataMap
            ,success    : function(xResult, textStatus) { // 正常系処理
                switch (xResult.intResultCode) {
                    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                        <%' ﾌﾗｸﾞ判定 '%>
                        if( xResult.intHacchuBunruiBumonRendoFlg == 1 ){
                            $("#intBumon").off("change");
                            $("#intBumon").on("change", function(){
                                cfLoadSelect_lngHacchuBunrui();
                            });
                            cfLoadSelect_intBumon();
                        }else{
                            $("#intBumon").off("change");
                            cfLoadSelect_intBumon();
                            cfLoadSelect_lngHacchuBunrui();
                        }
                        break;
                    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                        <%'タイムアウト時'%>
                        asShowMessage("<% Response.Write MSG_ERR001 %>");
                        asToggleDivKensaku(false);
                        break;
                    default:
                        <%'エラー時'%>
                        asShowMessage("<% Response.Write MSG_ERR057 %>");
                        asToggleDivKensaku(false);
                        break;
                }
            }
        });

	<% Else %>
		cfLoadSelect_lngHacchuBunrui();
	<% End If %>
}


<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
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
