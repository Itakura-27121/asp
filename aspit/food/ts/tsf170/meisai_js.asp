<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 15.8.7   出力項目選択レイヤ追加 by 末永
'*              : Rev 16.6.15  No.16_007 ホンダ開発(#208) ダウンロード実行履歴追加・検索条件追加対応 by 吉村
'*              : Rev 17.8.22  No.17_039 セレクトボックス＆検索レイヤをselectbox_deferred版に差し替え by 吉村
'*              : Rev 19.7.24  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by by 藤本
'*              : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み 
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
    'selectbox_deferred用の必要JavaScript定義INCLUDE
    Call csInclude_selectbox_deferred()
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apUpdateDateFrom;
var apUpdateDateTo;
var apJisshiDateFrom;
var apJisshiDateTo;

$(function(){
	apKensakuParameter = cfCreateParameterObj("frmConfig");

	<%'DateObj取得 '%>
	apUpdateDateFrom = cfCreateDateObj("dateTargetDateFrom", "対象期間(From)","",<%=P_CON_MIN_YEAR%>,<%=P_CON_MAX_YEAR%>,100,100);
	apUpdateDateTo = cfCreateDateObj("dateTargetDateTo", "対象期間(To)","",<%=P_CON_MIN_YEAR%>,<%=P_CON_MAX_YEAR%>,100,100);	
	apJisshiDateFrom = cfCreateDateObj("dateJisshiDateFrom", "実施日(From)","",<%=P_CON_MIN_YEAR%>,<%=P_CON_MAX_YEAR%>,100,100);
	apJisshiDateTo = cfCreateDateObj("dateJisshiDateTo", "実施日(To)","",<%=P_CON_MIN_YEAR%>,<%=P_CON_MAX_YEAR%>,100,100);	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
			case "imgUpdateDateFrom_Calender":	<%' 『対象期間(From)』（カレンダー） '%>
				apUpdateDateFrom.showCalendar();
				break;
			case "imgUpdateDateTo_Calender":	<%' 『対象期間(To)』（カレンダー） '%>
				apUpdateDateTo.showCalendar();
				break;				
			case "imgJisshiDateFrom_Calender":	<%' 『実施日(From)』（カレンダー） '%>
				apJisshiDateFrom.showCalendar();
				break;
			case "imgJisshiDateTo_Calender":	<%' 『実施日(To)』（カレンダー） '%>
				apJisshiDateTo.showCalendar();
				break;				
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});
	<%'対象日変更処理'%>
	$(document).on("click","*[name=rdoDateMode]", function() {
		asChangeTargetDateMethod();
	});
	
    <%'入力コード区分変更処理' %>  
	$(document).on("change","*[name=rdoShokuzaiCodeSitei]", function() {
		asChangeShokuzaiCode();
	});    
	<%'カレンダーの設定 '%>
	$(document).on("change","#dateTargetDateFrom_Y, #dateTargetDateFrom_M, #dateTargetDateFrom_D", function() {
		apUpdateDateFrom.setWeekName();
	});
	$(document).on("change","#dateTargetDateTo_Y, #dateTargetDateTo_M, #dateTargetDateTo_D", function() {
		apUpdateDateTo.setWeekName();
	});	
	
	<%'表示初期化処理 '%>
	asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.12.3   新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) ダウンロード実行履歴追加 by 吉村
'*              : Rev 17.8.22   No.17_039 セレクトボックス＆検索レイヤをselectbox_deferred版に差し替え by 吉村
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		document.frmReload.hidShoriMode.value = "<%= P_CON_SHORI_MODE_MEISAI%>";
		document.frmReload.submit();
	}
	<%'クッキー値の適用 '%>

	<%'表示制御 '%>
	asChangeShokuzaiCode();
	asChangeTargetDateMethod();
	apUpdateDateFrom.setWeekName();
	apUpdateDateTo.setWeekName();
	if (!vResetFlg) {
        <%'セレクトボックスの初期化 ※リセット時はsubmit()走ってるので初期化時のみ'%>
        asInitialize_selectbox_deferred();
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdPattern]").show();
		<% If apintDefault_ErrCd = 0 Then %>
			$("img[name=imgCmdJoken]").show();
			$("img[name=imgCmdConvert]").show();
			$("img[name=imgCmdDownload]").show();
			$("img[name=imgCmdDownloadExecuteHistory]").show();
			$("img[name=imgCmdUpdateHistory]").show();
		<% End If %>
		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize_selectbox_deferred
'*  機能概要    : selectbox_deferred版セレクトボックス＆検索レイヤを初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.8.22   No.17_039 セレクトボックス＆検索レイヤをselectbox_deferred版に差し替え by 吉村
'************************************************************************
%>
function asInitialize_selectbox_deferred() {
    csConsoleLog("asInitialize_selectbox_deferred");
    <%'セレクトボックス用のchangeイベントに紐づいた処理をクリア'%>
    $("#idTenpoSelector, #idChikuSelector, #idGyotaiSelector, #idKigyoSelector").off("change");
    $("#idChikuSearch, #idGyotaiSearch, #idTenpoSearch, #idBumonSearch, #idShiiresakiSearch, #idKamokuSearch, #idDaiChuBunruiSearch").off("click");
    <%'セレクトボックス用のdeferred'%>
    var apDeferred_Kigyo;
    var apDeferred_Chiku;
    var apDeferred_Gyotai;
    var apDeferred_Tenpo;
    var apDeferred_Bumon;
    var apDeferred_Shiiresaki;
    var apDeferred_Kamoku;
    var apDeferred_DaiChuBunrui;
    <%'セレクトボックス'%>
    var $apselKigyo = $("#idKigyoSelector");
    var $apselChiku = $("#idChikuSelector");
    var $apselGyotai = $("#idGyotaiSelector");
    var $apselTenpo = $("#idTenpoSelector");
    <%'セレクトボックス用パラメータ'%>
    var aplngFcMode = $("#idSelect_Common_Mode").val();
    var aplngTenpoKubun = $("#idSelect_Common_TenpoKubun").val();
    var apstrBaseDate = $("#idSelect_Common_KitenDay").val();
    
    <%'セレクトボックス用の抽出条件関数'%>
    <%'・企業セレクトボックス用の抽出条件関数'%>
    var xCriteriaFactory_base = function() {
        return {"lngFcMode":aplngFcMode,"lngTenpoKubun":aplngTenpoKubun,"strBaseDate":apstrBaseDate};
    };
    <%'・地区＆業態＆科目＆食材大中分類セレクトボックス用の抽出条件関数'%>
    var xCriteriaFactory_with_kigyo = function() {
        var xData = xCriteriaFactory_base();
        if ($apselKigyo.length) {
            xData["lngKigyoCode"] = $apselKigyo.val();
        }
        return xData;
    };
    <%'・店舗セレクトボックス用の抽出条件関数'%>
    var xCriteriaFactory_for_tenpo = function() {
        var xData = xCriteriaFactory_base();
        var xKigyoValue = "0";
        if ($apselKigyo.length) {
            xKigyoValue = $apselKigyo.val();
        }
        var xChikuValue = $apselChiku.val();
        if (xChikuValue) {
            xChikuValue = xChikuValue.join(",");
        } else {
            xChikuValue = "0";
        }
        var xGyotaiValue = $apselGyotai.val();
        if (xGyotaiValue) {
            xGyotaiValue = xGyotaiValue.join(",");
        } else {
            xGyotaiValue = "0";
        }
        xData["lngKigyoCode"] = xKigyoValue;
        xData["strChikuPkey"] = xChikuValue;
        xData["strGyotaiPkey"] = xGyotaiValue;
        return xData;
    };
    <%'・部門セレクトボックス用の抽出条件関数'%>
    var xCriteriaFactory_for_bumon = function() {
        var xData = xCriteriaFactory_base();
        if ($apselKigyo.length) {
            xData["lngKigyoCode"] = $apselKigyo.val();
        }
        xData["strTenpoIndex"] = cfGetSelectValueForCriteria($apselTenpo);
        xData["blnDistinct"] = 1;
        return xData;
    };
    <%'・仕入先セレクトボックス用の抽出条件関数'%>
    var xCriteriaFactory_for_shiiresaki = function() {
        var xData = xCriteriaFactory_base();
        if ($apselKigyo.length) {
            xData["lngKigyoCode"] = $apselKigyo.val();
        }
        xData["strTenpoIndex"] = cfGetSelectValueForCriteria($apselTenpo);
        return xData;
    };
    
    <%'セレクトボックス用のdeferredを初期化'%>
    var xPreData = [{"value" : "0", "text" : "選択無し"}];
    <% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
    apDeferred_Kigyo        = cfCreateSelectboxDeferred("kigyo", "#idKigyoSelector", "code", "name", xCriteriaFactory_base, $("#idKigyoSelector_InitValue").val().split(","), false, xPreData);
    <% End If %>
    <% If Trim(Session("wk_ComType")) <> CON_TENPO Then %>
    apDeferred_Chiku        = cfCreateSelectboxDeferred("chiku", "#idChikuSelector", "pkey", "name", xCriteriaFactory_with_kigyo, $("#idChikuSelector_InitValue").val().split(","), false, xPreData);
    apDeferred_Gyotai       = cfCreateSelectboxDeferred("gyotai", "#idGyotaiSelector", "pkey", "name", xCriteriaFactory_with_kigyo, $("#idGyotaiSelector_InitValue").val().split(","), false, xPreData);
    apDeferred_Tenpo        = cfCreateSelectboxDeferred("tenpo", "#idTenpoSelector", "index", "name", xCriteriaFactory_for_tenpo, $("#idTenpoSelector_InitValue").val().split(","), false, xPreData);
    <% End If %>
    apDeferred_Bumon        = cfCreateSelectboxDeferred("bumon", "#idBumonSelector", "codename", "name", xCriteriaFactory_for_bumon, $("#idBumonSelector_InitValue").val().split(","), false, xPreData);
    apDeferred_Shiiresaki   = cfCreateSelectboxDeferred("shiiresaki", "#idShiiresakiSelector", "code", "name", xCriteriaFactory_for_shiiresaki, $("#idShiiresakiSelector_InitValue").val().split(","), false, xPreData);
    apDeferred_Kamoku       = cfCreateSelectboxDeferred("kamoku", "#idKamokuSelector", "pkey", "name", xCriteriaFactory_with_kigyo, $("#idKamokuSelector_InitValue").val().split(","), false, xPreData);
    apDeferred_DaiChuBunrui = cfCreateSelectboxDeferred("shokuzai_daichu_bunrui", "#idDaiChuBunruiSelector", "pkey", "name_daichu", xCriteriaFactory_with_kigyo, $("#idDaiChuBunruiSelector_InitValue").val().split(","), false, xPreData);
    
    <%'セレクトボックス用のchangeイベントに紐づけ'%>
    <% If Trim(Session("wk_ComType")) <> CON_TENPO Then %>
    <%'
    '・店舗セレクトボックスの変更時
    '  ↓
    '・部門＆仕入先セレクトボックスを初期化
    '  ↓部門＆仕入先セレクトボックス初期化完了後
    '・ajaxWait画面非表示化
    '%>
    $("#idTenpoSelector").on("change", function() {
        <%'afAjaxWaitShow(); ※チカチカするので封印'%>
        csConsoleLog("#idTenpoSelector : onchange");
        $.when(apDeferred_Bumon(), apDeferred_Shiiresaki())
        .done(afAjaxWaitHide);
    });
    <%'
    '・地区セレクトボックス or 業態セレクトボックスの変更時
    '  ↓
    '・店舗セレクトボックスを初期化
    '  ↓店舗セレクトボックス初期化完了後
    '・店舗セレクト変更時処理を起動
    '%>
    $("#idChikuSelector, #idGyotaiSelector").on("change", function() {
        <%'afAjaxWaitShow(); ※チカチカするので封印'%>
        csConsoleLog("#idChikuSelector, #idGyotaiSelector : onchange");
        apDeferred_Tenpo()
        .then(function(){$apselTenpo.change()});
    });
    <% End If %>
    <% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
    <%'
    '・企業セレクトボックスの変更時
    '  ↓
    '・地区＆業態＆科目＆食材大中分類セレクトボックスを初期化
    '  ↓上記のうち地区＆業態セレクトボックス初期化完了後
    '・店舗セレクトボックスを初期化
    '  ↓店舗セレクトボックス初期化完了後
    '・店舗セレクト変更時処理を起動
    '%>
    $("#idKigyoSelector").on("change", function() {
        <%'afAjaxWaitShow(); ※チカチカするので封印'%>
        csConsoleLog("#idKigyoSelector : onchange");
        $.when(
             apDeferred_Kamoku()
            ,apDeferred_DaiChuBunrui()
            ,$.when(apDeferred_Chiku(), apDeferred_Gyotai())
              .then(apDeferred_Tenpo)
              .then(function(){$apselTenpo.change()})
        );
    });    
    <% End If %>
    
    
    <%'
    '--------------------------------------------------------
    ' 検索レイヤ(deferred版)の表示用
    '--------------------------------------------------------
    %>
    <% If Trim(Session("wk_ComType")) <> CON_TENPO Then %>
    <%'・地区'%>
    $("#idChikuSearch").on("click", function () {
        csOpenSearchLayer(1, "chiku", "#idChikuSelector", "pkey", "name", xCriteriaFactory_with_kigyo, null, 350);
    });
    <%'・業態'%>
    $("#idGyotaiSearch").on("click", function () {
        csOpenSearchLayer(1, "gyotai", "#idGyotaiSelector", "pkey", "name", xCriteriaFactory_with_kigyo, null, 350);
    });
    <%'・店舗'%>
    $("#idTenpoSearch").on("click", function () {
        csOpenSearchLayer(1, "tenpo", "#idTenpoSelector", "index", "name", xCriteriaFactory_for_tenpo, null, 350);
    });
    <% End If %>
    <%'・部門'%>
    $("#idBumonSearch").on("click", function () {
        csOpenSearchLayer(1, "bumon", "#idBumonSelector", "codename", "name", xCriteriaFactory_for_bumon, null, 350);
    });
    <%'・仕入先'%>
    $("#idShiiresakiSearch").on("click", function () {
        csOpenSearchLayer(1, "shiiresaki", "#idShiiresakiSelector", "code", "name", xCriteriaFactory_for_shiiresaki, null, 350);
    });
    <%'・科目'%>
    $("#idKamokuSearch").on("click", function () {
        csOpenSearchLayer(1, "kamoku", "#idKamokuSelector", "pkey", "name", xCriteriaFactory_with_kigyo, null, 350);
    });
    <%'・食材大中分類'%>
    $("#idDaiChuBunruiSearch").on("click", function () {
        csOpenSearchLayer(1, "shokuzai_daichu_bunrui", "#idDaiChuBunruiSelector", "pkey", "name", xCriteriaFactory_with_kigyo, null, 350);
    });
    
    
    <%'
    '--------------------------------------------------------
    ' セレクトボックスの初期化
    '--------------------------------------------------------
    %>
    <%'
    '・企業セレクトボックスがある場合
    '  →・企業セレクトボックスを初期化
    '      ↓企業セレクトボックス初期化完了後
    '    ・地区＆業態＆科目＆食材大中分類セレクトボックスを初期化
    '      ↓地区＆業態セレクトボックス初期化完了後
    '    ・店舗セレクトボックスを初期化
    '      ↓店舗セレクトボックス初期化完了後
    '    ・部門＆仕入先セレクトボックスボックスを初期化
    '      ↓部門＆仕入先セレクトボックス初期化完了後
    '    ・初期化処理完了フラグを立てる
    '      ↓
    '    ・ajaxWait画面非表示化
    '
    '・企業セレクトボックスがない場合
    '  →・地区＆業態＆科目＆食材大中分類セレクトボックスを初期化
    '      ↓地区＆業態セレクトボックス初期化完了後
    '    ・店舗セレクトボックスを初期化
    '      ↓店舗セレクトボックス初期化完了後
    '    ・部門＆仕入先セレクトボックスボックスを初期化
    '      ↓部門＆仕入先セレクトボックス初期化完了後
    '    ・初期化処理完了フラグを立てる
    '      ↓
    '    ・ajaxWait画面非表示化
    '
    '・企業＆地区＆業態＆店舗セレクトボックスがない場合
    '  →・部門＆仕入先＆科目＆食材大中分類セレクトボックスを初期化
    '      ↓一通りセレクトボックス初期化完了後
    '    ・初期化処理完了フラグを立てる
    '      ↓
    '    ・ajaxWait画面非表示化
    '%>
    agSelectboxDeferred_Initialized = false;
    <% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
    apDeferred_Kigyo()
    .then(function() {
        return $.when(
             apDeferred_Kamoku()
            ,apDeferred_DaiChuBunrui()
            ,$.when(apDeferred_Chiku(), apDeferred_Gyotai())
              .then(apDeferred_Tenpo)
              .then(function() {
                return $.when(apDeferred_Bumon(), apDeferred_Shiiresaki());
              })
              .then(function(){
                agSelectboxDeferred_Initialized = true;
                csConsoleLog("selectbox : Initialized");
                afAjaxWaitHide();
              })
        );
    });
    <% ElseIf Trim(Session("wk_ComType")) <> CON_TENPO Then %>
    $.when(
         apDeferred_Kamoku()
        ,apDeferred_DaiChuBunrui()
        ,$.when(apDeferred_Chiku(), apDeferred_Gyotai())
          .then(apDeferred_Tenpo)
          .then(function() {
            return $.when(apDeferred_Bumon(), apDeferred_Shiiresaki());
          })
          .then(function(){
            agSelectboxDeferred_Initialized = true;
            csConsoleLog("selectbox : Initialized");
            afAjaxWaitHide();
          })
    );
    <% Else %>
    $.when(
         apDeferred_Bumon()
        ,apDeferred_Shiiresaki()
        ,apDeferred_Kamoku()
        ,apDeferred_DaiChuBunrui()
    )
    .then(function(){
        agSelectboxDeferred_Initialized = true;
        csConsoleLog("selectbox : Initialized");
        afAjaxWaitHide();
    });
    <% End If%>
}


<%
'************************************************************************
'*	JS関数名    : asChangeTargetDateMethod
'*	機能概要    : 対象期間のラジオボタン変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asChangeTargetDateMethod() {
	var xTargetDateMethod = $("input[name=rdoDateMode]:checked").val();
	
	switch (xTargetDateMethod) {

	//【単日指定】
	case "1":
		$("#divDateFrom").show();
		$("#divDateTo").hide();
		break;
		
	//【範囲指定】
	case "2": 
		$("#divDateFrom").show();
		$("#divDateTo").show();
		break;
	}
}

<%'
'************************************************************************
'*  JS関数名    : asDownloadChk
'*  機能概要    : ダウンロードボタン押下時入力チェック処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) 検索条件追加対応 by 吉村
'************************************************************************
%>
function asDownloadChk() {
	<%'ダウンロードファイル名の入力チェック（空白は許可）'%>
	cfValidateSQL_ById("txtDLFileName");
	if ($("#txtDLFileName").val() != "") {
		<%'ダウンロードファイル名の入力チェック'%>
		cfValidateFileName_ById("txtDLFileName");
		if (!cfValidateLength_ById("txtDLFileName",50)) {
			$("#txtDLFileName").get()[0].focus();
			return false;
		}	
	}
	<%'日付チェック' %>
	var xDateFr;
	var xDateTo;
	var xDateHani;
	var $xFromY = $("#dateTargetDateFrom_Y");
	var $xFromM = $("#dateTargetDateFrom_M");
	var $xFromD = $("#dateTargetDateFrom_D");	
	var $xToY = $("#dateTargetDateTo_Y");
	var $xToM = $("#dateTargetDateTo_M");
	var $xToD = $("#dateTargetDateTo_D");
		
	xDateFr = $xFromY.val() + $xFromM.val() + $xFromD.val();
	xDateTo = $xToY.val() + $xToM.val() + $xToD.val();
	<%'出力対象日の必須チェック'%>
	if ($xFromY.val() == "") {
		alert("出力対象年を入力してください。")
		csFocus($xFromY);
		return false;
	}
	if ($("input[name=rdoDateMode]:checked").val() == 2) {
		if ($xToY.val() == "") {
			alert("出力対象年を入力してください。")
			csFocus($xToY);
			return false;		
		}
	}
	<%'出力対象日の入力チェック'%>
	if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
			return false;
		}
		if ($("input[name=rdoDateMode]:checked").val() == 2){
			if ($xToY.val() != "" && $xToM.val() != "" && $xToD.val() != "") {
				if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
					return false;
				}
				if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
					if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
						return false;
					}
				}
			}
		}
	}
		
	<%'セレクトボックスチェック' %>
	if (asCheckSearchConfig() == false) {
		return false;
	}
		
	<%'メニューコード・食材コードチェック' %>
	if (asCheckCodeConfig() == false) {
		return false;
	}
    <%'メーカー名（自社管理コード）(禁則チェック・全角文字チェック) %>
    var $xObj = $("#strJishaKanriKoumoku");
    if ($xObj.length > 0) {
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            return false;
        }
    }
    
    <%'実施日(日付妥当性チェック・日付大小比較チェック) %>
    $xFromY = $("#dateJisshiDateFrom_Y");
    $xFromM = $("#dateJisshiDateFrom_M");
    $xFromD = $("#dateJisshiDateFrom_D");
    $xToY = $("#dateJisshiDateTo_Y");
    $xToM = $("#dateJisshiDateTo_M");
    $xToD = $("#dateJisshiDateTo_D");
    if ($xFromY.length > 0) {
        if ($xFromY.val() != "" || $xFromM.val() != "" || $xFromD.val() != "") {
            if (!cfValidateIsDate_jQueryObj($xFromY,$xFromM,$xFromD)) {
                return false;
            }
        }
        if ($xToY.val() != "" || $xToM.val() != "" || $xToD.val() != "") {
            if (!cfValidateIsDate_jQueryObj($xToY,$xToM,$xToD)) {
                return false;
            }
        }
        if ($xFromY.val() != "" && $xToY.val() != "") {
            if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
                return false;
            }
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asSetSelectNameList
'*  機能概要    : セレクトボックス内テキスト取得処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function asSetSelectNameList(vSelList,vSelValue, vSelName) {

	var xSelectIdList;
	var xCount;
	xSelectIdList = $("select[name=" + vSelList + "]").val();
	if (xSelectIdList[0] == "0") {
		$("#" + vSelValue).val("選択無し");
	} else {
		$("#" + vSelValue).val($("select[name=" + vSelList +"] [value='" + xSelectIdList[0] + "']").text());
		if (xSelectIdList.length > 1) {
			xCount = xSelectIdList.length - 1;
			$("#" + vSelValue).val($("#" + vSelValue).val() + "　他" + xCount + vSelName);
		}
		switch (vSelList) {
		case "selTenpo":
			if ($("*[name=chkSelectTenpo_Reverse]:checked").val() == 1) {
				$("#" + vSelValue).val($("#" + vSelValue).val() + "　以外");
			}
			break;
		}		
	}	
}



<%
'************************************************************************
'*  JS関数名    : asChangeDownloadPattern
'*  機能概要    : ダウンロードパターン変更時処理
'*  引数        : vPatternCd : ﾊﾟﾀｰﾝCD
'*  備考        : 無し
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'************************************************************************
%>
function asChangeDownloadPattern(vPatternCd) {
	
    if($("*[name=rdoDateType]:checked").val() - 0 === 4){
        //対象日付で「使用日」を選択していた場合、選択値は「仕入日」に戻す
        $('input:radio[name="rdoDateType"]').val([2]);
    }

	var xDataMap = {
			intPatternCd	: vPatternCd	
		,	intPatternCd_Idx: $("#selDownLoadPattern").prop("selectedIndex")
		,	strKitenDay		: "<%=apstrKitenDay %>"
        ,   hidDateType     : $("*[name=rdoDateType]:checked").val()
        ,   hidDateKbn      : $("*[name=rdoDateMode]:checked").val()
        ,   hidDLTargetDateFrom : $("#dateTargetDateFrom_Y").val() + "/" + $("#dateTargetDateFrom_M").val() + "/" + $("#dateTargetDateFrom_D").val()
        ,   hidDLTargetDateTo   : $("#dateTargetDateTo_Y").val() + "/" + $("#dateTargetDateTo_M").val() + "/" + $("#dateTargetDateTo_D").val()
	}
	asDebugShowMap(xDataMap, "asMeisaiSearch");
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	$("#divMeisai").load
		(  "../tsf170/meisai_ajax_redisplay.asp"
		  , xDataMap
		  , function(text, status) {asChangeDownloadPattern_CallBack(text, status);}
		);
}

function asChangeDownloadPattern_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			asInitialize(false);
			<%'明細Div・コマンドボタンを表示 '%>		
			$("#divMeisai").show();
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			//afShowMessage("");
			break;
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
			<%' データ無し '%>
			afShowMessage("<%= MSG_INF007 %>");
			break;
		default:
			<%' エラー '%>
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupKoumokuSelectLayer
'*  機能概要    : 出力項目選択レイヤ表示(ajax)
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 15.8.7    出力項目選択レイヤ追加 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) ダウンロード実行履歴追加・ダウンロード実行画面の廃止 by 吉村
'************************************************************************
%>
function asOpenPopupKoumokuSelectLayer() {

	var xDLTargetDateFrom;
	var xDLTargetDateTo;

	if (asDownloadChk() == false) {
		return false;
	}
	$("#hidDLPatternName").val($("#selDownLoadPattern option:selected").text());


	$("#hidPressFormatName").val($("#lblPressFormat_" + $("*[name=rdoPressFormat]:checked").val()).text());
	$("#hidDateType").val($("#lblDateType_" + $("*[name=rdoDateType]:checked").val()).text());
	<%'対象期間取得'%>
	switch ($("*[name=rdoDateMode]:checked").val()) {
	case "1":
		xDLTargetDateFrom = $("#dateTargetDateFrom_Y").val() + "/" + $("#dateTargetDateFrom_M").val() + "/" + $("#dateTargetDateFrom_D").val()
		$("#hidDLTargetDate").val(xDLTargetDateFrom);
		$("#hidDLTargetDateFrom").val(xDLTargetDateFrom);
		break;
	case "2":
		xDLTargetDateFrom = $("#dateTargetDateFrom_Y").val() + "/" + $("#dateTargetDateFrom_M").val() + "/" + $("#dateTargetDateFrom_D").val();
		xDLTargetDateTo = $("#dateTargetDateTo_Y").val() + "/" + $("#dateTargetDateTo_M").val() + "/" + $("#dateTargetDateTo_D").val();
		$("#hidDLTargetDate").val(xDLTargetDateFrom + "～" + xDLTargetDateTo);
		$("#hidDLTargetDateFrom").val(xDLTargetDateFrom);
		$("#hidDLTargetDateTo").val(xDLTargetDateTo);
		break;
	}

	$("#hidKigyoSelect").val($("*[name=selKigyo] [value= '"+ $("#idKigyoSelector").val() +"']").text());
	$("#hidDenpyoKbn").val($("#lblDenpyoKbn_" + $("*[name=rdoDenpyoKbn]:checked").val()).text());
	if ($("#hidComType").val() != "<%=CON_TENPO %>") {
		asSetSelectNameList("selChiku","hidChikuSelect","地区");
		asSetSelectNameList("selGyotai","hidGyotaiSelect","業態");
		asSetSelectNameList("selTenpo","hidTenpoSelect","店舗");
	}
	asSetSelectNameList("selShiiresaki","hidShiiresakiSelect","仕入先");
	asSetSelectNameList("selBumon","hidBumonSelect","部門");
	asSetSelectNameList("selKamoku","hidKamokuSelect","科目");
	
	asSetSelectNameList("idDaiChuBunruiSelector","hidDaiChuBunruiSelect","分類");
	<%'食材コード取得'%>
	switch ($("*[name=rdoShokuzaiCodeSitei]:checked").val()) {
	case "1":
		if ($("#txtShokuzaiCodeFrom").val() == "") {
			$("#hidShokuzaiCode").val("指定なし");
		} else {
			$("#hidShokuzaiCode").val($("#txtShokuzaiCodeFrom").val());
		}
		break;
	case "2":
		if ($("#txtShokuzaiCodeMulti").val() == "") {
			$("#hidShokuzaiCode").val("指定なし");
		} else {
			$("#hidShokuzaiCode").val($("#txtShokuzaiCodeMulti").val());
		}
		break;
	case "3":
		if ($("#txtShokuzaiCodeFrom").val() == "") {
			$("#hidShokuzaiCode").val("指定なし");
		} else {
			$("#hidShokuzaiCode").val($("#txtShokuzaiCodeFrom").val() + "から始まる食材コード");
		}		
		break;
	case "4":
		if ($("#txtShokuzaiCodeFrom").val() == "" && $("#txtShokuzaiCodeTo").val() == "") {
			$("#hidShokuzaiCode").val("指定なし");
		} else {
			$("#hidShokuzaiCode").val($("#txtShokuzaiCodeFrom").val() + "～" + $("#txtShokuzaiCodeTo").val());
		}
		break;
	}	

	if ($("#txtShokuzaiName").val() == "") {
		$("#hidShokuzaiName").val("指定なし");
	} else {
		$("#hidShokuzaiName").val($("#txtShokuzaiName").val());
	}	
	$("#hidHanSeihinKbn").val($("#lblHanSeihinKbn_" + $("*[name=rdoHanSeihinKubun]:checked").val()).text());	
	
	//出力項目選択レイヤを開く

	<%' レイヤ非表示化 '%>
	$("#idKoumokuSelectLayer").hide();

	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asOpenPopupKoumokuSelectLayer");
	<%' 明細Divをクリア '%>
	$("#idKoumokuSelectLayerMeisai").html("");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idKoumokuSelectLayerMeisai").load
		(  "../tsf170/koumokuSelect_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupKoumokuSelectLayer_CallBack(text, status);}
		);
}

function asOpenPopupKoumokuSelectLayer_CallBack (text, status) {

	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status == "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idKoumokuSelectLayer");
		
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();

}


<%'
'************************************************************************
'*  JS関数名    : asOpenPopupDownloadExecuteHistory
'*  機能概要    : ダウンロード実行履歴レイヤ表示(ajax)
'*  引数        : vstrShoriId : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.6.15   No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupDownloadExecuteHistory(vstrShoriId) {
    var xstrShoriId = vstrShoriId ? vstrShoriId : "0";
    <%'レイヤを非表示化'%>
    $("#idKoumokuSelectLayer").hide();
    $("#divDownloadExecuteHistoryLayer").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {
         strLogName : "<% cwStr(apstrLogName) %>"
        ,intFcMode  : $("#idSelect_Common_Mode").val()
        ,strShoriId : xstrShoriId
    }
    if (xstrShoriId == "0") {
        <%' レイヤ明細Divをクリア '%>
        $("#idDownloadExecuteHistoryMeisai").html("");
    }
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#idDownloadExecuteHistoryMeisai"
        ,name       : "asOpenPopupDownloadExecuteHistory"
        ,url        : "../tsf170/downloadExecuteHistory_layer_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% Response.Write SESSION("PROCID") %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            <%' レイヤーを表示 '%>
            afShowLayer("divDownloadExecuteHistoryLayer");
            var xReloadShoriId = $("#hidDownloadExecuteHistoryLayer_ReloadShoriId").val();
            if (xReloadShoriId != "0") {
                <%' 5秒後にリロード '%>
                setTimeout(function(){
                    if ($("#divDownloadExecuteHistoryLayer").css("display") == "block") {
                        asOpenPopupDownloadExecuteHistory(xReloadShoriId);
                    }
                }, 5000);
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asDownloadFile_DownloadExecuteHistoryLayer
'*  機能概要    : ダウンロード実行履歴レイヤでのダウンロード処理
'*  引数        : vstrShoriId : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.6.15   No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'************************************************************************
%>
function asDownloadFile_DownloadExecuteHistoryLayer(vstrShoriId) {
    frmDownload_DownloadExecuteHistoryLayer.strShoriId.value = vstrShoriId;
    frmDownload_DownloadExecuteHistoryLayer.submit();
}
// -->
</script>
<%
End Sub
%>
