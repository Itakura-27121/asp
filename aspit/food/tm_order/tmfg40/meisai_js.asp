<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	Select Case apstrWkComType
	Case CON_HONBU
		'業態セレクトボックスを利用
		Call csIncludeGyotaiSelectHeader_Param("strGyotaiCd", apblnConst_DebugMode)
		'地区セレクトボックスを利用
		Call csIncludeChikuSelectHeader_Param("strChikuCd", apblnConst_DebugMode)
		'食材検索レイヤーを利用
		Call csIncludeKigyoShokuzaiSearchHeader_Param(False, apblnConst_DebugMode)
	
	Case CON_TENPO
		'食材検索レイヤーを利用
		Call csIncludeKigyoShokuzaiSearchHeader_Param(False, apblnConst_DebugMode)
	
	Case CON_SIIRE
		'企業セレクトを使用
		Call csIncludeKigyoSelectHeader_Shiiresaki("lngKigyoCd", apblnConst_DebugMode)
		'企業検索レイヤーを利用
		Call csIncludeKigyoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
		'食材検索レイヤーを利用
		Call csIncludeKigyoShokuzaiSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
	End Select
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;
var apKijunDate;
var apMeisaiDate;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apKensakuParameter.addCookieDef("intDisplayCount");
	apMeisaiParameter = cfCreateParameterObj();
	<%'DateObj取得 '%>
	apKijunDate = cfCreateDateObj("dateKijunDate", "基準日");
	apKijunDate.minYear = "<% = P_CON_MIN_YEAR %>";
	apKijunDate.maxYear = "<% = P_CON_MAX_YEAR %>";
	apKijunDate.top = "180px";
	apKijunDate.left = "340px";
	apMeisaiDate = cfCreateDateObj("dateMeisaiDate", "取扱終了日");
	apMeisaiDate.minYear = "<% = P_CON_MIN_YEAR %>";
	apMeisaiDate.maxYear = "<% = P_CON_MAX_YEAR %>";
	apMeisaiDate.top = "80px";
	apMeisaiDate.left = "500px";
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	<%'『検索実行』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'クッキー値保存 '%>
				apKensakuParameter.saveCookie();
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput()) {
					break;
				}
				
				<%'検索実行 '%>
				asMeisaiSearch();
				break;
			case "imgCmdUpdate":	<%'『更新』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力値を検証する '%>
				if (!afValidateInput_MeisaiSearch()) {
					break;
				}
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'明細更新実行 '%>
				asUpdate_Meisai();
				break;
			case "imgKijunDate_Calender":	<%' 『取扱基準日』（カレンダー） '%>
				apKijunDate.showCalendar();
				break;
			case "imgMeisaiDate_Calender":	<%' 『取扱終了日』（カレンダー） '%>
				apMeisaiDate.showCalendar();
				break;
			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	})
	<%'カレンダーの設定'%>
	$("#dateKijunDate_Y, #dateKijunDate_M, #dateKijunDate_D").change(apKijunDate.setWeekName);
	<%'コード・指定方法'%>
	$("input[name=intTenpoCodeMethod]").click(asChangeTenpoCodeShiteiMethod);
	<%'絞込条件（オーダーブック店舗）'%>
	$("#blnIncludeTenpoOrderbook").click(asChangeIncludeTenpoOrderbook);
	
	<%'表示初期化処理'%>
	asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		frmKensaku.reset();
	}
	<%'クッキー値の適用 '%>
	$("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% = apintDisplayCount %>));
	<%'表示制御 '%>
	asChangeTenpoCodeShiteiMethod();
	apKijunDate.setWeekName();
	asChangeIncludeTenpoOrderbook();
	asToggleDivKensaku(true);
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdSearch]").show();
		
		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
%>
function afValidateInput(){
	
	<%'食材指定：必須チェック'%>
	if ($("#strKigyoShokuzaiCd").val() == "") {
		alert("食材を選択してください");
		return false;
	}

	<%'基準日：日付妥当性チェック '%>
	var $xDateY = $("#dateKijunDate_Y");
	var $xDateM = $("#dateKijunDate_M");
	var $xDateD = $("#dateKijunDate_D");
	if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
		return false;
	}

	<% If apstrWkComType = CON_HONBU Then %>
	<%'業態名：必須チェック '%>
	if ($("#strGyotaiCd").val() == null) {
		alert("業態名を選択してください");
		return false;
	}
	<%'地区名：必須チェック '%>
	if ($("#strChikuCd").val() == null) {
		alert("地区名を選択してください");
		return false;
	}
	<% End If %>
	<% If apstrWkComType <> CON_TENPO Then %>
	<%'店舗コード：数値チェック(4,0)・大小比較チェック '%>
	var $xObj;
	var $xObj2;
	var xMethod = $("#frmKensaku input[name=intTenpoCodeMethod]:checked").val();
	switch(xMethod) {
	case "<% = G_CON_SHITEI_METHOD_RANGE %>":
	case "<% = G_CON_SHITEI_METHOD_VALUE %>":
	case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
		$xObj = $("#strTenpoCodeFrom");
		$xObj2 = $("#strTenpoCodeTo");
		cfValidateSQL_jQueryObj($xObj);
		if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
			return false;
		}
		if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
			cfValidateSQL_jQueryObj($xObj2);
			if (!cfValidateIsNumeric2_jQueryObj($xObj2, 4, 0)) {
				return false;
			}
			if ($xObj.val() != "" && $xObj2.val() != "") {
				if ($xObj.val() > $xObj2.val()) {
					alert("コードの範囲指定が誤っています");
					$xObj.focus();
					return false;
				}
			}
		} else {
			$xObj2.val("");
		}
		break;
	case "<% = G_CON_SHITEI_METHOD_MULTIPLE %>":
		$xObj = $("#strTenpoCode");
		$xObj2 = $("#strTenpoCodeTemp");
		cfValidateSQL_jQueryObj($xObj);
		cfConvertToHankaku_jQueryObj($xObj);
		<%'空白削除・配列に分解'%>
		var xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
		xArray = _.filter(xArray, function(str) {return (str != "")});
		$xObj.val(xArray.join("\n"));
		for (var xIdx in xArray) {
			var xTempValue = xArray[xIdx].trim();
			if (xTempValue != "") {
				$xObj2.val(xTempValue);
				if (!cfValidateIsNumeric2_jQueryObj($xObj2, 4, 0)) {
					$xObj.focus();
					return false;
				}
			} else {
				xArray.splice(xIdx, 1);
			}
		}
		if (xArray.length > <% = P_CON_MAX_CODE_MULTIPLE %>) {
			alert("<% = P_CON_MAX_CODE_MULTIPLE %>件まで指定可能です");
			$xObj.focus();
			return false;
		}
		$xObj.val(xArray.join("\n"));
		break;
	}
	<%'店舗名称：禁則チェック・全角文字数チェック(50) '%>
	$xObj = $("#strTenpoName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
		return false;
	}	
	<% End If %>
	return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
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
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	<%'画像を変更 '%>
	if (vFlg) {
		$("#idSearchLayer").attr("title","検索条件を閉じる")
						   .attr("alt","検索条件を閉じる")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
						   
	} else {
		$("#idSearchLayer").attr("title","検索条件を開く")
						   .attr("alt","検索条件を開く")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>");
	}
}
<%'
'************************************************************************
'*  JS関数名    : asChangeTenpoCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
%>
function asChangeTenpoCodeShiteiMethod() {
	var xTenpoCodeShiteiMethod = $("input[name=intTenpoCodeMethod]:checked").val();
	switch (xTenpoCodeShiteiMethod) {
	case "<%=G_CON_SHITEI_METHOD_VALUE%>":
	case "<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
		//値指定 or 前方一致
		$("#strTenpoCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strTenpoCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#strTenpoCode").prop("disabled", true).addClass("txtDisabled");
		$("#idTenpoCodeTextArea").hide();
		$("#idTenpoCodeText").show();
		break;
	case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
		//複数指定
		$("#strTenpoCodeFrom").prop("disabled", true).addClass("txtDisabled");
		$("#strTenpoCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#strTenpoCode").prop("disabled", false).removeClass("txtDisabled");
		$("#idTenpoCodeText").hide();
		$("#idTenpoCodeTextArea").show();
		break;
	case "<%=G_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#strTenpoCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strTenpoCodeTo").prop("disabled", false).removeClass("txtDisabled");
		$("#strTenpoCode").prop("disabled", true).addClass("txtDisabled");
		$("#idTenpoCodeTextArea").hide();
		$("#idTenpoCodeText").show();
		break;
	}
}

<%'
'************************************************************************
'*  JS関数名    : asChangeIncludeTenpoOrderbook
'*  機能概要    : 絞込条件（オーダーブック店舗）の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
%>
function asChangeIncludeTenpoOrderbook() {
	<% If apblnEnabledOBKubun Then %>
	$("input[name=intOrderbookKubun]").prop("disabled", !$("#blnIncludeTenpoOrderbook").prop("checked"));
	<% End If %>
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
%>
function asMeisaiSearch() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmfg40/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			<%'明細Div・コマンドボタンを表示 '%>
			$("#divMeisai").show();
			$("img[name=imgCmdUpdate]").show();
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("intCurrentPage");
			apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("hidCurrentPage");
			apMeisaiParameter.addFormDefById("hidMaxPage");
			apMeisaiParameter.addFormDefById("strSourceId");
			apMeisaiParameter.addFormDefById("hidKijunDate");
			apMeisaiParameter.addFormDefById("hidEnabledZaiko");
			apMeisaiParameter.addFormDefById("hidKigyoShokuzaiCd");
			apMeisaiParameter.addFormDefById("hidSortOrder");
			apMeisaiParameter.addFormDefById("hidKigyoCd");
			var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
				apMeisaiParameter.addFormDefById("lngKigyoCode_" + xIdx);
				apMeisaiParameter.addFormDefById("intTenpoCode_" + xIdx);
				apMeisaiParameter.addFormDefById("dateEndDate_Hacchu_Edit_" + xIdx);
				<% If apblnEnabledZaiko Then %>
				apMeisaiParameter.addFormDefById("dateEndDate_Zaiko_Edit_" + xIdx);
				<% End If %>
			}
			asConsoleLog("明細ParameterObjの初期化完了");
			<%'明細カレンダーの設定'%>
			$("#dateMeisaiDate_Y, #dateMeisaiDate_M, #dateMeisaiDate_D").change(apMeisaiDate.setWeekName);
			apMeisaiDate.setWeekName();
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
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
	<%'明細入力チェック処理なし'%>
	return true;
}
<%
'************************************************************************
'*  JS関数名    : asSetEndDate
'*  機能概要    : 取扱終了日の設定
'*  引数        : vObj : 押下ボタンオブジェクト
'*              : vIdx : INDEX
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
%>
function asSetEndDate(vObj, vIdx) {
	var xstrDate = "9999/99/99";
	var $xDateY = $("#dateMeisaiDate_Y");
	var $xDateM = $("#dateMeisaiDate_M");
	var $xDateD = $("#dateMeisaiDate_D");
	var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
	var xType;
	var xAll;
	var xArrayIdx = [];
	var xIdx;
	switch (vObj.name) {
	case "imgAllSetting_Hacchu":
		xType = "Hacchu"
		xAll = true;
		for (xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
			xArrayIdx.push(xIdx);
		}
		break;
	case "imgSettingEndDate_Hacchu_Set":
		xType = "Hacchu"
		xAll = false;
		xArrayIdx.push(vIdx);
		break;
	case "imgAllSetting_Zaiko":
		xType = "Zaiko"
		xAll = true;
		for (xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
			xArrayIdx.push(xIdx);
		}
		break;
	case "imgSettingEndDate_Zaiko_Set":
		xType = "Zaiko"
		xAll = false;
		xArrayIdx.push(vIdx);
		break;
	}
	<%'取扱終了日：日付妥当性チェック・大小比較チェック'%>
	if (cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
		xstrDate = $xDateY.val() + "/" + $xDateM.val() + "/" + $xDateD.val();
	} else {
		return;
	}
	var xRequireConfirm = false;
	var xMessage = ""
	for (var i in xArrayIdx) {
		xIdx = xArrayIdx[i];
		if (xAll && xType === "Hacchu" && $("#dateEndDate_Hacchu_Edit_" + xIdx).val() !== "") {
			continue;
		}
		if (xAll && xType === "Zaiko" && $("#dateEndDate_Zaiko_Edit_" + xIdx).val() !== "") {
			continue;
		}
        switch (xType) {
		case "Hacchu":
		    if (xstrDate > $("#dateEndDate_Shokuzai_" + xIdx).val()) {
			    alert("「取扱終了日（食材マスタ）」より未来の日付です");
			    return;
		    }
		    if (xstrDate > $("#dateEndDate_TenpoShiire_" + xIdx).val()) {
			    if (xAll) {
				    alert($("#tdTenpoName_" + xIdx).text() + "の「取引終了日（店舗仕入先マスタ）」より未来の日付です");
			    } else {
				    alert("「取引終了日（店舗仕入先マスタ）」より未来の日付です");
			    }
			    return;
		    }
		    break;
		case "Zaiko":
			<% If apstrWkComType = CON_TENPO Then %>
	        if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() === "" && $("#dateEndDate_Shokuzai_" + xIdx).val() === "9999/99/99" && $("#dateEndDate_TenpoShiire_" + xIdx).val() === "9999/99/99"){
	            alert("取扱終了日（発注・仕入）、取扱終了日(食材ﾏｽﾀ)、取引終了日(店舗仕入先ﾏｽﾀ)が設定されていないため、在庫の取扱終了日は設定できません");
	            return;
		    } else {
		        var xMinDate
		        if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() != ""){
		            xMinDate = $("#dateEndDate_Hacchu_Edit_" + xIdx).val();
		        } else {
		            if ($("#dateEndDate_Shokuzai_" + xIdx).val() < $("#dateEndDate_TenpoShiire_" + xIdx).val()){
		                xMinDate = $("#dateEndDate_Shokuzai_" + xIdx).val();
		            } else {
		                xMinDate = $("#dateEndDate_TenpoShiire_" + xIdx).val();
		            }
		        }
		        if (xstrDate < xMinDate) {
		            alert("取扱終了日（発注・仕入）、取扱終了日(食材ﾏｽﾀ)、取引終了日(店舗仕入先ﾏｽﾀ)のいずれかより未来の日付を指定してください")
		            return;
		        }
		    }
			<% End If %>
		}
	}
	for (var i in xArrayIdx) {
		xIdx = xArrayIdx[i];
		if (xAll && xType === "Hacchu" && $("#dateEndDate_Hacchu_Edit_" + xIdx).val() !== "") {
			continue;
		}
		if (xAll && xType === "Zaiko" && $("#dateEndDate_Zaiko_Edit_" + xIdx).val() !== "") {
			continue;
		}	
	
		<% If apblnEnabledZaiko Then '発注＞在庫はNG' %>
		switch (xType) {
		case "Hacchu":
			if (xstrDate > $("#dateEndDate_Zaiko_Edit_" + xIdx).val() && $("#dateEndDate_Zaiko_Edit_" + xIdx).val() != "") {
			    switch (vObj.name) {
	            case "imgAllSetting_Hacchu":
		            xMessage = "取扱終了日（在庫）より未来の日付となる行があります。取扱終了日（在庫）も変更しますか？";
		            break;
		        case "imgSettingEndDate_Hacchu_Set":
		            xMessage = "取扱終了日（在庫）より未来の日付です。取扱終了日（在庫）も変更しますか？";
		            break;
				}
			}
			break;
		case "Zaiko":
			if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() === "" && $("#dateEndDate_Shokuzai_" + xIdx).val() === "9999/99/99" && $("#dateEndDate_TenpoShiire_" + xIdx).val() === "9999/99/99"){
			    switch (vObj.name) {
	            case "imgAllSetting_Zaiko":
		            xMessage = "取扱終了日（発注・仕入）が未設定、または取扱終了日（発注仕入）より過去の日付となる行があります。取扱終了日（発注・仕入）も変更しますか？";
		            break;
		        case "imgSettingEndDate_Zaiko_Set":
		            xMessage = "取扱終了日（発注・仕入）が設定されていません。取扱終了日（発注・仕入）も設定しますか？";
		            break;
				}
			}
			if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() != "" && xstrDate < $("#dateEndDate_Hacchu_Edit_" + xIdx).val()){
			    switch (vObj.name) {
	            case "imgAllSetting_Zaiko":
		            xMessage = "取扱終了日（発注・仕入）が未設定、または取扱終了日（発注仕入）より過去の日付となる行があります。取扱終了日（発注・仕入）も変更しますか？";
		            break;
		        case "imgSettingEndDate_Zaiko_Set":
		            xMessage = "取扱終了日（発注・仕入）より過去の日付です。取扱終了日（発注・仕入）も変更しますか？";
		            break;
				}
			}
			break;
		}
		<% End If %>
	}
	
	<%'確認メッセージ'%>
	if (xMessage != ""){
	    if (!confirm(xMessage)) return;
	}
	
	<%'設定処理'%>
	for (var i in xArrayIdx) {
		xIdx = xArrayIdx[i];
		var xSet_Hacchu = false;
		var xSet_Zaiko = false;
		switch (xType) {
		case "Hacchu":
			if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() === "") {
				xSet_Hacchu = true;
				<% If apblnEnabledZaiko Then %>
				if (xstrDate > $("#dateEndDate_Zaiko_Edit_" + xIdx).val() && $("#dateEndDate_Zaiko_Edit_" + xIdx).val() != "") {
					xSet_Zaiko = true;
				}
				<% End If %>
			}
			break;
		case "Zaiko":
			if ($("#dateEndDate_Zaiko_Edit_" + xIdx).val() === "") {
				xSet_Zaiko = true;
				if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() === "" && $("#dateEndDate_Shokuzai_" + xIdx).val() === "9999/99/99" && $("#dateEndDate_TenpoShiire_" + xIdx).val() === "9999/99/99"){
					xSet_Hacchu = true;
				}
				if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() != "" && xstrDate < $("#dateEndDate_Hacchu_Edit_" + xIdx).val()){
					xSet_Hacchu = true;
				}				
			}
			break;
		}
		if (xSet_Hacchu) {
			$("#dateEndDate_Hacchu_Edit_" + xIdx).val(xstrDate);
			$("#lblEndDate_Hacchu_" + xIdx).text(xstrDate);
			$("#imgSettingEndDate_Hacchu_Set_" + xIdx).hide();
			$("#imgSettingEndDate_Hacchu_Clear_" + xIdx).show();
			$("#tdEndDate_Hacchu_" + xIdx).toggleClass("cell_field_orange", (xstrDate != $("#dateEndDate_Hacchu_" + xIdx).val()));
		}
		if (xSet_Zaiko) {
			$("#dateEndDate_Zaiko_Edit_" + xIdx).val(xstrDate);
			$("#lblEndDate_Zaiko_" + xIdx).text(xstrDate);
			$("#imgSettingEndDate_Zaiko_Set_" + xIdx).hide();
			$("#imgSettingEndDate_Zaiko_Clear_" + xIdx).show();
			$("#tdEndDate_Zaiko_" + xIdx).toggleClass("cell_field_orange", (xstrDate != $("#dateEndDate_Zaiko_" + xIdx).val()));
		}
	}
}
<%
'************************************************************************
'*  JS関数名    : asClearEndDate
'*  機能概要    : 取扱終了日のクリア
'*  引数        : vObj : 押下ボタンオブジェクト
'*              : vIdx : INDEX
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
%>
function asClearEndDate(vObj, vIdx) {
	var xFallThrough = false;
	switch (vObj.name) {
	case "imgSettingEndDate_Hacchu_Clear":
		if (!confirm("設定された日付をクリアしてよいですか？")) return;
		<% If apblnEnabledZaiko Then %>
		var xMinDate
        if ($("#dateEndDate_Shokuzai_" + vIdx).val() < $("#dateEndDate_TenpoShiire_" + vIdx).val()){
            xMinDate = $("#dateEndDate_Shokuzai_" + vIdx).val();
        } else {
            xMinDate = $("#dateEndDate_TenpoShiire_" + vIdx).val();
        }	
		if ($("#dateEndDate_Zaiko_Edit_" + vIdx).val() != "" && $("#dateEndDate_Zaiko_Edit_" + vIdx).val() < xMinDate) {
			if (!confirm("取扱終了日（在庫）が設定されています。取扱終了日（在庫）もクリアしますか？")) return;
			xFallThrough = true;
		}
		<% End If %>
		$("#dateEndDate_Hacchu_Edit_" + vIdx).val("");
		$("#lblEndDate_Hacchu_" + vIdx).text("");
		$("#imgSettingEndDate_Hacchu_Set_" + vIdx).show();
		$("#imgSettingEndDate_Hacchu_Clear_" + vIdx).hide();
		$("#tdEndDate_Hacchu_" + vIdx).toggleClass("cell_field_orange", ("" != $("#dateEndDate_Hacchu_" + vIdx).val()));
		if (!xFallThrough) {
			break;
		}
	case "imgSettingEndDate_Zaiko_Clear":
		if (!xFallThrough) {
			if (!confirm("設定された日付をクリアしてよいですか？")) return;
		}
		$("#dateEndDate_Zaiko_Edit_" + vIdx).val("");
		$("#lblEndDate_Zaiko_" + vIdx).text("");
		$("#imgSettingEndDate_Zaiko_Set_" + vIdx).show();
		$("#imgSettingEndDate_Zaiko_Clear_" + vIdx).hide();
		$("#tdEndDate_Zaiko_" + vIdx).toggleClass("cell_field_orange", ("" != $("#dateEndDate_Zaiko_" + vIdx).val()));
		break;
	}
}
<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
	<%'入力値を検証する '%>
	if (!afValidateInput_MeisaiSearch()) {
		return;
	}
	if (vObj != undefined) {
		$("#strSourceId").val(vObj.id);
		switch (vObj.id) {
		case "imgPagePrev2_MeisaiSearch":	<%'先頭ページに戻る'%>
			$("#hidCurrentPage").val(1);
			break;
		case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
			break;
		case "intCurrentPage":				<%'指定ページへ移動'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val());
			break;
		case "imgPageNext_MeisaiSearch":	<%'次ページに進む'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 0 + 1);
			break;
		case "imgPageNext2_MeisaiSearch":	<%'最終ページに進む'%>
			$("#hidCurrentPage").val($("#hidMaxPage").val());
			break;
		case "intMeisaiDisplayCount":		<%'表示件数変更'%>
			$("#hidCurrentPage").val(1);
			break;
		}
	}
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
	xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
	xDataMap["dateKijunDate"] = xDataMap["hidKijunDate"];
	xDataMap["blnEnabledZaiko"] = xDataMap["hidEnabledZaiko"];
	xDataMap["strKigyoShokuzaiCd"] = xDataMap["hidKigyoShokuzaiCd"];
	xDataMap["intSortOrder"] = xDataMap["hidSortOrder"];
	xDataMap["lngKigyoCd"] = xDataMap["hidKigyoCd"];
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmfg40/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}


<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
%>
function asUpdate_Meisai() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["blnEnabledZaiko"] = xDataMap["hidEnabledZaiko"];
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asUpdate_Meisai");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmfg40/meisai_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_Meisai_CallBack(text, status);}
		);
}
function asUpdate_Meisai_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			afShowMessage(xResult.strResultMessage);
		} catch (e) {
			afShowMessage("<%= MSG_ERR001%>");
			if (window.console) {
				window.console.log(e);
			}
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
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
