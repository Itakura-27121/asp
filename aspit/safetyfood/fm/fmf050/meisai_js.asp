<!-- Rev 14.7.3 meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 明細部javascript
'*  備考        :
'*  更新履歴    : Rev 14.7.3  新規作成 by 鶴田
'************************************************************************
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresakiSelectHeader_Param("strShiiresakiCd", apblnConst_DebugMode)
	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(True, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;
var apUpdateDateFrom;
var apUpdateDateTo;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apKensakuParameter.addCookieDef("intDisplayCount");
	apMeisaiParameter = cfCreateParameterObj();
	<%'DateObj取得 '%>
	apUpdateDateFrom = cfCreateDateObj("dateUpdateDateFrom", "更新日付(From)");
	apUpdateDateTo = cfCreateDateObj("dateUpdateDateTo", "更新日付(To)");
	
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
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput()) {
					break;
				}
				
				<%'クッキー値保存 '%>
				if (!asMeisaiSearch.alertOnce) {alert("【prototype】クッキー値保存を行います");} <%'← 後で消してください '%>
				apKensakuParameter.saveCookie();
				
				<%'検索実行 '%>
				if (!asMeisaiSearch.alertOnce) {alert("【prototype】検索処理(ajax)を起動します");} <%'← 後で消してください '%>
				asMeisaiSearch();
				break;
			case "imgCmdPreview0":	<%'『プレビュー・縦』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				<%'プレビュー実行 '%>
				if (!asPreview0.alertOnce) {alert("【prototype】プレビュー前処理(ajax)を起動します");} <%'← 後で消してください '%>
				asPreview0();
				break;
			case "imgCmdPreview1":	<%'『プレビュー・横』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				<%'プレビュー実行 '%>
				if (!asPreview1.alertOnce) {alert("【prototype】プレビュー前処理(ajax)を起動します");} <%'← 後で消してください '%>
				asPreview1();
				break;
			case "imgCmdInsert":	<%'『新規登録』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput()) {
					break;
				}
				
				<%'クッキー値保存 '%>
				if (!asOpenPopupInsertLayer.alertOnce) {alert("【prototype】クッキー値保存を行います");} <%'← 後で消してください '%>
				apKensakuParameter.saveCookie();
				
				<%'レイヤ表示 '%>
				if (!asOpenPopupInsertLayer.alertOnce) {alert("【prototype】レイヤ表示前処理(ajax)を起動します");} <%'← 後で消してください '%>
				asOpenPopupInsertLayer();
				break;
			case "imgCmdPattern":	<%'『ﾊﾟﾀｰﾝ設定』（コマンド） '%>
				alert("【prototype】画面遷移します（リロード用フォームをサブミット）");<%'← 後で消してください '%>
				<%'処理モードをセット '%>
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_PATTERN%>" );
				frmReload.submit();
				break;
			case "imgCmdSample":	<%'『サンプル』（コマンド） '%>
				alert("【prototype】画面遷移します（リロード用フォームをサブミット）");<%'← 後で消してください '%>
				<%'処理モードをセット '%>
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_SAMPLE%>" );
				frmReload.submit();
				break;
			case "imgCmdSample2":	<%'『サンプル２』（コマンド） '%>
				alert("【prototype】画面遷移します（リロード用フォームをサブミット）");<%'← 後で消してください '%>
				<%'処理モードをセット '%>
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_SAMPLE_2%>" );
				frmReload.submit();
				break;
			case "imgCmdUpload":	<%'『アップロード』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'アップロードレイヤ表示'%>
				asOpenPopupUploadLayer();
				break;
			case "imgCmdUpdateHistory":	<%'『アップロード履歴』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'アップロード履歴レイヤ表示'%>
				asOpenPopupUploadHistoryLayer();
				break;
			case "imgCmdDownload":	<%'『ダウンロード』（コマンド） '%>
				<%'ダウンロード処理 '%>
				if (!asDownloadMeisai.alertOnce) {alert("【prototype】ダウンロード処理を起動します");} <%'← 後で消してください '%>
				asDownloadMeisai();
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
			case "imgUpdateDateFrom_Calender":	<%' 『更新日付(From)』（カレンダー） '%>
				apUpdateDateFrom.showCalendar();
				break;
			case "imgUpdateDateTo_Calender":	<%' 『更新日付(To)』（カレンダー） '%>
				apUpdateDateTo.showCalendar();
				break;
			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});
	
	<%'コード・指定方法 '%>
	$("input[name=intPrototypeCodeShiteiMethod]").click(asChangePrototypeCodeShiteiMethod);
	<%'カレンダーの設定 '%>
	$("#dateUpdateDateFrom_Y, #dateUpdateDateFrom_M, #dateUpdateDateFrom_D").change(apUpdateDateFrom.setWeekName);
	$("#dateUpdateDateTo_Y, #dateUpdateDateTo_M, #dateUpdateDateTo_D").change(apUpdateDateTo.setWeekName);
	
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
'*  更新履歴    : Rev YY.M.D 新規作成 by----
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
	asChangePrototypeCodeShiteiMethod();
	apUpdateDateFrom.setWeekName();
	apUpdateDateTo.setWeekName();
	asToggleDivKensaku(true);
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		if (!asInitialize.alertOnce) {alert("【prototype】コマンドボタンの表示制御を行います");} <%'← 後で消してください '%>
		$("img[name=imgCmdSearch]").show();
		$("img[name=imgCmdPreview0]").show();
		$("img[name=imgCmdPreview1]").show();
		$("img[name=imgCmdInsert]").show();
		$("img[name=imgCmdPattern]").show();
		$("img[name=imgCmdSample]").show();
		$("img[name=imgCmdSample2]").show();
		$("img[name=imgCmdUpload]").show();
		$("img[name=imgCmdUpdateHistory]").show();
		
		<%'コマンド部の横幅調整 '%>
		if (!asInitialize.alertOnce) {alert("【prototype】コマンドボタン表示レイヤーの横幅調整を行います");} <%'← 後で消してください '%>
		csSetCommandWidth();
	}
	asInitialize.alertOnce = true;<%'← 後で消してください '%>
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function afValidateInput(){
	if (!afValidateInput.alertOnce) {alert("【prototype】検索条件の入力チェックを行います。common_t/js_check.jsの共通チェック処理を利用。");} <%'← 後で消してください '%>
	
	<%'コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
	var $xObj;
	var $xObj2;
	var xMethod = $("#frmKensaku input[name=intPrototypeCodeShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = G_CON_SHITEI_METHOD_RANGE %>":
	case "<% = G_CON_SHITEI_METHOD_VALUE %>":
	case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
		$xObj = $("#strPrototypeCodeFrom");
		$xObj2 = $("#strPrototypeCodeTo");
		cfValidateSQL_jQueryObj($xObj);
		if (!cfValidateIsCode_jQueryObj($xObj)) {
			return false;
		}
		if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
			return false;
		}
		if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
			cfValidateSQL_jQueryObj($xObj2);
			if (!cfValidateIsCode_jQueryObj($xObj2)) {
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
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
		$xObj = $("#strPrototypeCode");
		$xObj2 = $("#strPrototypeCodeTemp");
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
				if (!cfValidateIsCode_jQueryObj($xObj2)) {
					$xObj.focus();
					return false;
				}
				if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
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
	<%'名称：禁則チェック・全角文字数チェック(30) '%>
	$xObj = $("#strPrototypeName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
		return false;
	}
	<%'数量：必須チェック・数値チェック(8,0) '%>
	$xObj = $("#lngPrototypeAmount");
	if (!cfValidateIsBlank_jQueryObj($xObj, "数量")) {
		return false;
	}
	if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
		return false;
	}
	<%'更新日付：日付妥当性チェック・大小比較チェック '%>
	var $xFromY = $("#dateUpdateDateFrom_Y");
	var $xFromM = $("#dateUpdateDateFrom_M");
	var $xFromD = $("#dateUpdateDateFrom_D");
	var $xToY = $("#dateUpdateDateTo_Y");
	var $xToM = $("#dateUpdateDateTo_M");
	var $xToD = $("#dateUpdateDateTo_D");
	if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
			return false;
		}
	}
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
	afValidateInput.alertOnce = true;<%'← 後で消してください '%>
	return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asChangeKensakuDisplay() {
	if (!asChangeKensakuDisplay.alertOnce) {alert("【prototype】検索条件の表示を切り替えます");} <%'← 後で消してください '%>
	asToggleDivKensaku($("#divKensaku").css("display") !== "block");
	asChangeKensakuDisplay.alertOnce = true;<%'← 後で消してください '%>
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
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
'*  JS関数名    : asChangePrototypeCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asChangePrototypeCodeShiteiMethod() {
	var xPrototypeCodeShiteiMethod = $("input[name=intPrototypeCodeShiteiMethod]:checked").val();
	switch (xPrototypeCodeShiteiMethod) {
	case "<%=G_CON_SHITEI_METHOD_VALUE%>":
	case "<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
		//値指定 or 前方一致
		$("#strPrototypeCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strPrototypeCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#strPrototypeCode").prop("disabled", true).addClass("txtDisabled");
		$("#idPrototypeCodeTextArea").hide();
		$("#idPrototypeCodeText").show();
		break;
	case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
		//複数指定
		$("#strPrototypeCodeFrom").prop("disabled", true).addClass("txtDisabled");
		$("#strPrototypeCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#strPrototypeCode").prop("disabled", false).removeClass("txtDisabled");
		$("#idPrototypeCodeText").hide();
		$("#idPrototypeCodeTextArea").show();
		break;
	case "<%=G_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#strPrototypeCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strPrototypeCodeTo").prop("disabled", false).removeClass("txtDisabled");
		$("#strPrototypeCode").prop("disabled", true).addClass("txtDisabled");
		$("#idPrototypeCodeTextArea").hide();
		$("#idPrototypeCodeText").show();
		break;
	}
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asMeisaiSearch() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdDownload]").hide();
	<%' ajaxWait画像を表示 '%>
	if (!asMeisaiSearch.alertOnce) {alert("【prototype】ajax処理中のWait画像を表示します");} <%'← 後で消してください '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../prototype/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
	asMeisaiSearch.alertOnce = true;<%'← 後で消してください '%>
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
			$("img[name=imgCmdDownload]").show();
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
			var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
				apMeisaiParameter.addFormDefById("blnDeleteFlg_" + xIdx);
				apMeisaiParameter.addFormDefById("lngProtoTypeCode_" + xIdx);
				apMeisaiParameter.addFormDefById("strPrototypeName_" + xIdx);
				apMeisaiParameter.addFormDefById("intPrototypeKubun_" + xIdx + "_<%=0%>"); <%'ラジオボタンは同じnameのどれか１つのid'%>
				apMeisaiParameter.addFormDefById("lngPrototypeAmount_" + xIdx);
				apMeisaiParameter.addFormDefById("curPrototypeRate_" + xIdx);
				apMeisaiParameter.addFormDefById("strPrototypeFileName_" + xIdx);
			}
			asConsoleLog("明細ParameterObjの初期化完了");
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
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
	var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
	var $xObj;
	for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
		<%'名称：禁則チェック・全角文字数チェック(30) '%>
		$xObj = $("#strPrototypeName_" + xIdx);
		cfValidateSQL_jQueryObj($xObj);
		if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
			return false;
		}
		<%'数量：数値チェック(8,0) '%>
		$xObj = $("#lngPrototypeAmount_" + xIdx);
		if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
			return false;
		}
		<%'倍率：数値チェック(4,3) '%>
		$xObj = $("#curPrototypeRate_" + xIdx);
		if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 3)) {
			return false;
		}
		<%'ファイル名：ファイル名禁則チェック・半角文字数チェック(100) '%>
		$xObj = $("#strPrototypeFileName_" + xIdx);
		if (!cfValidateFileName_jQueryObj($xObj)) {
			return false;
		}
		if (!cfValidateHankakuLength_jQueryObj($xObj, 100)) {
			return false;
		}
	}
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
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
	$("img[name=imgCmdDownload]").hide();
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
	xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../prototype/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}



<%'
'************************************************************************
'*  JS関数名    : asDownloadMeisai
'*  機能概要    : ダウンロード処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asDownloadMeisai() {
	frmDownload.submit();
	asDownloadMeisai.alertOnce = true;<%'← 後で消してください '%>
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUploadLayer
'*  機能概要    : アップロードレイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asOpenPopupUploadLayer() {
	<%' レイヤ非表示化 '%>
	$("#idUploadLayer").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	var xDataMap = {strLogName : "<% = apstrLogName %>"};
	asDebugShowMap(xDataMap, "asOpenPopupUploadLayer");
	<%' 明細Divをクリア '%>
	$("#idUploadLayerMeisai").html("");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idUploadLayerMeisai").load
		(  "../prototype/upload_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupUploadLayer_CallBack(text, status);}
		);
}
function asOpenPopupUploadLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status == "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idUploadLayer");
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
'*  JS関数名    : asOpenPopupUploadHistoryLayer
'*  機能概要    : アップロード履歴レイヤ表示(ajax)
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asOpenPopupUploadHistoryLayer(vstrShoriId) {
	if (vstrShoriId == undefined) {
		vstrShoriId = "0"
	}
	<%' レイヤ非表示化 '%>
	$("#idUploadLayer").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	var xDataMap = {
		  strLogName		: "<% = apstrLogName %>"
		, strShoriId		: vstrShoriId
	}
	asDebugShowMap(xDataMap, "asOpenPopupUploadHistoryLayer");
	<%' 明細Divをクリア '%>
	$("#idUploadHistoryLayerMeisai").html("");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idUploadHistoryLayerMeisai").load
		(  "../prototype/uploadHistory_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupUploadHistoryLayer_CallBack(text, status);}
		);
}
function asOpenPopupUploadHistoryLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status == "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idUploadHistoryLayer");
		var xReloadShoriId = $("#hidUploadHistoryLayer_ReloadShoriId").val();
		if (xReloadShoriId != "0") {
			<%' 5秒後にリロード '%>
			setTimeout(function(){asOpenPopupUploadHistoryLayer(xReloadShoriId);}, 5000);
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

<%
'************************************************************************
'*  JS関数名    : asDownloadFile
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vShoriId  : 処理ID
'*              : vFileType : ファイル種別(1:バックアップファイル、2:エラーファイル)
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asDownloadFile(vShoriId, vFileType) {
	$("#hidUploadHistoryLayer_DownloadFile_ShoriId").val(vShoriId);
	$("#hidUploadHistoryLayer_DownloadFile_FileType").val(vFileType);
	frmUploadHistoryLayer_DownloadFile.submit();
}



<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asUpdate_Meisai() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdDownload]").hide();
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asUpdate_Meisai");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../prototype/meisai_ajax_update.asp"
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

<%'
'************************************************************************
'*  JS関数名    : asPreview0
'*  機能概要    : プレビュー前処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asPreview0() {
	<%' 帳票Divをクリア・非表示 '%>
	$("#divReport").html("");
	$("#divReport").hide();
	<%' ajaxWait画像を表示 '%>
	if (!asPreview0.alertOnce) {alert("【prototype】ajax処理中のWait画像を表示します");} <%'← 後で消してください '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	xDataMap["strPdfType"] = "<% = P_CON_PDF_TYPE_PREVIEW0 %>";
	asDebugShowMap(xDataMap, "asPreview0")
	$("#divReport").load
		(  "../prototype/preview_ajax.asp"
		  , xDataMap
		  , function(text, status) {asPreview_CallBack(text, status);}
		);
	asPreview0.alertOnce = true;<%'← 後で消してください '%>
}

<%'
'************************************************************************
'*  JS関数名    : asPreview1
'*  機能概要    : プレビュー前処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asPreview1() {
	<%' 帳票Divをクリア・非表示 '%>
	$("#divReport").html("");
	$("#divReport").hide();
	<%' ajaxWait画像を表示 '%>
	if (!asPreview1.alertOnce) {alert("【prototype】ajax処理中のWait画像を表示します");} <%'← 後で消してください '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	xDataMap["strPdfType"] = "<% = P_CON_PDF_TYPE_PREVIEW1 %>";
	asDebugShowMap(xDataMap, "asPreview1")
	$("#divReport").load
		(  "../prototype/preview_ajax.asp"
		  , xDataMap
		  , function(text, status) {asPreview_CallBack(text, status);}
		);
	asPreview1.alertOnce = true;<%'← 後で消してください '%>
}
<%
'************************************************************************
'*  JS関数名    : asPreview_CallBack
'*  機能概要    : 帳票出力後処理(コールバック)
'*  引数        : text:応答テキスト
'*              : status:結果ステータス
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asPreview_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			if (xResult.strMessage === "") {
				<%' 帳票表示 '%>
				var xUrl = "";
				xUrl = xUrl + "../prototype/pop_pdf.asp";
				xUrl = xUrl + "?hidPdfFileName=" + xResult.strPdfName;
				xUrl = xUrl + "&hidPdfType=" + xResult.strPdfType;
				var xOption = ""
				xOption = xOption + "width=900,height=600,left=50,top=50";
				xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=no,scrollbars=no";
				window.open(xUrl, "", xOption)
			} else {
				<%' エラーメッセージ表示 '%>
				afShowMessage(xResult.strMessage);
				asToggleDivKensaku(false);
			}
		} catch (e) {
			afShowMessage("<%= MSG_ERR001%>");
			asToggleDivKensaku(false);
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		asToggleDivKensaku(false);
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容をメッセージ部に表示 '%>
		$("#divReport").html(text);
		$("#divReport").show();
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
'*  JS関数名    : asOpenPopupInsertLayer
'*  機能概要    : 新規登録レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asOpenPopupInsertLayer() {
	<%' 明細Div・新規登録レイヤ・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("#idInsertLayer").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdDownload]").hide();
	<%' ajaxWait画像を表示 '%>
	if (!asOpenPopupInsertLayer.alertOnce) {alert("【prototype】ajax処理中のWait画像を表示します");} <%'← 後で消してください '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asOpenPopupInsertLayer")
	<%' 明細Div・レイヤ明細Divをクリア '%>
	$("#divMeisai").html("");
	$("#idInsertLayerMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idInsertLayerMeisai").load
		(  "../prototype/meisaiInsert_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupInsertLayer_CallBack(text, status);}
		);
	asOpenPopupInsertLayer.alertOnce = true;<%'← 後で消してください '%>
}
function asOpenPopupInsertLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idInsertLayer");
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
