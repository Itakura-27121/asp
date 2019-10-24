<!-- configSearchPattern_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: configSearchPattern_js.asp
'*  機能概要	: 勤怠ポータル（環境設定（基本））
'*  備考		: 
'*  更新履歴	: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
%>

<%
Sub asConfigSearchPatternJavascript()
'************************************************************************
'*  関数名		: Sub asConfigSearchPatternJavascript() 
'*  機能概要	: 設定画面のJavascriptを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
	
	Call cfChgNumToStr

	'エラー発生時はJavascriptを読み込まない
	If apintPortal_ErrorCd <> 0 Then Exit Sub

%>
<script type="text/javascript">
<!--

<%
''	Call csMailAddChk()

	'SQL文チェック
	Call csFuncChkSQL
	'文字数をカウント(全角は2文字)
	Call csFuncChkLength
	'全角文字から半角文字へ変換
	Call csFuncToHankaku
	'コードチェック(数字のみ許可)
	Call csFuncIsCode
	'数値大小比較チェック
	Call csFuncNumcompare
	'ブランクチェック
	Call csFuncIsBlank
	'数値チェック（桁指定あり）
	Call csFuncIsNumeric2
%>

$(function(){
	
	//-- 警告ボタン表示制御
	<% if Trim(CStr(request("hidConfig_WarningFlg"))) = "1" then %>
		$("#imgConfigWarning").toggle(true)
		$("#imgConfigWarningDetails").toggle(true)
		$("#imgConfigWarningDetailsSelect").toggle(true)
		$("#hidConfig_WarningFlg").val(<%= Trim(CStr(request("hidConfig_WarningFlg"))) %>);
	<% end if %>

	// パターン検索画面を擬似ポップアップ表示
	cfOpenPopup("divConfigSearchPatternArea");
	
})


/**
 *機能概要：パターンCD値指定切り替え対応
 *
 * @param xCodeType パターンCD値指定
 */
function asjOnChangeCodeType(xCodeType) {
	if (xCodeType == 0) {
		$("#txtSearchPattern_CodeTo").attr("disabled","disabled");
		$("#txtSearchPattern_CodeTo").addClass("txtDisabled");
	} else {
		$("#txtSearchPattern_CodeTo").removeAttr("disabled");
		$("#txtSearchPattern_CodeTo").removeClass("txtDisabled");
	}
}

/**
 *機能概要：検索押下処理
 *
 * @param xHoukou 検索方向
 * @param xRcdNumber レコードナンバー
 */
function asjSearchPattern_Begin(xHoukou, xRcdNumber) {
var xDispMaxCnt;
var xKigyoCd;
var xCodeFrom;
var xCodeTo;
var xCodeType;
var xName;
var xNameType;
var xPWConfig;
var xFncConfig;
var xWDConfig;
	
	// 検索ボタン使用不可の場合、処理を抜ける
	if ($("#imgSubSearch").css("opacity") != "1") {
		return;
	}
	
	// 全角から半角へ変更(From)
	csFuncToHankaku(frmconfigSearchPattern.txtSearchPattern_CodeFrom);
	// 数値チェック(From)
	if (!csFuncIsCode(frmconfigSearchPattern.txtSearchPattern_CodeFrom, 1)) {
		return;
	}
	if ($("input[name=rdoSearchPattern_CodeType]:checked").val() == 1) {
		// 全角から半角へ変更(To)
		csFuncToHankaku(frmconfigSearchPattern.txtSearchPattern_CodeTo);
		// 数値チェック(To)
		if (!csFuncIsCode(frmconfigSearchPattern.txtSearchPattern_CodeTo, 1)) {
			return;
		}
		// 大小比較チェック
		if (!csFuncNumcompare(frmconfigSearchPattern.txtSearchPattern_CodeFrom, frmconfigSearchPattern.txtSearchPattern_CodeTo)) {
			return;
		}
	}
	// Byteチェック(名称)
	if (!csFuncChkLength(frmconfigSearchPattern.txtSearchPattern_Name, 50)) {
		return;
	}
	// Sqlチェック(名称)
	csFuncChkSQL(frmconfigSearchPattern.txtSearchPattern_Name);
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	// 明細クリア
	$("#search_pattern_divMeisaiBlock").html("");
	// 検索ボタンを使用不可に
	$("#imgSubSearch").css("opacity", "0.3");
	$("#imgSubClear").css("opacity", "0.3");
	
	// 検索入力値を取得
	xDispMaxCnt = $("#selSearchPattern_DispMaxCnt").val();
	xKigyoCd	= <% = apstrPortal_LogonKigyoCD %>
	xCodeFrom	= $("#txtSearchPattern_CodeFrom").val();
	xCodeTo		= $("#txtSearchPattern_CodeTo").val();
	xCodeType	= $("input[name=rdoSearchPattern_CodeType]:checked").val();
	xName		= $("#txtSearchPattern_Name").val();
	xNameType	= $("input[name=rdoSearchPattern_NameType]:checked").val();

	switch ($("#hidSearchType").val()) {
	case "3":
		xPWConfig	= $("input[name=rdoPWConfig]:checked").val();
		xFncConfig	= $("input[name=rdoFncConfig]:checked").val();
		xWDConfig	= 0;
		break;
	default:
		xPWConfig	= 0;
		xFncConfig	= 0;
		xWDConfig	= $("input[name=rdoWDConfig]:checked").val();
		break;
	}
	
	// ajax設定
	$.ajaxSetup({timeout:100000, type:"GET"});
	// 明細ページ読込み開始
	$("#search_pattern_divMeisaiBlock").load
		(  "../tbf000/configSearch_pattern/configSearchPattern.asp #divSearchResult"
		 , {  SearchType	: $("#hidSearchType").val()
			, hidKitenDay	: $("#hidKitenDay").val()
			
			, KigyoCd		: xKigyoCd
			, CodeFrom		: xCodeFrom
			, CodeTo		: xCodeTo
			, CodeType		: xCodeType
			, Name			: afUriagePortal_EscapeSJIS(xName)
			, NameType		: xNameType
			, ConfigPW		: xPWConfig
			, ConfigFnc		: xFncConfig

			, DispMaxCnt	: xDispMaxCnt
			, Houkou		: xHoukou
			, RcdNumber		: xRcdNumber
		   }
		 , function(text, status) {asjSearchPattern_CallBack(text, status);}
		);
}


/**
 *機能概要：非同期通信終了時処理(loadのコールバック)
 *
 * @param text 応答テキスト
 * @param status 結果ステータス
 */
function asjSearchPattern_CallBack(text, status) {
	// Wait画像非表示
	$("#Ajax_divWait").hide();
	
/*	// セッションチェック
	if (!asjSessionCheck_Ajax(text)) {
　　　return;
　　}
*/　　
	if (status == "success") {
		// 通信成功
		if (text.indexOf("selSearchPatternPage") >= 0) {
			// 検索条件を隠す
			$("#search_pattern_div_search_condition_tbl").toggle(false);
			$("#imgSearchPatternSearchAgain").toggle(true);
		}
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}
	// 検索ボタンを使用可能に
	$("#imgSubSearch").css("opacity", "1");
	$("#imgSubClear").css("opacity", "1");
	
}

/**
 *機能概要：設定パターン店舗検索画面の選択処理
 *
 * @param xKigyoCd		企業CD
 * @param xPatternCD	ﾊﾟﾀｰﾝCD
 * @param xName			名称
 * @param xSearchMode	表示モード
 * @param xShoriMode	処理モード(0:新規作成、1:更新)
 */
function asjChoicePattern(xKigyoCd, xPatternCD, xName, xSearchMode, xShoriMode) {


	$("#hidDispMode").val(xSearchMode);
	$("#hidKigyoCd").val(xKigyoCd);
	$("#hidPatternCD").val(xPatternCD);
	$("#hidName").val(xName);
	$("#hidShoriMode").val(xShoriMode);

	frmReload.submit()
}

/**
 *機能概要：検索条件復活
 * (設定パターン検索画面)
 */
function asjSearchPattern_ShowCondition() {
	$("#search_pattern_divMeisaiBlock").html("");
	$("#Ajax_divWait").hide();
	$("#search_pattern_div_search_condition_tbl").toggle(true);
	$("#imgSearchPatternSearchAgain").toggle(false);
}

/**
 *機能概要：ページ遷移処理（前のデータ）
 */
function asjMovePrevPage() {
	var xRcdNumber = $("#hidSearchPattern_RcdNumber").val();
	asjSearchPattern_Begin(2, xRcdNumber);
}

/**
 *機能概要：ページ遷移処理（次のデータ）
 */
function asjMoveNextPage() {
	var xRcdNumber = $("#hidSearchPattern_RcdNumber").val();
	asjSearchPattern_Begin(1, xRcdNumber);
}

/**
 *機能概要：ページ遷移処理（指定ページ）
 */
function asjMovePage(xPage) {
	var xDispMaxCnt = $("#hidSearchPattern_DispMaxCnt").val();
	asjSearchPattern_Begin(1,  xDispMaxCnt * (xPage - 2));
}

/**
 *機能概要：ページをクリアする
 */
function asjSearchPattern_Clear() {
	$("#search_pattern_divMeisaiBlock").html("");
	$("#Ajax_divWait").hide();
	frmconfigSearchPattern.reset();
	asjOnChangeCodeType(0);
}


// -->
</script>
<%
End Sub
%>
