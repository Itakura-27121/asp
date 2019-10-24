/*************************************************************************
'*	ファイル名		: search_tenpo.js
'*	版数			: 001
'*	機能概要		: 店舗検索処理のJavaScript関数定義
'*	備考			: 
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************/
/**
 *機能概要：Cookieロード
 */
function asjLoadCookieData() {
var xValue;
	// 表示件数
	xValue = csGetCookie("SearchTenpo_DispMaxCnt");
	if (xValue == "") {
		xValue = "5";
	}
	$("#selSearchTenpo_DispMaxCnt").val(xValue);
	
	// 表示順
	xValue = csGetCookie("SearchTenpo_SortOrde");
	if (xValue == "") {
		xValue = "1";
	}
	$("input[name=rdoSearchTenpo_SortOrder]").val([xValue]);
	
	// 店舗CDタイプ
	xValue = csGetCookie("SearchTenpo_CodeType");
	if (xValue == "") {
		xValue = 0;
	}
	$("input[name=rdoSearchTenpo_CodeType]").val([xValue]);
	asjOnChangeCodeType(xValue);
	
	// 店舗名称タイプ
	xValue = csGetCookie("SearchTenpo_NameType");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoSearchTenpo_NameType]").val([xValue]);
}
/**
 *機能概要：Cookie保存
 */
function asjSaveCookieData() {
var xValue;
	// 表示件数
	xValue = $("#selSearchTenpo_DispMaxCnt").val();
	csSetCookie("SearchTenpo_DispMaxCnt", xValue);
	
	// 表示順
	xValue = $("input[name=rdoSearchTenpo_SortOrder]:checked").val();
	csSetCookie("SearchTenpo_SortOrde", xValue);
	
	// 店舗CDタイプ
	xValue = $("input[name=rdoSearchTenpo_CodeType]:checked").val();
	csSetCookie("SearchTenpo_CodeType", xValue);
	
	// 店舗名称タイプ
	xValue = $("input[name=rdoSearchTenpo_NameType]:checked").val();
	csSetCookie("SearchTenpo_NameType", xValue);
}

/**
 *機能概要：店舗CD値指定切り替え対応
 *
 * @param xCodeType 店舗CD値指定
 */
function asjOnChangeCodeType(xCodeType) {
	if (xCodeType == 0) {
		$("#txtSearchTenpo_CodeTo").attr("disabled","disabled");
		$("#txtSearchTenpo_CodeTo").addClass("txtDisabled");
	} else {
		$("#txtSearchTenpo_CodeTo").removeAttr("disabled");
		$("#txtSearchTenpo_CodeTo").removeClass("txtDisabled");
	}
}

/**
 *機能概要：検索押下処理
 *
 * @param xHoukou 検索方向
 * @param xRcdNumber レコードナンバー
 */
function asjSearchTenpo_Begin(xHoukou, xRcdNumber) {
var xDispMaxCnt;
var xSortOrder;
var xCodeFrom;
var xCodeTo;
var xCodeType;
var xName;
var xNameType;
var xConfigStatus;
	
	// 検索ボタン使用不可の場合、処理を抜ける
	if ($("#imgSubSearch").css("opacity") != "1") {
		return;
	}
	
	// 全角から半角へ変更(From)
	csFuncToHankaku(frmSearchTenpo.txtSearchTenpo_CodeFrom);
	// 数値チェック(From)
	if (!csFuncIsCode(frmSearchTenpo.txtSearchTenpo_CodeFrom, 1)) {
		return;
	}
	if ($("input[name=rdoSearchTenpo_CodeType]:checked").val() == 1) {
		// 全角から半角へ変更(To)
		csFuncToHankaku(frmSearchTenpo.txtSearchTenpo_CodeTo);
		// 数値チェック(To)
		if (!csFuncIsCode(frmSearchTenpo.txtSearchTenpo_CodeTo, 1)) {
			return;
		}
		// 大小比較チェック
		if (!csFuncNumcompare(frmSearchTenpo.txtSearchTenpo_CodeFrom, frmSearchTenpo.txtSearchTenpo_CodeTo)) {
			return;
		}
	}
	// Byteチェック(名称)
	if (!csFuncChkLength(frmSearchTenpo.txtSearchTenpo_Name, 50)) {
		return;
	}
	// Sqlチェック(名称)
	csFuncChkSQL(frmSearchTenpo.txtSearchTenpo_Name);
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	// 明細クリア
	$("#search_tempo_divMeisaiBlock").html("");
	// 検索ボタンを使用不可に
	$("#imgSubSearch").css("opacity", "0.3");
	$("#imgSubClear").css("opacity", "0.3");
	
	// 検索入力値を取得
	xDispMaxCnt = $("#selSearchTenpo_DispMaxCnt").val();
	xSortOrder	= $("input[name=rdoSearchTenpo_SortOrder]:checked").val();
	xCodeFrom	= $("#txtSearchTenpo_CodeFrom").val();
	xCodeTo		= $("#txtSearchTenpo_CodeTo").val();
	xCodeType	= $("input[name=rdoSearchTenpo_CodeType]:checked").val();
	xName		= $("#txtSearchTenpo_Name").val();
	xNameType	= $("input[name=rdoSearchTenpo_NameType]:checked").val();
	xConfigStatus	= $("input[name=rdoSearchTenpo_ConfigStatus]:checked").val();

	var xDataMap = {
	         SearchType	    : xSearchType
           , KigyoCd		: xKigyoCd
           , CodeFrom		: xCodeFrom
           , CodeTo		    : xCodeTo
           , CodeType		: xCodeType
           , Name			: EscapeSJIS(xName)
           , NameType		: xNameType
           , SortOrder		: xSortOrder
           , ConfigStatus	: xConfigStatus
           , DispMaxCnt	    : xDispMaxCnt
           , Houkou		    : xHoukou
           , RcdNumber		: xRcdNumber
	}
    csAspitLoad({
        selector   : "#search_tempo_divMeisaiBlock"
        ,name       : "timeout"
        ,url        : "../tmf590/search_tenpo/search_result.asp  #divSearchResult"
        ,data       : xDataMap
        ,procid     : $("#hidProcId").val()
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 通信失敗
            alert(MSG_ERR010);
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();
            // 検索ボタンを使用可能に
            $("#imgSubSearch").css("opacity", "1");
            $("#imgSubClear").css("opacity", "1");
        }
    });

    asjSaveCookieData();
}

/**
 *機能概要：ページ遷移処理（前のデータ）
 */
function asjMovePrevPage() {
	var xRcdNumber = $("#hidSearchTenpo_RcdNumber").val();
	asjSearchTenpo_Begin(2, xRcdNumber);
}

/**
 *機能概要：ページ遷移処理（次のデータ）
 */
function asjMoveNextPage() {
	var xRcdNumber = $("#hidSearchTenpo_RcdNumber").val();
	asjSearchTenpo_Begin(1, xRcdNumber);
}

/**
 *機能概要：ページ遷移処理（指定ページ）
 */
function asjMovePage(xPage) {
	var xDispMaxCnt = $("#hidSearchTenpo_DispMaxCnt").val();
	asjSearchTenpo_Begin(1,  xDispMaxCnt * (xPage - 2));
}

/**
 *機能概要：ページをクリアする
 */
function asjSearchTenpo_Clear() {
	$("#search_tempo_divMeisaiBlock").html("");
	$("#Ajax_divWait").hide();
	frmSearchTenpo.reset();
	asjLoadCookieData();
}
