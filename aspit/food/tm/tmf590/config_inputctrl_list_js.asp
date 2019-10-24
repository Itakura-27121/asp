<!-- config_inputctrl_list_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名　	: config_inputctrl_list_js.asp
'*  機能概要　　　	: 勤怠入力制御設定一覧画面用JavaScript
'*  備考　　　　　	:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
%>

<%
Sub asCreateJavascriptForCtrl_list()
'************************************************************************
'*  関数名　　		: Sub asCreateJavascriptForCtrl_list() 
'*  機能概要　		: 勤怠入力制御設定一覧画面用JavaScript関数
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function (){

	$("#selKensu").change(function(){
		asjSearch_inputCtrl(0,0);
	});
})


/**
 * 初期ロード処理
 */
$(document).ready(function(){
	asjGetCookie_inputCtrl();
	asjLoadCookieData();

	// コマンドボタン表示制御
	$("#imgTimeZone").toggle(<% = cfBoolToJs(agblnImgTimeZoneVisible) %>);
	$("#imgWorkKbn").toggle(<% = cfBoolToJs(agblnImgWorkKbnVisible) %>);
	$("#imgInputCtrlKbn").toggle(<% = cfBoolToJs(apblnImgInputCtrlKbnVisible) %>);
	$("#imgTimeInputCtrlKbn").toggle(<% = cfBoolToJs(apblnImgTimeInputCtrlKbnVisible) %>);
	$("#imgWorkShiftTime").toggle(<% = cfBoolToJs(apblnImgWorkShiftTime) %>);
	$("#imgDelete").toggle(<% = cfBoolToJs(agblnImgDeleteVisible) %>);
	$("#imgUpdate").toggle(<% = cfBoolToJs(agblnImgUpdateVisible) %>);
});

<%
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
%>

/*
 * Cookie読込
 */
function asjGetCookie_inputCtrl(){
	var jVal;
	
	//--- 表示件数
	jVal = csGetCookie("SelKensu_inputCtrl");
	if (jVal == ''){jVal=10;}
	$("#selKensu").val(jVal);

}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie_inputCtrl(){

    csSetCookie("SelKensu_inputCtrl",$("#selKensu").val());			//--- 表示件数

}

//=================================================
// ページ遷移関連
//=================================================
/**
 * 前のページ
 */
function asjMovePrevPage_inputCtrl(){
	var xRcdNumber = $("#hidRcdNumber").val();
	asjSearch_inputCtrl(2, xRcdNumber);
}
/**
 * 次のページ
 */
function asjMoveNextPage_inputCtrl(){
	var xRcdNumber = $("#hidRcdNumber").val();
	asjSearch_inputCtrl(1, xRcdNumber);
}
/**
 * 指定のページ
 *
 * @param xPage ページ番号
 */
function asjMovePage_inputCtrl(xPage) {
	var xDispMaxCnt = $("#selKensu").val();
	asjSearch_inputCtrl(1,  xDispMaxCnt * (xPage - 2));
}
//=================================================
// 一覧表示処理
//=================================================
/**
 * 一覧表示処理
 *
 * @param xHoukou 検索方向
 * @param xRcdNumber レコードナンバー
 */
function asjSearch_inputCtrl(xHoukou, xRcdNumber) {
	var jAction;
	
	asjSetCookie_inputCtrl();

	// Wait画像表示
	$("#idAjaxWaitGif_inputCtrl_list").show();
	
	jAction = "config_inputctrl_list.asp"
	jAction = jAction + "?hidStartMode=<%= Request("hidStartMode") %>";
	jAction = jAction + "&hidHyojiKensu=" + $("#selKensu").val();
	jAction = jAction + "&hidKensakuHoukou=" + xHoukou;
	jAction = jAction + "&hidRcdNumber=" + xRcdNumber;
	jAction = jAction + "&hidTenpoCd=" + $("#hidTenpoCd").val();
	
	frmMain_inputCtrl.action = jAction;
	frmMain_inputCtrl.submit();		
}

// ====================================================
// 機能概要: 明細のﾘﾝｸ押下時、設定画面表示
// ====================================================
function asjOpenCtrlSet(jKigyoCd,jTenpoCd,jRowIndex){

	// Wait画像表示
	$("#idAjaxWaitGif_inputCtrl_list").show();
	
	//明細画面をｸﾘｱ
	$("#divConfigInputCtrlSetArea").html('');

	var xDataMap = {
	    hidKigyoCd			: jKigyoCd
		,hidTenpoCd			: jTenpoCd
		,hidRowIndex		: jRowIndex

		,hidKitenbi			: $("#hidKitenbi").val()

		,hidPage			: $("#selPage_inputCtrl").val()
		,hidHyojiKensu		: $("#selKensu").val()
}

	csAspitLoad({
	    selector   : "#divConfigInputCtrlSetArea"
        ,name       : "asjOpenCtrlSet"
        ,url        : "../tmf590/config_inputctrl_set.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 通信失敗
            alert(MSG_ERR010);
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#idAjaxWaitGif_inputCtrl_list").hide();

            cfOpenPopup("divConfigInputCtrlSetArea");
        }
    });
}

/**
 *機能概要：Ajax用セッションタイムアウトチェック(共通関数とはurlが異なる)
 */
function asjSessionCheck_Ajax(xText){
	if (xText != null && xText != undefined) {
		if (xText.indexOf("errormsg.asp?errorCd=0") >= 0) {
			top.window.location.href = "../../../../food/common/errormsg.asp?errorCd=0";
			return false;
		}
	}
	return true;
}


//------ ○店舗検索画面

/**
 *機能概要：店舗検索画面の選択処理
 *
 * @param xKigyoCd 企業CD
 * @param xGroupCd GPCD(業態CD、または0)
 * @param xTenpoCd 店舗CD
 * @param xName 名称
 */
function asjChoiceTenpo(xKigyoCd, xGroupCd, xTenpoCd, xName) {
	// 店舗検索画面を閉じる
	cfClosePopup();
	$("#hidTenpoCd").val(xTenpoCd);
	$("#hidName").val(xName);
	$("#hidKeyCd").val(xGroupCd);
	$("#hidTenpoShiborikomiFlg").val("1");
	$("#hidKensakuHoukou").val("0");
	frmMain_inputCtrl.submit();
}


-->
</script>
<%
End Sub
%>

