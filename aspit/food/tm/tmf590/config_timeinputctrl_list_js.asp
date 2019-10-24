<!-- config_timeinputctrl_list_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名　	: config_timeinputctrl_list_js.asp
'*  機能概要　　　	: ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定一覧画面用JavaScript
'*  備考　　　　　	:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*  				: Rev 14.10.17 静紋ﾊﾟｽﾜｰﾄﾞ削除処理の追加 by 藤本
'************************************************************************
%>

<%
Sub asCreateJavascriptForTiemCtrl_list()
'************************************************************************
'*  関数名　　		: Sub asCreateJavascriptForTiemCtrl_list() 
'*  機能概要　		: ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定一覧画面用JavaScript関数
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*  				: Rev 14.10.17 静紋ﾊﾟｽﾜｰﾄﾞ削除処理の追加 by 藤本
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function (){

	$("#selKensu").change(function(){
		asjSearch_timeInputCtrl(0,0);
	});

})


/**
 * 初期ロード処理
 */
$(document).ready(function(){
	asjGetCookie_timeInputCtrl();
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
function asjGetCookie_timeInputCtrl(){
	var jVal;
	
	//--- 表示件数
	jVal = csGetCookie("SelKensu_timeInputCtrl");
	if (jVal == ''){jVal=10;}
	$("#selKensu").val(jVal);

}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie_timeInputCtrl(){

    csSetCookie("SelKensu_timeInputCtrl",$("#selKensu").val());			//--- 表示件数

}

//=================================================
// ページ遷移関連
//=================================================
/**
 * 前のページ
 */
function asjMovePrevPage_timeInputCtrl(){
	var xRcdNumber = $("#hidRcdNumber").val();
	asjSearch_timeInputCtrl(2, xRcdNumber);
}
/**
 * 次のページ
 */
function asjMoveNextPage_timeInputCtrl(){
	var xRcdNumber = $("#hidRcdNumber").val();
	asjSearch_timeInputCtrl(1, xRcdNumber);
}
/**
 * 指定のページ
 *
 * @param xPage ページ番号
 */
function asjMovePage_timeInputCtrl(xPage) {
	var xDispMaxCnt = $("#selKensu").val();
	asjSearch_timeInputCtrl(1,  xDispMaxCnt * (xPage - 2));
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
function asjSearch_timeInputCtrl(xHoukou, xRcdNumber) {
	var jAction;
	
	asjSetCookie_timeInputCtrl();

	// Wait画像表示
	$("#idAjaxWaitGif_timeInputCtrl_list").show();
	
	jAction = "config_timeinputctrl_list.asp"
	jAction = jAction + "?hidStartMode=<%= Request("hidStartMode") %>";
	jAction = jAction + "&hidHyojiKensu=" + $("#selKensu").val();
	jAction = jAction + "&hidKensakuHoukou=" + xHoukou;
	jAction = jAction + "&hidRcdNumber=" + xRcdNumber;
	jAction = jAction + "&hidTenpoCd=" + $("#hidTenpoCd_inputCtrl").val();
	
//alert(jAction);
	
	frmMain_timeInputCtrl.action = jAction;
	frmMain_timeInputCtrl.submit();	
}

// ====================================================
// 機能概要: 明細のﾘﾝｸ押下時、設定画面表示
// ====================================================
function asjOpenTimeCtrlSet(jKigyoCd,jTenpoCd,jRowIndex,jFCOwnerKigyoCD){

	// Wait画像表示
	$("#idAjaxWaitGif_timeInputCtrl_list").show();

	//表示エリアをｸﾘｱ
	$("#divConfigTimeInputCtrlSetArea").html('');

	var xDataMap = {
	    hidKigyoCd		: jKigyoCd
		,hidTenpoCd		: jTenpoCd
		,hidRowIndex	: jRowIndex
		,hidFCOwnerKigyoCD	: jFCOwnerKigyoCD
	}
	csAspitLoad({
	    selector   : "#divConfigTimeInputCtrlSetArea"
        ,name       : "asjOpenTimeCtrlSet"
        ,url        : "../tmf590/config_timeinputctrl_set.asp"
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
            $("#idAjaxWaitGif_timeInputCtrl_list").hide();
            cfOpenPopup("divConfigTimeInputCtrlSetArea");
        }
    });

}

// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function asCallBack_link_TimeCtrlSet(text, status) {
//alert(status);
	// Wait画像非表示
	$("#idAjaxWaitGif_timeInputCtrl_list").hide();
	if (!csSessionCheck_Ajax(text)) {
　　    return;
　　}
	
	if (status == "success") {
		// 通信成功
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asjSetTimeOutHtml_TimeCtrlSet();
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}
}


// ====================================================
// 機能概要: ﾊﾟｽﾜｰﾄﾞ削除ボタンの押下時、アラート表示後、削除処理
// ====================================================
function asPassDel(jKigyoCd , jTenpoCd){
	if( !confirm("パスワードを削除してもよろしいですか？") ){
		return false;
	}
	

	//Ajaxにて削除処理を行う
	var xDataMap = {
	    strLogName		: '<% = P_CON_LOG_NAME %>'
		,hidKigyoCd		: jKigyoCd
		,hidTenpoCd		: jTenpoCd
	}
	csAspitLoad({
	    selector   : "#divConfigTimeInputCtrlSetArea"
        ,name       : "asPassDel"
        ,url        : "../tmf590/config_timeinputctrl_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            if( responseText == "" ){
                // 通信成功
                $("#imgPasswordDel_" + jTenpoCd).hide();
                $("#strPassword_" + jTenpoCd).text("");
            }else{
                //表示エリアをｸﾘｱ
                $("#idMeisai_timeInputCtrl").html('');
                // ﾀｲﾑｱｳﾄ
                asjSetTimeOutHtml_TimeCtrlSet(responseText);
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            //表示エリアをｸﾘｱ
            $("#idMeisai_timeInputCtrl").html('');
            // ﾀｲﾑｱｳﾄ
            asjSetTimeOutHtml_TimeCtrlSet(responseText);
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#idAjaxWaitGif_timeInputCtrl_list").hide();
	    }
    });
}
function asCallBack_PassDel(text, status , jTenpoCd) {
//alert(status);
	// Wait画像非表示
	$("#idAjaxWaitGif_timeInputCtrl_list").hide();
	if (!csSessionCheck_Ajax(text)) {
	    return;
	}
	
	if (status == "success") {
		if( text == "true" ){
			// 通信成功
			$("#imgPasswordDel_" + jTenpoCd).hide();
			$("#strPassword_" + jTenpoCd).text("");
		}else{
			//表示エリアをｸﾘｱ
			$("#idMeisai_timeInputCtrl").html('');
			// ﾀｲﾑｱｳﾄ
			asjSetTimeOutHtml_TimeCtrlSet();
		}
	} else {
			//表示エリアをｸﾘｱ
			$("#idMeisai_timeInputCtrl").html('');
			// ﾀｲﾑｱｳﾄ
			asjSetTimeOutHtml_TimeCtrlSet();
	}
}



// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asjSetTimeOutHtml_TimeCtrlSet(responseText){
var jHtml = '';
	jHtml = jHtml + '<table align="center" height="100px" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<span class="forMessage">' + responseText + '</span>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	$("#idMeisai_timeInputCtrl").html(jHtml);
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
	frmMain.hidTenpoCd.value = xTenpoCd
	$("#hidName").val(xName);
	$("#hidKeyCd").val(xGroupCd);
	frmMain.submit();
}

-->
</script>
<%
End Sub
%>