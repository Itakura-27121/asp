<!-- upload_iframe_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_UploadIframe()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
%>
<script type="text/javascript">
<!--

<%
'************************************************************************
'*	JS関数名    : asChkTemp
'*	機能概要    : 添付ファイルチェック処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asChkTemp(){
	document.getElementById("btnSendData").style.display = 'none';
	document.getElementById("btnReset").style.display = 'none';	
	document.getElementById("uploadFile1").disabled = true;
	
	var apFile = document.getElementById("uploadFile1").value;
    
	if(apFile ==''){
		alert("ファイルを選択してください");
		document.getElementById("btnSendData").style.display = 'block';
		document.getElementById("btnReset").style.display = 'block';	
		document.getElementById("uploadFile1").disabled = false;
		return false;
	}
	    
	document.getElementById("uploadFile1").disabled = false;
	document.frmUpLoad.submit();

	return true;
}	

<%
'************************************************************************
'*	JS関数名    : asIframeUploadHistory
'*	機能概要    : 
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
%>
function asIframeUploadHistory() {
	// ajaxWait画像を表示
	parent.afAjaxWaitShow()
	
	parent.$("#idUploadFrame").hide();
	// Ajax実行
	var xDataMap = {
	    hidPhase    	: 1
		, hidLogName	: "<%=apstrLogName%>"
		, hidSyoriMode 	: 1
		, intSyoriId	: document.frmUpLoadProgress.intSyoriId.value
		, strSyoriTime 	: document.frmUpLoadProgress.strSyoriTime.value
	}
	parent.csAspitLoad({
        selector   : "#idUploadHistoryLayer"
           ,name       : "asIframeUploadHistory"
           ,url        : "../tmf480/uploadhistory_ajax_search.asp"
           ,data       : xDataMap
           ,procid     : '<% SESSION("PROCID") %>'
           ,success    : asIframeUploadHistory_success
           ,error      : asIframeUploadHistory_error
           ,complete   : asIframeUploadHistory_complete
    });
}

function asIframeUploadHistory_success(responseText, textStatus, jqXHR) {
    switch (responseText) {
        case 'err':	// エラー
            parent.afShowMessage("<%= MSG_ERR001%>");
            break;
        case 'data_none':	// 検索データ無し
            parent.afShowMessage("<%= MSG_INF007%>");
            break;
        default:	// 正常終了
            // 明細Divを表示化
            parent.afShowLayer("idUploadHistoryFrame");
            break;
    }
}
function asIframeUploadHistory_error(responseText, textStatus, jqXHR) {
    // ajaxエラー
    afShowMessage("<%= MSG_ERR057%>");
}
function asIframeUploadHistory_complete(responseText, textStatus, jqXHR) {
    // ajaxWait画面非表示化
    parent.afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : submitStop
'*	機能概要    : Enter、Backspaceによるsubmit制御
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'***************************************************f*********************
%>
function submitStop(e){
	return false;
}
// -->
</script>
<%end sub%>