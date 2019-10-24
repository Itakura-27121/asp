<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_MeisaiUploadHistory()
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

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
<%
'************************************************************************
'*	JS関数名    : asUploadHistorySetTimeout
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
var xUploadHistory_Timer
function asUploadHistorySetTimeout() {
	xUploadHistory_Timer = setTimeout('asUploadHistoryCheck()',5000);
}
function asUploadHistoryCheck() {
	clearTimeout(xUploadHistory_Timer);
	if($('#idUploadHistoryFrame').css('display') == 'block'){
		if($("#intSyoriId").val()!=0){
			if($("#hidReloadFlg").val()==1){
				asUploadHistory();
			}
		}
	}
}

<%
'************************************************************************
'*	JS関数名    : asUploadHistoryLayer_DownloadFile
'*	機能概要    : バックアップファイル、エラーファイルをダウンロードする
'*	引数        : xShoriID   : 処理ID
'*	            : xFileKubun : ファイル区分(1:バックアップファイル、2:エラーファイル)
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asUploadHistoryLayer_DownloadFile(xShoriID, xFileKubun) {
	$("#idUploadHistoryLayer_FileDownload_ShoriID").val(xShoriID);
	$("#idUploadHistoryLayer_FileDownload_FileKubun").val(xFileKubun);
	document.frmUploadHistoryLayer_FileDownload.submit();
}

<%
'************************************************************************
'*	JS関数名    : asUpload
'*	機能概要    : アップロードレイヤ表示(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
%>
function asUpload(xPhase) {
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	var xDataMap = {
	    hidPhase    	: xPhase
		, hidLogName	: "<%=apstrLogName%>"
		, hidSyoriMode 	: 0
	}
	csAspitLoad({
	    selector   : "#idUploadLayer"
        ,name       : "asUpload"
        ,url        : "../tmf480/uploadhistory_ajax_search.asp"
        ,data       : xDataMap
	    ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asUpload_success
        ,error      : asUpload_error
        ,complete   : asUpload_complete
	});
}
function asUpload_success(responseText, textStatus, jqXHR) {
    switch (responseText) {
        case 'err':	// エラー
            afShowMessage("<%= MSG_ERR001%>");
            break;
        case 'data_none':	// 検索データ無し
            afShowMessage("<%= MSG_INF007%>");
            break;
        default:	// 正常終了
            // 明細Divを表示化
            afShowLayer("idUploadFrame");
            break;
    }
}
function asUpload_error(responseText, textStatus, jqXHR) {
    // ajaxエラー
    afShowMessage("<%= MSG_ERR057%>");
    <%If apblnConst_DebugMode Then%>
    // エラー内容をHTML表示
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asUpload_complete(responseText, textStatus, jqXHR) {
    // ajaxWait画面非表示化
    afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asUploadHistory
'*	機能概要    : アップロード履歴レイヤ表示(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
%>
function asUploadHistoryDirect() {
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	var xDataMap = {
	    hidPhase    	: 1
		, hidLogName	: "<%=apstrLogName%>"
		, hidSyoriMode 	: 1
	}
	csAspitLoad({
	    selector   : "#idUploadHistoryLayer"
        ,name       : "asUploadHistoryDirect"
        ,url        : "../tmf480/uploadhistory_ajax_search.asp"
        ,data       : xDataMap
	    ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asUploadHistoryDirect_success
        ,error      : asUploadHistoryDirect_error
        ,complete   : asUploadHistoryDirect_complete
	});
}
function asUploadHistory() {

	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	// Ajax実行
	var xDataMap = {
	    hidPhase    	: 1
		, hidLogName	: "<%=apstrLogName%>"
		, hidSyoriMode 	: 1
		, intSyoriId	: $("#intSyoriId").val()
		, strSyoriTime 	: $("#strSyoriTime").val()
	}
	csAspitLoad({
	    selector   : "#idUploadHistoryLayer"
        ,name       : "asUploadHistoryDirect"
        ,url        : "../tmf480/uploadhistory_ajax_search.asp"
        ,data       : xDataMap
	    ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asUploadHistoryDirect_success
        ,error      : asUploadHistoryDirect_error
        ,complete   : asUploadHistoryDirect_complete
	});
}
function asUploadHistoryDirect_success(responseText, textStatus, jqXHR) {
    switch (responseText) {
        case 'err':	// エラー
            afShowMessage("<%= MSG_ERR001%>");
            break;
        case 'data_none':	// 検索データ無し
            afShowMessage("<%= MSG_INF007%>");
            break;
        default:	// 正常終了
            // 明細Divを表示化
            afShowLayer("idUploadHistoryFrame");
            break;
    }
}
function asUploadHistoryDirect_error(responseText, textStatus, jqXHR) {
    // ajaxエラー
    afShowMessage("<%= MSG_ERR057%>");
    <%If apblnConst_DebugMode Then%>
    // エラー内容をHTML表示
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
}
function asUploadHistoryDirect_complete(responseText, textStatus, jqXHR) {
    // ajaxWait画面非表示化
    afAjaxWaitHide();
}
// -->
</script>
<%end sub%>