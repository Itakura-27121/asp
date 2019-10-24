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
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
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
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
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
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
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
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asUpload(xPhase) {

	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idUploadLayer").load
		(  "../tmf310/uploadhistory_ajax_search.asp"
		 , {  hidPhase    	: xPhase
		    , hidLogName	: "<%=apstrLogName%>"
			, hidSyoriMode 	: 0
		   }
         , function(text, status) {asUpload_CallBack(text, status);}
        );
}
function asUpload_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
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
	} else {
		// ajaxエラー
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asUploadHistory
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asUploadHistoryDirect() {

	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idUploadHistoryLayer").load
		(  "../tmf310/uploadhistory_ajax_search.asp"
		 , {  hidPhase    	: 1
		    , hidLogName	: "<%=apstrLogName%>"
			,hidSyoriMode 	: 1
		   }
         , function(text, status) {asUploadHistory_CallBack(text, status);}
        );
}
function asUploadHistory() {

	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idUploadHistoryLayer").load
		(  "../tmf310/uploadhistory_ajax_search.asp"
		 , {  hidPhase    	: 1
		    , hidLogName	: "<%=apstrLogName%>"
			, hidSyoriMode 	: 1
			, intSyoriId	: $("#intSyoriId").val()
			, strSyoriTime 	: $("#strSyoriTime").val()
		   }
         , function(text, status) {asUploadHistory_CallBack(text, status);}
        );
}
function asUploadHistory_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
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
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

// -->
</script>
<%end sub%>