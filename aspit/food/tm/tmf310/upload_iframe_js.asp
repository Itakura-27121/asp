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
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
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
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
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
	
	var apFileNm = apFile.substring(apFile.lastIndexOf("\\")+1, apFile.length);
	var apFileLen = apFileNm.length;
    var apPathLen = apFileNm.length - 4;
    var apFileNm1 = apFileNm.substring(0,6);
    var apFileNm2 = apFileNm.substring(apPathLen,apFileLen);
    
	if(apFileNm1 != 'recipe'){
		alert("ファイル名が<recipe.csv>ではありません！");
		document.getElementById("btnSendData").style.display = 'block';
		document.getElementById("btnReset").style.display = 'block';	
		document.getElementById("uploadFile1").disabled = false;
		return false;
	}
	//CSVチェック	
	if(apFileNm2 != '.csv'){
		alert("ファイル名が<recipe.csv>ではありません！");
		document.getElementById("btnSendData").style.display = 'block';
		document.getElementById("btnReset").style.display = 'block';	
		document.getElementById("uploadFile1").disabled = false;
		return false;
	}

	document.getElementById("uploadFile1").disabled = false;
	document.frmUpLoad.submit();

	return true;
}	

function asIframeUploadHistory() {
	// ajaxWait画像を表示
	parent.afAjaxWaitShow()
	
	parent.$("#idUploadFrame").hide();
	// Ajax実行
	parent.$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	parent.$("#idUploadHistoryLayer").load
		(  "../tmf310/uploadhistory_ajax_search.asp"
		 , {  hidPhase    	: 1
		    , hidLogName	: "<%=apstrLogName%>"
			, hidSyoriMode  : 1
			, intSyoriId 	: document.frmUpLoadProgress.intSyoriId.value
			, strSyoriTime  : document.frmUpLoadProgress.strSyoriTime.value
		   }
         , function(text, status) {asIframeUploadHistory_CallBack(text, status);}
        );
}

function asIframeUploadHistory_CallBack(text, status) {
	// セッション切れチェック
	if (!parent.csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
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
	parent.afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : submitStop
'*	機能概要    : Enter、Backspaceによるsubmit制御
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'***************************************************f*********************
%>
function submitStop(e){
	return false;
}
// -->
</script>
<%end sub%>