<!-- upload_iframe_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_MeisaiUpload()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_MeisaiUpload() 
'*  機能概要    : 明細表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
%>
<script type="text/javascript">
<!--

<%
'************************************************************************
'*	JS関数名    : asCheckInputFile
'*	機能概要    : 指定ファイルのチェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
%>
function asCheckInputFile(){
	
	var xFile = frmUpLoad.uploadFile1.value;
    
    //-- ◆必須チェック
	if(xFile ==''){
		alert("ファイルを選択してください。");
		return false;
	}

	//-- ◆ファイル名チェック
	var xFilePath	 = xFile.substring(xFile.lastIndexOf("\\")+1, xFile.length);
	var xFilePathLen = xFilePath.length;
    var xPathLen	 = xFilePathLen - 4;
    var xFileNm		 = xFilePath.substring(xPathLen,xFilePathLen);
    
	//-- 拡張子チェック	
	if(xFileNm != '.txt'){
		alert("指定のファイルが不正です（拡張子『.txt』）");
		return false;
	}
	
	//-- ◆アップロード処理実行
	frmUpLoad.submit();

	return true;
}


<%
'************************************************************************
'*	JS関数名    : asUploadHistory
'*	機能概要    : アップロード履歴画面の表示(ajax)
'*	引数        : 無し
'*	備考        : アップロード処理後
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
%>
function asUploadHistory() {
	// ajaxWait画像を表示
	parent.afAjaxWaitShow()

	// Ajax実行
	parent.$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	parent.$("#idULHistLayer").load
		(  "../tafa40/uploadhistory_ajax_search.asp"
		 , {  hidPhase    : document.frmUpLoadProgress.hidPhase.value
			,intSyoriId	  : document.frmUpLoadProgress.intSyoriId.value
			,strSyoriTime : document.frmUpLoadProgress.strSyoriTime.value
			,hidULErrCd	  : document.frmUpLoadProgress.hidULErrCd.value
		   }
         , function(text, status) {asUploadHistory_CallBack(text, status);}
        );
}

function asUploadHistory_CallBack(text, status) {
	// セッション切れチェック
	//if (!csSessionCheck_Ajax(text)) {return;}
	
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
				parent.afShowLayer("idULHistLayer");
				break;
		}
	} else {
		// ajaxエラー
		parent.afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		parent.$("#divMeisaiView").html(text);
		parent.$("#divMeisaiView").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	parent.afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
