<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
		
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "btnSendData":	// 『送信』
				// 指定ファイルのチェック
				if (asCheckInputFile() == false) {break;};
				//-- ◆アップロード処理実行
				frmReload.submit();
				
				break;
			case "imgCmdUploadHistory":	// 『アップロード履歴』（コマンド）
				asUploadHistoryDirect();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdUploadHistory]").css("display", "block");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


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
	

	var xFile = $('#uploadFile1').val();
    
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
	
	return true;
}


<%
'************************************************************************
'*	JS関数名    : asUploadHistory
'*	機能概要    : アップロード履歴画面の表示(ajax)
'*	引数        : 無し
'*	備考        : アップロード履歴ボタン押下
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************

%>
function asUploadHistoryDirect() {

	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idULHistLayer").load
		(  "../tafa40/uploadhistory_ajax_search.asp"
		 , {  hidPhase    : 1
			,hidSyoriMode : 1
		   }
         , function(text, status) {asUploadHistoryDirect_CallBack(text, status);}
        );
}


function asUploadHistoryDirect_CallBack(text, status) {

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
				afShowLayer("idULHistLayer");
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
<%
End Sub
%>
