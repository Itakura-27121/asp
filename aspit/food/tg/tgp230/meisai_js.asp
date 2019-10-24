<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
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
			case "imgCmdShime":	// 『締実行』（コマンド）
				asSimeExecute();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
    // 終了日 >= システム日付の場合、"在庫締不可"
    if (<%=apintSimeChk%> == <%=P_CON_ZAIKO_SIME_NG%>) {
		// メッセージ表示(○年○月度の締処理は実行出来ません。)
		var xMessage;
		xMessage = '<%= P_CON_NO_EXECUTE_MSG%>';
		xMessage = xMessage.split("{0}").join($("input[name=hidSimeYear]").val());
		xMessage = xMessage.split("{1}").join($("input[name=hidSimeMonth]").val());
		afShowMessage(xMessage);
	} else {
		// コマンドボタンの表示制御
		$("img[name=imgCmdShime]").css("display", "block");
	}
    
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*	JS関数名    : asSimeExecute
'*	機能概要    : 締処理実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************
%>
function asSimeExecute() {
	var xMessage;

	// 確認メッセージ表示(○年○月度の在庫締を行いますか？)
	xMessage = '<%= P_CON_EXECUTE_MSG%>';
	xMessage = xMessage.split("{0}").join($("input[name=hidSimeYear]").val());
	xMessage = xMessage.split("{1}").join($("input[name=hidSimeMonth]").val());
	if (confirm(xMessage) == false){
		return false;
	}

	// コマンドボタンの表示制御(非表示)
	$("img[name=imgCmdShime]").css("display", "none");

	// ajaxWait画像を表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divShimeExe").load
		(  "../tgp230/meisai_ajax_execute.asp"
		  , { strLogName         : "<% = apstrLogName %>"
		    , lngKigyoCd         : <%=aplngLogonKigyoCd%>
			, strSimeNengetu     : "<%=apstrSimeNengetu%>"
		    , intKessanDay       : <%=apintKessanDay%>
			, intGatsudoFlg      : <%=apintGatsudoFlg%>
			}
		  , function(text, status) {asSimeExecute_CallBack(text, status);}
		);
}
function asSimeExecute_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				afShowMessage("<%= MSG_ERR001%>");
				break;
			default:	// 正常終了
				// 締処理実行メイン呼出
				asSimeExecuteMain();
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
<%
'************************************************************************
'*	JS関数名    : asSimeExecuteMain
'*	機能概要    : 締処理実行メイン(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************
%>
function asSimeExecuteMain() {
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idSyoriMsg").load
		(  "../tgp230/meisai_ajax_dispmsg.asp"
		  , { strLogName         : "<% = apstrLogName %>"
		    , lngKigyoCd         : <%=aplngLogonKigyoCd%>
			, strSimeNengetu     : "<%=apstrSimeNengetu%>"
			}
		  , function(text, status) {asSimeExecuteMain_CallBack(text, status);}
		);
}
function asSimeExecuteMain_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				afShowMessage("<%= MSG_ERR001%>");
				break;
			case 'execute':	// 実行完了
				// 実行チェック
				asCheckExeRunning();
				break;
			default:	        // その他
				$("#idSyoriMsg").html(text);
				break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html('');
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
}

<%
'************************************************************************
'*	JS関数名    : asCheckExeRunning
'*	機能概要    : 実行チェック(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************
%>
function asCheckExeRunning() {
	var jHtml = '';
	jHtml += '<marquee>';
	jHtml += '<font class="forMessage">'
	jHtml += $("input[name=hidSimeYear]").val()
	jHtml += '年'
	jHtml += $("input[name=hidSimeMonth]").val()
	jHtml += '月度処理中・・・'
	jHtml += '</font>';
	jHtml += '</marquee>';
	$("#idSyoriMsg").html(jHtml);
	//5秒後に再度読み込み
	setTimeout( function() {
		asSimeExecuteMain();
	}, 5000);
}
// -->
</script>
<%
End Sub
%>
