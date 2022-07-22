<!-- comment_ajax_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Comment()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Comment() 
'*  機能概要    : 発注コメント入力のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'************************************************************************
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	//更新画像クリック
	$("#imgCommentKoshin").click(function(){
		//入力チェック
	    if (!asCheckCommentInput()) {
	        return;
	    }
		//更新確認メッセージ
	    if (!confirm("<%=MSG_COMF003%>")) {
	        return;
	    }
		// 一番上にScrollTopさせる
		<%select case cfGetDeviceTypeWithoutOS%>
		<%case G_CON_DEVICE_PC%>
			$(window).scrollTop(0);
		<%case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
			//setTimeout(scrollTo(0,1),100);
		<%end select%>
	    //更新処理
	    asCommentUpdate();
	})
 	//閉じる前にアラート
 	<%' cfClosePopupに割り込み %>
 	<%' hidCloseConfirmFlag は、二度アラートが聞かれるのでその対応のため使用%>
 	var funcOriginal = cfClosePopup;
	<%Select Case cfGetDeviceTypeWithoutOS()%>
	<%Case G_CON_DEVICE_PC%>
	 	cfClosePopup = function() {
	 		if ($("#hidInputCommentMeisaiModify").val() != undefined){
	 			if ($("#hidInputCommentMeisaiModify").val() == 'true') {
	 				if (!confirm("編集内容は破棄されますがよろしいですか？")) {
	 					$("#hidCloseConfirmFlag").val(0);
	 					return false;
	 				}
	 				$("#hidInputCommentMeisaiModify").val('false');
	 			}
	 		}
	 		funcOriginal();
	 	}
	<%case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
	 	cfClosePopup = function() {
	 		if ($("#hidInputCommentMeisaiModify").val() != undefined){
	 			if ($("#hidCloseConfirmFlag").val() == 1){
		 			if ($("#hidInputCommentMeisaiModify").val() == 'true') {
		 				if (!confirm("編集内容は破棄されますがよろしいですか？")) {
		 					$("#hidCloseConfirmFlag").val(0);
		 					return false;
		 				}
		 				$("#hidInputCommentMeisaiModify").val('false');
		 			}
		 		}else{
		 			$("#hidCloseConfirmFlag").val(1);
		 		}
	 		}
	 		funcOriginal();
	 	}
	<%End Select%>
	//閉じるボタンクリック
	$("#idDivCommentClose").click(function(){
		cfClosePopup();
	})
	
	$("#hidCloseConfirmFlag").val(1);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


// -->
</script>
<%
End Sub
%>
