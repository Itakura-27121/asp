<!-- meisaiTest_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_MeisaiTest_Layer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_MeisaiTest_Layer()
'*  機能概要    : 明細テストレイヤのJavaScriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("#idMeisaiTestLayer img.img_button").click(function(){
		
		<%'全画像ボタンをdisabled化 %>
		$(".img_button").attr("disabled", "true");
		
		<%'name属性からどの画像ボタンが押下されたかを判断 %>
		var xName = $(this).attr("name");
		switch (xName) {
			<%'今回は特にボタンが無い %>
		}
		
		<%'全画像ボタンのDisabled解除 %>
		$(".img_button").removeAttr("disabled");
		
	})
	<%'閉じる前の確認要求(共通関数を上書き) %>
	cfConfirmClosePopup = function() {
		var xFlgModify = false;
		if ($("#selList_MeisaiTest").val() !== cfConfirmClosePopup.mySelList) {
			xFlgModify = true;
		}
		if ($("#txtTest_MeisaiTest").val() !== cfConfirmClosePopup.myTxtTest) {
			xFlgModify = true;
		}
		if (xFlgModify) {
			if (!confirm(MSG_COMF010)) {
				return false;
			}
		}
		cfConfirmClosePopup = function() {return true};
		return true;
	};
	cfConfirmClosePopup.mySelList = $("#selList_MeisaiTest").val();
	cfConfirmClosePopup.myTxtTest = $("#txtTest_MeisaiTest").val();
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


// -->
</script>
<%
End Sub
%>
