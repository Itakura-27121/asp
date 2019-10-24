<!-- result_message_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_ResultMessage()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_ResultMessage() 
'*  機能概要    : 結果メッセージ画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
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
			case "imgBtnOrderBookMaster":	// 『オーダーブックマスタ』（ボタン）
				frmGotoOrderBookMaster.submit();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
	
	<%' コマンドボタンの表示制御 %>
	
	<%' コマンド部の横幅調整 %>
	csSetCommandWidth();
	
	//オーダーブックマスタへの遷移ボタンの制御
	<%if apblnEnableBtnOrderBookMaster = true Then %>
	    $("img[name=imgBtnOrderBookMaster]").show();
	    $("img[name=imgBtnOrderBookMaster_Disabled]").hide();
	<%else %>
	    $("img[name=imgBtnOrderBookMaster]").hide();
	    $("img[name=imgBtnOrderBookMaster_Disabled]").show();
	<%End if %>
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


// -->
</script>
<%
End Sub
%>
