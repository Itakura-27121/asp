<!-- sample2_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Sample_2()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Sample_2() 
'*  機能概要    : 共通部品使用サンプル画面2のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'企業セレクトを使用
	Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)
	'仕入先配送パターンセレクトボックスを利用
	Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("idShiiresakiHaisouPatternSelector", apblnConst_DebugMode)
	'企業検索レイヤーを利用
	Call csIncludeKigyoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		// 全画像ボタンをdisabled化
		$(".img_button").prop("disabled", true);
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdShohin":	// 『商品検索』（コマンド）
				alert('【prototype】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
				frmReload.submit();
				break;
			case "imgCmdPattern":	// 『ﾊﾟﾀｰﾝ設定』（コマンド）
				alert('【prototype】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_PATTERN%>" );
				frmReload.submit();
				break;
			case "imgCmdSample":	// 『サンプル』（コマンド）
				alert('【prototype】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_SAMPLE%>" );
				frmReload.submit();
				break;
			case "imgCmdKokubu":	// 『サンプル(仕入先発注用)』（コマンド）
				alert('【prototype】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_KOKUBU%>" );
				frmReload.submit();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
		
	})
	
	// コマンドボタンの表示制御
	alert('【prototype】コマンドボタンの表示制御を行います');
	$("img[name=imgCmdShohin]").show();
	$("img[name=imgCmdPattern]").show();
	$("img[name=imgCmdSample]").show();
	$("img[name=imgCmdKokubu]").show();
	
	// コマンド部の横幅調整
	alert('【prototype】コマンドボタン表示レイヤーの横幅調整を行います');
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


// -->
</script>
<%
End Sub
%>
