<!-- kokubu_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Kokubu()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kokubu() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'業者大分類セレクトボックスを利用
	Call csIncludeGyoshaDaiBunruiSelectHeader_TN("intGyoshaDaiBunrui", apblnConst_DebugMode)
	'業者中分類セレクトボックスを利用
	Call csIncludeGyoshaChuBunruiSelectHeader_TN("intGyoshaChuBunrui", apblnConst_DebugMode)
	'業者小分類セレクトボックスを利用
	Call csIncludeGyoshaShoBunruiSelectHeader_TN("intGyoshaShoBunrui", apblnConst_DebugMode)
	'発注元仕入先セレクトボックスを利用
	Call csIncludeHacchuMotoShiiresakiSelectHeader_TN("lngHacchuMotoShiiresaki", apblnConst_DebugMode)
	'発注元仕入先営業所セレクトボックスを利用
	Call csIncludeHacchuMotoShiiresakiEigyoshoSelectHeader_TN("intHacchuMotoShiiresakiEigyosho", apblnConst_DebugMode)
	'仕入先発注企業セレクトボックスを利用
	Call csIncludeShiiresakiHacchuKigyoSelectHeader_TN("lngShiiresakiHacchuKigyo", apblnConst_DebugMode)
	'仕入先発注店舗セレクトボックスを利用
	Call csIncludeShiiresakiHacchuTenpoSelectHeader_TN("lngShiiresakiHacchuTenpo", apblnConst_DebugMode)
	'発注先仕入先テキスト検索を利用
	Call csIncludeHacchuSakiShiiresakiTextHeader_TN("strHacchuSakiShiiresakiText", apblnConst_DebugMode)
	'発注元仕入先検索レイヤーを利用
	Call csIncludeHacchuMotoShiiresakiSearchHeader_TN(False, apblnConst_DebugMode)
	'仕入先発注企業検索レイヤーを利用
	Call csIncludeShiiresakiHacchuKigyoSearchHeader_TN(False, apblnConst_DebugMode)
	'仕入先発注店舗検索レイヤーを利用
	Call csIncludeShiiresakiHacchuTenpoSearchHeader_TN(False, apblnConst_DebugMode)
	'発注先仕入先検索レイヤーを利用
	Call csIncludeHacchuSakiShiiresakiSearchHeader_TN(False, apblnConst_DebugMode)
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
			case "imgCmdSample2":	// 『サンプル２』（コマンド）
				alert('【prototype】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_SAMPLE_2%>" );
				frmReload.submit();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
	});
	
	// コマンドボタンの表示制御
	alert('【prototype】コマンドボタンの表示制御を行います');
	$("img[name=imgCmdShohin]").show();
	$("img[name=imgCmdPattern]").show();
	$("img[name=imgCmdSample]").show();
	$("img[name=imgCmdSample2]").show();
	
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
