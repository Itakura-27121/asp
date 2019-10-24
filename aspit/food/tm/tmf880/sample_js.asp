<!-- sample_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Sample()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Sample() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
		'企業セレクトを使用
		Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
	End If
	If apintFcMode = G_CON_FC_MODE_NORMAL Then
		'仕入先セレクトボックスを利用
		Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiAllSelector", apblnConst_DebugMode)
	End If
	If apintFcMode <> G_CON_FC_MODE_NORMAL Or apstrComType <> CON_TENPO Then
		'地区セレクトボックスを利用
		Call csIncludeChikuSelectHeader_Param("idChikuSelector", apblnConst_DebugMode)
		'業態セレクトボックスを利用
		Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)
		'店舗セレクトボックスを利用
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
		'部門セレクトボックスを利用
		Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)
	End If
	Call csIncludeTenpoSelectHeader_Param("idHaisouSelector", apblnConst_DebugMode)
	'店舗発注分類セレクトボックスを利用
	Call csIncludeHacchuBunruiTenpoSelectHeader_Param("idHacchuBunruiSelector", apblnConst_DebugMode)
	'メニューグループセレクトボックスを利用
	Call csIncludeMenuGroupSelectHeader_Param("idMenuGroupSelector", apblnConst_DebugMode)
	'メニュー部門セレクトボックスを利用
	Call csIncludeMenuBumonSelectHeader_Param("idMenuBumonSelector", apblnConst_DebugMode)
	'メニュー分類セレクトボックスを利用
	Call csIncludeMenuBunrui1SelectHeader_Param("idMenuBunrui1Selector", apblnConst_DebugMode)
	Call csIncludeMenuBunrui2SelectHeader_Param("idMenuBunrui2Selector", apblnConst_DebugMode)
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
	'部門セレクトボックスを利用
	Call csIncludeBumonSelectHeader_Param("idBumonMultiSelector", apblnConst_DebugMode)
	'大分類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
	'中分類セレクトボックスを利用
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)
	'科目セレクトボックスを利用
	Call csIncludeKamokuSelectHeader_Param("idKamokuSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(False, apblnConst_DebugMode)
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
			case "imgCmdShohin":	// 『商品検索』（コマンド）
				alert('【tmf880】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
				frmReload.submit();
				break;
			case "imgCmdPattern":	// 『ﾊﾟﾀｰﾝ設定』（コマンド）
				alert('【tmf880】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_PATTERN%>" );
				frmReload.submit();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
	// コマンドボタンの表示制御
	alert('【tmf880】コマンドボタンの表示制御を行います');
	$("img[name=imgCmdShohin]").show();
	$("img[name=imgCmdPattern]").show();
	
	// コマンド部の横幅調整
	alert('【tmf880】コマンドボタン表示レイヤーの横幅調整を行います');
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


// -->
</script>
<%
End Sub
%>
