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
	'営業所セレクトを使用
	Call csIncludeEigyoshoSelectHeader_Shiiresaki("idEigyoshoSelector", apblnConst_DebugMode)
	'企業セレクトを使用
	Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)
	'業態セレクトボックスを利用
	Call csIncludeGyotaiSelectHeader_Shiiresaki("idGyotaiSelector", apblnConst_DebugMode)
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", apblnConst_DebugMode)
	'部門セレクトボックスを利用
	Call csIncludeBumonSelectHeader_Shiiresaki("idBumonSelector", apblnConst_DebugMode)
	'仕入先配送パターンセレクトボックスを利用
	Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("idShiiresakiHaisouPatternSelector", apblnConst_DebugMode)
	'業態発注分類セレクトボックスを利用
	Call csIncludeHacchuBunruiGyotaiSelectHeader_Shiiresaki("idHacchuBunruiSelector_Gyotai", apblnConst_DebugMode)
	'店舗発注分類セレクトボックスを利用
	Call csIncludeHacchuBunruiTenpoSelectHeader_Shiiresaki("idHacchuBunruiSelector_Tenpo", apblnConst_DebugMode)
	'食材大分類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Shiiresaki("idDaiBunruiSelector", apblnConst_DebugMode)
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Shiiresaki("idDaiBunruiSelectorSingle", apblnConst_DebugMode)
	'食材中分類セレクトボックスを利用
	Call csIncludeShokuzaiChuBunruiSelectHeader_Shiiresaki("idChuBunruiSelector", apblnConst_DebugMode)
	Call csIncludeShokuzaiChuBunruiSelectHeader_Shiiresaki("idChuBunruiSelectorSingle", apblnConst_DebugMode)
	'科目セレクトボックスを利用
	Call csIncludeKamokuSelectHeader_Shiiresaki("idKamokuSelector", apblnConst_DebugMode)
	'営業所検索レイヤーを利用
	Call csIncludeEigyoshoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
	'企業検索レイヤーを利用
	Call csIncludeKigyoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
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
			case "imgCmdSample2":	// 『サンプル２』（コマンド）
				alert('【prototype】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_SAMPLE_2%>" );
				frmReload.submit();
				break;
			case "imgCmdKokubu":	// 『サンプル(仕入先発注用)』（コマンド）
				alert('【prototype】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_KOKUBU%>" );
				frmReload.submit();
				break;
			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
		
	});
	
	<%'表示初期化処理 '%>
	asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		frmKensaku.reset();
	}
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		alert("【prototype】コマンドボタンの表示制御を行います");
		$("img[name=imgCmdShohin]").show();
		$("img[name=imgCmdPattern]").show();
		$("img[name=imgCmdSample2]").show();
		$("img[name=imgCmdKokubu]").show();
		
		<%'コマンド部の横幅調整 '%>
		alert("【prototype】コマンドボタン表示レイヤーの横幅調整を行います");
		csSetCommandWidth();
	}
}
// -->
</script>
<%
End Sub
%>
