<!-- kigyo_shokuzai_hanseihin_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_KigyoShokuzaiHanseihin()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_KigyoShokuzaiHanseihin() 
'*  機能概要    : 企業食材マスタ(半製品)画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If apintReadOnly < 1 Then
		'大分類セレクトボックスを利用
		Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
		'中分類セレクトボックスを利用
		Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)
		'店舗セレクトボックスを利用（配送部門）
		Call csIncludeTenpoSelectHeader_Param("selHaisouBumon", apblnConst_DebugMode)
	End If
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
			case "imgCmdUpdate":	// 『更新』（コマンド）
			case "imgCmdDelete":	// 『削除』（コマンド）
				<%'一番上にScrollさせる %>
				$(window).scrollTop(0);
				
				<%'入力チェック処理 %>
				if (afValidate_Action(xName) == false) {break;};
				
				<%'確認画面へ遷移 %>
				$("#hidCheckDataList").val(afGetUseTabCheckDataList());
				$("#hidCommandName").val(xName);
				frmMeisai.submit();
				break;
			case "imgAddHonbuOptionalHaisouPattern":	// 『追加配送パターン設定(本部)』（ボタン）
				asOpenPopupOptionalHaisouPatternLayer(xName);
				break;
			case "imgOptionalHaisouPatternSettei":	// 『設定』（ボタン）
				asSaveOptionalHaisouPattern();
				break;
			case "imgReset":	// 『入力リセット』（ボタン）
				asReset_Main();
				asInitialize_kigyo_shokuzai_hanseihin();
				break;
			case "imgClear":	// 『クリア（食材使用設定情報）』（ボタン）
				asClear_UseTab();
				break;
			case "imgRecipeReset":	// 『入力リセット(Recipe)』（ボタン）
				asReset_Recipe();
				break;
			case "imgHaisouReset":	// 『入力リセット(Haisou)』（ボタン）
				asReset_Haisou();
				break;
			case "imgNewHanseihinBeginDate_Calender":	// 『新半製品開始日』（カレンダー）
				asOpenCalendar("NewHanseihinBeginDate", "新半製品開始日", asChangeNewHanseihinBeginDate, 500, 180);
				break;
			case "imgNewFurikaeTankaBeginDate_Calender":	// 『新振替単価開始日』（カレンダー）
				asOpenCalendar("NewFurikaeTankaBeginDate", "新振替単価開始日", asChangeNewFurikaeTankaBeginDate, 500, 180);
				break;
			case "imgHanseihinUsableBeginDateFrom_Calender":	// 『半製品取扱開始日』（カレンダー）
				asOpenCalendar("HanseihinUsableBeginDateFrom", "半製品取扱開始日", asChangeHanseihinUsableBeginDateFrom, 500, 180);
				break;
			case "imgHanseihinUsableBeginDateTo_Calender":	// 『半製品取扱日』（カレンダー）
				asOpenCalendar("HanseihinUsableBeginDateTo", "半製品取扱終了日", asChangeHanseihinUsableBeginDateTo, 500, 180);
				break;
		    case "imgCmdConfirm": // 『設定状況確認』（ボタン）
		        asPopupFunction("TMFK20");
		        break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
	<%'カレンダーの設定 %>
	$("#txtNewHanseihinBeginDate_Y, #selNewHanseihinBeginDate_M, #selNewHanseihinBeginDate_D").change(asChangeNewHanseihinBeginDate);
	$("#txtNewFurikaeTankaBeginDate_Y, #selNewFurikaeTankaBeginDate_M, #selNewFurikaeTankaBeginDate_D").change(asChangeNewFurikaeTankaBeginDate);
	$("#txtHanseihinUsableBeginDateFrom_Y, #selHanseihinUsableBeginDateFrom_M, #selHanseihinUsableBeginDateFrom_D").change(asChangeHanseihinUsableBeginDateFrom);
	$("#txtHanseihinUsableBeginDateTo_Y, #selHanseihinUsableBeginDateTo_M, #selHanseihinUsableBeginDateTo_D").change(asChangeHanseihinUsableBeginDateTo);
	
	<%'配送部門変更時の処理 %>
	$("#selHaisouBumon").change(asChangeHaisouBumon);
	
	<%'在庫単位変更時の処理 %>
	$("#selHanseihinZaikoTani, #selHonbuZaikoTani").change(asChangeZaikoTani);
	
	<%'リセット %>
	asInitialize_kigyo_shokuzai_hanseihin();
	
	<%' コマンドボタンの表示制御 %>
	<% If apintReadOnly = 0 Then %>
	$("img[name=imgCmdDelete]").show(); <%'既存では管理者のみ削除できるが、今回は解放する%>
	$("img[name=imgCmdUpdate]").show();
	<% End If %>
    $("img[name=imgCmdConfirm]").show();	
	<%' コマンド部の横幅調整 %>
	csSetCommandWidth();
	<%' 読取専用によるボタン表示調整 %>
	<% If apintReadOnly = 1 Then %>
	$("img[name=imgReset]").css("visibility", "hidden");
	$("img[name=imgRecipeReset]").hide();
	$("img[name=imgHaisouReset]").hide();
	<% End If %>
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*  JS関数名    : asInitialize_kigyo_shokuzai_hanseihin()
'*  機能概要    : 初期化用処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'************************************************************************
%>
function asInitialize_kigyo_shokuzai_hanseihin() {
	<% If apintReadOnly < 1 Then %>
	asChangeHaisouBumon();
	asCalculateBaika();
	asChangeNewHanseihinBeginDate();
	asChangeNewFurikaeTankaBeginDate();
	asChangeHanseihinUsableBeginDateFrom();
	asChangeHanseihinUsableBeginDateTo();
	<% End If %>
}

// -->
</script>
<%
End Sub
%>
