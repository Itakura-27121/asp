<!-- shokuzai_shonin_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_ShokuzaiShonin()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_ShokuzaiShonin() 
'*  機能概要    : 食材承認画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 5.30 フォーカス遷移時に入力チェック追加（名称等） by 佐藤
'*              : Rev 15.1.5   承認時に表示中の使用食材選択の内容が登録されないバグ修正 by 鈴木
'*              : Rev 14.1.28  フジファミリーズ「食材情報検索」対応 by 内田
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
		'仕入先配送パターンセレクトボックスを利用
		Call csIncludeShiiresakiHaisouPatternSelectHeader_Param("selHaisouPatternCd", apblnConst_DebugMode)
	    '食材情報検索レイヤーを利用
	    Call csIncludeKigyoShokuzai_tmf420_SearchHeader_Param(False, apblnConst_DebugMode)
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
			case "imgCmdApprove":	// 『承認』（コマンド）
			case "imgCmdReject":	// 『却下』（コマンド）
				<%'一番上にScrollさせる %>
				$(window).scrollTop(0);
				
				<%'入力チェック処理 %>
				if (afValidate_Action(xName) == false) {break;};
				<%'確認画面へ遷移 %>
				$("#hidCommandName").val(xName);
				$("#hidCheckDataList").val(afGetUseTabCheckDataList());
				frmMeisai.submit();
				break;
			case "imgCmdRegistShohinInfo":	// 『商品情報登録』（コマンド）
			case "imgCmdShowShohinInfo":	// 『商品情報表示』（コマンド）
				asOpenShohinWindow(xName)
				break;
			case "imgAddOptionalHaisouPattern":	// 『追加配送パターン設定』（ボタン）
				asOpenPopupOptionalHaisouPatternLayer(xName);
				break;
			case "imgAddHonbuOptionalHaisouPattern":	// 『追加配送パターン設定(本部)』（ボタン）
				asOpenPopupOptionalHaisouPatternLayer(xName);
				break;
			case "imgOptionalHaisouPatternSettei":	// 『設定』（ボタン）
				asSaveOptionalHaisouPattern();
				break;
			case "imgEditTanka":	// 『単価変更』（ボタン）
				asEditTanka();
				break;
			case "imgModifyData":	// 『データ修正』（ボタン）
				asModifyData();
				break;
			case "imgReset":	// 『入力リセット』（ボタン）
				asReset_Main();
				asInitialize_shonin();
				break;
			case "imgReflectTanka":	// 『単価変更反映』（ボタン）
			case "imgReflectTanka_1":	// 『単価１変更反映』（ボタン）
			case "imgReflectTanka_2":	// 『単価２変更反映』（ボタン）
			case "imgReflectTanka_3":	// 『単価３変更反映』（ボタン）
				asReflectTanka(xName);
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
			case "imgUsableDateFrom_Calender":	// 『取扱開始日』（カレンダー）
				asOpenCalendar("UsableDateFrom", "取扱開始日", asChangeUsableDateFrom, 220, 180);
				break;
			case "imgUsableDateTo_Calender":	// 『取扱終了日』（カレンダー）
				asOpenCalendar("UsableDateTo", "取扱終了日", asChangeUsableDateTo, 240, 180);
				break;
			case "imgNewTankaBeginDate_Calender":	// 『新単価開始日』（カレンダー）
				asOpenCalendar("NewTankaBeginDate", "新単価開始日", asChangeNewTankaBeginDate, 820, 180);
				break;
			case "imgEdit_NewTankaBeginDate_Calender":	// 『新単価開始日(編集専用)』（カレンダー）
				asOpenCalendar("Edit_NewTankaBeginDate", "新単価開始日(編集専用)", asChangeEdit_NewTankaBeginDate, 940, 180);
				break;
			case "imgNewFurikaeTankaBeginDate_Calender":	// 『新振替単価開始日』（カレンダー）
				asOpenCalendar("NewFurikaeTankaBeginDate", "新振替単価開始日", asChangeNewFurikaeTankaBeginDate, 500, 180);
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
	<%'カレンダーの設定 %>
	$("#txtUsableDateFrom_Y, #selUsableDateFrom_M, #selUsableDateFrom_D").change(asChangeUsableDateFrom);
	$("#txtUsableDateTo_Y, #selUsableDateTo_M, #selUsableDateTo_D").change(asChangeUsableDateTo);
	$("#txtNewTankaBeginDate_Y, #selNewTankaBeginDate_M, #selNewTankaBeginDate_D").change(asChangeNewTankaBeginDate);
	$("#txtEdit_NewTankaBeginDate_Y, #selEdit_NewTankaBeginDate_M, #selEdit_NewTankaBeginDate_D").change(asChangeEdit_NewTankaBeginDate);
	$("#txtNewFurikaeTankaBeginDate_Y, #selNewFurikaeTankaBeginDate_M, #selNewFurikaeTankaBeginDate_D").change(asChangeNewFurikaeTankaBeginDate);
	
	<%'企業食材名称変更時の処理 %>
	$("#txtKigyoShokuzaiName").blur(asOnChangeKigyoShokuzaiName);
	<%'企業食材ｶﾅ名称変更時の処理 %>
	$("#txtKigyoShokuzaiKanaName").blur(asOnChangeKigyoShokuzaiKanaName);
	<%'業者食材名称フォーカス遷移時の処理 %>
	$("#txtGyoshaShokuzaiName").blur(asOnBlurGyoshaShokuzaiName);
	<%'業者食材ｶﾅ名称フォーカス遷移時の処理 %>
	$("#txtGyoshaShokuzaiKanaName").blur(asOnBlurGyoshaShokuzaiKanaName);
	<%'規格フォーカス遷移時の処理 %>
	$("#txtKikakuName").blur(asOnBlurKikakuName);
	<%'規格ｶﾅ名称フォーカス遷移時の処理 %>
	$("#txtKikakuKanaName").blur(asOnBlurKikakuKanaName);
	
	<%'商品情報管理区分変更時の処理 %>
	if ($("input[name=rdoShohinInfoKanri]").length>0){
	    $(".ShohinInfoKanriKubun").change(asOnChangeShohinInfoKanriKubun);
	}
	
	
	<%'仕入先変更時の処理 %>
	$("#selShiiresakiCd").change(asOnChangeShiiresaki);
	<%'仕入先配送変更時の処理 %>
	$("#selHaisouPatternCd").change(asOnChangeHaisouPatternCd);
	
	<%'配送部門変更時の処理 %>
	$("#selHaisouBumon").change(asChangeHaisouBumon);
	
	<%'単価単位変更時の処理 %>
	$("#selTankaTani, #selHonbuZaikoTani").change(asCompareTankaZaikoTani);
	
	<%'アンロード時の処理 %>
	$(window).unload(asOnUnload);
	
	<%'リセット %>
	asInitialize_shonin();
	
	<% If apblnModifyData Then ' データ修正ボタン押下後状態へ %>
	asModifyData();
	<% End If %>
	<%' コマンドボタンの表示制御 %>
	<% If apintReadOnly = 0 Then %>
	$("img[name=imgCmdApprove]").show();
	$("img[name=imgCmdReject]").show();
	<% End If %>
	<% If apintUseSafetyFoodKubun = 1 And cfEqDeviceType(G_CON_DEVICE_PC) Then %>
	$("img[name=imgCmdRegistShohinInfo]").show();
	<% End If %>
	<% If apblnShowShowShohinInfo And cfEqDeviceType(G_CON_DEVICE_PC) Then %>
	$("img[name=imgCmdShowShohinInfo]").show();
	<% End If %>
	
	<%' コマンド部の横幅調整 %>
	csSetCommandWidth();
	<%' 読取専用によるボタン表示調整 %>
	<% If apintReadOnly = 1 Then %>
	$("img[name=imgModifyData]").css("visibility", "hidden");
	$("img[name=imgReset]").css("visibility", "hidden");
	$("img[name=imgReflectTanka]").css("visibility", "hidden");
	$("img[name=imgRecipeReset]").css("visibility", "hidden");
	$("img[name=imgHaisouReset]").css("visibility", "hidden");
	<% End If %>
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*  JS関数名    : asInitialize_shonin()
'*  機能概要    : 初期化用処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asInitialize_shonin() {
	<% If apintReadOnly < 1 Then %>
	$("#selShiiresakiCd").change();
	asChangeHaisouBumon();
	asCalculateBaika();
	asChangeUsableDateFrom();
	asChangeUsableDateTo();
	asChangeNewTankaBeginDate();
	asChangeEdit_NewTankaBeginDate();
	asChangeNewFurikaeTankaBeginDate();
	<% End If %>
	<% If apblnUseNKaKubun Then %>
	asSetTankaN(($("#hidEnableTanka_2").val() == 1), ($("#hidEnableTanka_3").val() == 1));
	<% End If %>
}
<%
'************************************************************************
'*	JS関数名    : asOnChangeKigyoShokuzaiName
'*	機能概要    : 企業食材名称変更時の処理
'*	引数        : 無し
'*	備考        : 
'*              : Rev 14.5.30 入力チェックの追加 by 佐藤
'************************************************************************
%>
function asOnChangeKigyoShokuzaiName() {
	if ($("#txtKigyoShokuzaiName").val() != "") {
	    if (!afValidate_Action_ByKey("KigyoShokuzaiName")) { return false; }
	}
}
<%
'************************************************************************
'*	JS関数名    : asOnChangeKigyoShokuzaiKanaName
'*	機能概要    : 企業食材ｶﾅ名称変更時の処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.5.30 入力チェックの追加 by 佐藤
'************************************************************************
%>
function asOnChangeKigyoShokuzaiKanaName() {
	if ($("#txtKigyoShokuzaiKanaName").val() != "") {
	    if (!afValidate_Action_ByKey("KigyoShokuzaiKanaName")) { return false; }
	}
}
<%
'************************************************************************
'*	JS関数名    : asOnBlurGyoshaShokuzaiName
'*	機能概要    : 業者食材名称フォーカス遷移時の処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14. 5.30 フォーカス遷移時に入力チェック追加 by 佐藤
'************************************************************************
%>
function asOnBlurGyoshaShokuzaiName() {
	if ($("#txtGyoshaShokuzaiName").val() != "") {
	    if (!afValidate_Action_ByKey("GyoshaShokuzaiName")) { return false; }
	}
}
<%
'************************************************************************
'*	JS関数名    : asOnBlurGyoshaShokuzaiKanaName
'*	機能概要    : 業者食材ｶﾅ名称フォーカス遷移時の処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14. 5.30 フォーカス遷移時に入力チェック追加 by 佐藤
'************************************************************************
%>
function asOnBlurGyoshaShokuzaiKanaName() {
	if ($("#txtGyoshaShokuzaiKanaName").val() != "") {
	    if (!afValidate_Action_ByKey("GyoshaShokuzaiKanaName")) { return false; }
	}
}
<%
'************************************************************************
'*	JS関数名    : asOnBlurKikakuName
'*	機能概要    : 規格フォーカス遷移時の処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14. 5.30 フォーカス遷移時に入力チェック追加 by 佐藤
'************************************************************************
%>
function asOnBlurKikakuName() {
	if ($("#txtKikakuName").val() != "") {
	    if (!afValidate_Action_ByKey("KikakuName")) { return false; }
	}
}
<%
'************************************************************************
'*	JS関数名    : asOnBlurKikakuKanaName
'*	機能概要    : 規格ｶﾅ名称フォーカス遷移時の処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14. 5.30 フォーカス遷移時に入力チェック追加 by 佐藤
'************************************************************************
%>
function asOnBlurKikakuKanaName() {
	if ($("#txtKikakuKanaName").val() != "") {
	    if (!afValidate_Action_ByKey("KikakuKanaName")) { return false; }
	}
}
// -->
</script>
<%
End Sub
%>
