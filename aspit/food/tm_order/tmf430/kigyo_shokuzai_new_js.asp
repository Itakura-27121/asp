<!-- kigyo_shokuzai_new_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_KigyoShokuzaiNew()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_KigyoShokuzaiNew() 
'*  機能概要    : 企業食材マスタ(新規登録)画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 14. 5.30 フォーカス遷移時に入力チェック追加（名称等） by 佐藤
'*              : Rev 14.1.28  フジファミリーズ「食材情報検索」対応 by 内田
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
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
				<%'一番上にScrollさせる %>
				$(window).scrollTop(0);
				
				<%'入力チェック処理 %>
				if (afValidate_Action(xName) == false) {break;};
				
				<%'確認画面へ遷移 %>
				$("#hidCheckDataList").val(afGetUseTabCheckDataList());
				$("#hidCommandName").val(xName);
				frmMeisai.submit();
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
			case "imgReset":	// 『入力リセット』（ボタン）
				asReset_Main();
				asInitialize_kigyo_shokuzai_new();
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
			case "imgAddTanka2":	// 『単価追加(単価２)』（ボタン）
				asSetTankaN(true, ($("#hidEnableTanka_3").val() == 1));
				break;
			case "imgAddTanka3":	// 『単価追加(単価３)』（ボタン）
				asSetTankaN(($("#hidEnableTanka_2").val() == 1), true);
				break;
			case "imgDeleteTanka2":	// 『単価削除(単価２)』（ボタン）
				if (!confirm("単価２を削除してよろしいですか？")) {
					break;
				}
				asSetTankaN(false, ($("#hidEnableTanka_3").val() == 1));
				break;
			case "imgDeleteTanka3":	// 『単価削除(単価３)』（ボタン）
				if (!confirm("単価３を削除してよろしいですか？")) {
					break;
				}
				asSetTankaN(($("#hidEnableTanka_2").val() == 1), false);
				break;
			case "imgUsableDateFrom_Calender":	// 『取扱開始日』（カレンダー）
				asOpenCalendar("UsableDateFrom", "取扱開始日", asChangeUsableDateFrom, 560, 180);
				break;
			case "imgUsableDateTo_Calender":	// 『取扱終了日』（カレンダー）
				asOpenCalendar("UsableDateTo", "取扱終了日", asChangeUsableDateTo, 590, 180);
				break;
			case "imgNewTankaBeginDate_Calender":	// 『新単価開始日』（カレンダー）
				asOpenCalendar("NewTankaBeginDate", "新単価開始日", asChangeNewTankaBeginDate, 750, 180);
				break;
			case "imgNewHanseihinBeginDate_Calender":	// 『新半製品開始日』（カレンダー）
				asOpenCalendar("NewHanseihinBeginDate", "新半製品開始日", asChangeNewHanseihinBeginDate, 500, 180);
				break;
			case "imgNewFurikaeTankaBeginDate_Calender":	// 『新振替単価開始日』（カレンダー）
				asOpenCalendar("NewFurikaeTankaBeginDate", "新振替単価開始日", asChangeNewFurikaeTankaBeginDate, 390, 180);
				break;
			case "imgHanseihinUsableBeginDateFrom_Calender":	// 『半製品取扱開始日』（カレンダー）
				asOpenCalendar("HanseihinUsableBeginDateFrom", "半製品取扱開始日", asChangeHanseihinUsableBeginDateFrom, 500, 180);
				break;
			case "imgHanseihinUsableBeginDateTo_Calender":	// 『半製品取扱終了日』（カレンダー）
				asOpenCalendar("HanseihinUsableBeginDateTo", "半製品取扱終了日", asChangeHanseihinUsableBeginDateTo, 500, 180);
				break;
		    case "imgCmdConfirm": // 『設定状況確認』（ボタン）
		        asPopupFunction("TMFK20");
		        break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	});
	<%'カレンダーの設定 %>
	$("#txtUsableDateFrom_Y, #selUsableDateFrom_M, #selUsableDateFrom_D").change(asChangeUsableDateFrom);
	$("#txtUsableDateTo_Y, #selUsableDateTo_M, #selUsableDateTo_D").change(asChangeUsableDateTo);
	$("#txtNewTankaBeginDate_Y, #selNewTankaBeginDate_M, #selNewTankaBeginDate_D").change(asChangeNewTankaBeginDate);
	$("#txtNewHanseihinBeginDate_Y, #selNewHanseihinBeginDate_M, #selNewHanseihinBeginDate_D").change(asChangeNewHanseihinBeginDate);
	$("#txtNewFurikaeTankaBeginDate_Y, #selNewFurikaeTankaBeginDate_M, #selNewFurikaeTankaBeginDate_D").change(asChangeNewFurikaeTankaBeginDate);
	$("#txtHanseihinUsableBeginDateFrom_Y, #selHanseihinUsableBeginDateFrom_M, #selHanseihinUsableBeginDateFrom_D").change(asChangeHanseihinUsableBeginDateFrom);
	$("#txtHanseihinUsableBeginDateTo_Y, #selHanseihinUsableBeginDateTo_M, #selHanseihinUsableBeginDateTo_D").change(asChangeHanseihinUsableBeginDateTo);
	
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

	<%'仕入先変更時の処理 %>
	$("#selShiiresakiCd").change(asOnChangeShiiresaki);
	<%'仕入先配送変更時の処理 %>
	$("#selHaisouPatternCd").change(asOnChangeHaisouPatternCd);
	
	<%'半製品区分変更時の処理 %>
	$("#selHanseihinKubun").change(asOnChangeHanseihinKubun);
	
	<%'配送部門変更時の処理 %>
	$("#selHaisouBumon").change(asChangeHaisouBumon);
	
	<%'在庫単位変更時の処理 %>
	$("#selHanseihinZaikoTani, #selHonbuZaikoTani").change(asChangeZaikoTani);
	<%'単価単位変更時の処理 %>
	$("#selTankaTani").change(asCompareTankaZaikoTani);
	
	<%'リセット %>
	asInitialize_kigyo_shokuzai_new();
	
	<%'コマンドボタンの表示制御 %>
	$("img[name=imgCmdUpdate]").show();
	$("img[name=imgCmdConfirm]").show();
	<%'コマンド部の横幅調整 %>
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*  JS関数名    : asInitialize_kigyo_shokuzai_new()
'*  機能概要    : 初期化用処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'************************************************************************
%>
function asInitialize_kigyo_shokuzai_new() {
	asOnChangeHanseihinKubun();
	asChangeHaisouBumon();
	asChangeUsableDateFrom();
	asChangeUsableDateTo();
	asChangeNewTankaBeginDate();
	asChangeNewHanseihinBeginDate();
	asChangeHanseihinUsableBeginDateTo();
	asChangeHanseihinUsableBeginDateFrom();
	asChangeNewFurikaeTankaBeginDate();
}

<%
'************************************************************************
'*	JS関数名    : asOnChangeHanseihinKubun
'*	機能概要    : 半製品区分変更時の処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 18.7.11  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
%>
function asOnChangeHanseihinKubun() {
	switch ($("#selHanseihinKubun").val()) {
	case "<% = P_CON_HANSEIHIN_KUBUN_SHOKUZAI %>":
		$("table.tblHanseihinKubun_Shokuzai").show();
		$("table.tblHanseihinKubun_Hanseihin").hide();
		$("tr.trHanseihinKubun_Shokuzai").show();
		<%If apintUseSafetyFoodKubun = 1 Then %>
		$("td.cell_HanseihinKubun_Shokuzai").show();
		<% End If %>
		<% If apblnEnableShokuzaiOyaCd Then %>
		$("td.cell_ShokuzaiOyaCd").show();
		$("td.cell_ShokuzaiOyaCdHide").hide();
		<% End If %>
		break;
	case "<% = P_CON_HANSEIHIN_KUBUN_HANSEIHIN %>":
		$("table.tblHanseihinKubun_Shokuzai").hide();
		$("table.tblHanseihinKubun_Hanseihin").show();
		$("tr.trHanseihinKubun_Shokuzai").hide();
		<%If apintUseSafetyFoodKubun = 1 Then %>
		$("td.cell_HanseihinKubun_Shokuzai").hide();
		<% End If %>
		<% If apblnEnableShokuzaiOyaCd Then %>
		$("td.cell_ShokuzaiOyaCd").hide();
		$("td.cell_ShokuzaiOyaCdHide").show();
		<% End If %>
		break;
	}
	$("#selShiiresakiCd").change();
	asCompareTankaZaikoTani();
}
<%
'************************************************************************
'*	JS関数名    : asOnChangeKigyoShokuzaiName
'*	機能概要    : 企業食材名称変更時の処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.5.30 入力チェックの追加 by 佐藤
'************************************************************************
%>
function asOnChangeKigyoShokuzaiName() {
	var xTarget = $("#txtGyoshaShokuzaiName");
	
	if ($("#txtKigyoShokuzaiName").val() != "") {
	    if (!afValidate_Action_ByKey("KigyoShokuzaiName")) { return false; }
	}
	
	if (xTarget.length > 0 && xTarget.val() == "") {
		xTarget.val($("#txtKigyoShokuzaiName").val());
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
	var xTarget = $("#txtGyoshaShokuzaiKanaName");

	if ($("#txtKigyoShokuzaiKanaName").val() != "") {
	    if (!afValidate_Action_ByKey("KigyoShokuzaiKanaName")) { return false; }
	}

	if (xTarget.length > 0 && xTarget.val() == "") {
		xTarget.val($("#txtKigyoShokuzaiKanaName").val());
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
