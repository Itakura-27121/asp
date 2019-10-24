<!-- gyosha_kigyo_shokuzai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_GyoshaKigyoShokuzai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_GyoshaKigyoShokuzai() 
'*  機能概要    : 業者企業食材マスタ画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'仕入先配送パターンセレクトボックスを利用
	Call csIncludeShiiresakiHaisouPatternSelectHeader_Param("selHaisouPatternCd", apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	<% If apintReadOnly = 0 Then %>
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
				$("#hidCommandName").val(xName);
				frmMeisai.submit();
				break;
			case "imgAddOptionalHaisouPattern":	// 『追加配送パターン設定』（ボタン）
				asOpenPopupOptionalHaisouPatternLayer(xName);
				break;
			case "imgOptionalHaisouPatternSettei":	// 『設定』（ボタン）
				asSaveOptionalHaisouPattern();
				break;
			case "imgReset":	// 『入力リセット』（ボタン）
				asReset_Main();
				asInitialize_gyosha_kigyo_shokuzai();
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
				asOpenCalendar("NewTankaBeginDate", "新単価開始日", asChangeNewTankaBeginDate, 720, 180);
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
	<%'カレンダーの設定 %>
	$("#txtUsableDateFrom_Y, #selUsableDateFrom_M, #selUsableDateFrom_D").change(asChangeUsableDateFrom);
	$("#txtUsableDateTo_Y, #selUsableDateTo_M, #selUsableDateTo_D").change(asChangeUsableDateTo);
	$("#txtNewTankaBeginDate_Y, #selNewTankaBeginDate_M, #selNewTankaBeginDate_D").change(asChangeNewTankaBeginDate);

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
	
	<%'リセット %>
	asInitialize_gyosha_kigyo_shokuzai();
	
	<%' コマンドボタンの表示制御 %>
	$("img[name=imgCmdUpdate]").show();
	<% End If %>
	
	<%' コマンド部の横幅調整 %>
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*  JS関数名    : asInitialize_gyosha_kigyo_shokuzai()
'*  機能概要    : 初期化用処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asInitialize_gyosha_kigyo_shokuzai() {
	$("#selShiiresakiCd").change();
	asCalculateBaika();
	asChangeUsableDateFrom();
	asChangeUsableDateTo();
	asChangeNewTankaBeginDate();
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
