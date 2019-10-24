<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_WorkTime()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_WorkTime() 
'*  機能概要    : 月/労働時間(ﾚｲﾔｰ)のJavascriptを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
	'共通のJavascriptを読み込み
	Call csSetCookie()
	Call csGetCookie()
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
			case "imgSubSearch":	// 『検索』（コマンド）
				//入力チェック
				if(!asCheckInput_WorkTime_Kensaku()){
					break;
				};

				// クッキー値保存
				asjSetCookie_WorkTimeLayer();

				// 検索実行
				asSearchWorkTimeMeisai();

				break;

			case "imgShortSave":	// 『一時保存』（コマンド）
			
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				// 一時保存実行
				asSaveWorkTime();

				break;

			case "imgShortDelete":	// 『一時削除』（コマンド）
			
				if (!confirm(MSG_COMF004)) {
					break;
				}

				// 一時削除実行
				asDeleteWorkTime();

				break;

			case "imgSubClear":	// 『クリア』ボタン
				// フォーム値のリセット
				frmWorkTimeSearch.reset();
				
				// Cookie読込
				asjLoadCookie_WorkTimeLayer();
				afChangeTourokuMethod();
				afChangeSettingMethod();

				break;
			
			case "imgResetWorkTimeSearchMeisai":	// 『入力リセット』ボタン
				// フォーム値のリセット
				frmWorkTimeSearchMeisai.reset();
				
				//再計算
				if($("#hidNornalSetting").val()=="1"){
					asxKeisan_Syain();
					asxKeisan_PA();
				}
				if($("#hidRyugakuSetting").val()=="1"){
					asxKeisan_Ryugaku();
				}
				
				break;

			case "btnMinimize":	// 『表示切替』ボタン
				asChangeKensakuDisplay()

				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})

})




<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

/*
入力チェック
*/
function asCheckInput_WorkTime_Kensaku() {
	
	//表示内容
	if(!($("#intNornalSetting:checked").val() == "1" || $("#intRyugakuSetting:checked").val() == "1")){
		alert("<% = P_CON_DISPNAIYOU_CHECK%>")
		$("#intNornalSetting").focus();
		return false;
	}

	//年度設定
	if($("input[name=intTourokuMethod]:checked").val()=="<%= P_CON_COPY_TOUROKU%>"){
		if(($("input[name=intSettingMethod]:checked").val() == "<%= P_CON_NENDO_SETTING%>" && $("#idCopyMotoYear option:selected").val() == $("#idSetteiYear option:selected").val())
		 || ($("input[name=intSettingMethod]:checked").val() == "<%= P_CON_KIHON_SETTING%>" && $("#idCopyMotoYear option:selected").val() == "0")){
			alert("<% = P_CON_MSG_SAME_YEAR_CHECK%>")
			$("#idCopyMotoYear").focus();
			return false;
		}
	}
	return true;
}

/*
	検索実行(ajax)
*/
function asSearchWorkTimeMeisai() {
	$("#idMessageBlock_WorkTime").hide(); //コメント表示div
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	// Ajax実行
	$.ajaxSetup({timeout:100000, type:"POST"});

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  intHenkeiWork       : "<%= apintHenkeiWork %>"
		, strYearStartDate	  : "<%= apstrYearStartDate %>"
		, strCreateDate		  : "<%= apstrCreateDate %>"
		, intPatternCD		  : $("#hidPatternCd_Warn_Syokichi").val()
		, intTourokuMethod	  : $("input[name=intTourokuMethod]:checked").val()
		, intSettingMethod    : $("input[name=intSettingMethod]:checked").val()
		, idSetteiYear        : $("#idSetteiYear option:selected").val()
		, idCopyMotoYear      : $("#idCopyMotoYear option:selected").val()
		, intNornalSetting    : $("#intNornalSetting:checked").val()
		, intRyugakuSetting   : $("#intRyugakuSetting:checked").val()
		, intPortal_ErrorCd   : "<%= apintPortal_ErrorCd %>"
		, intPortal_FcMode	  : "<%= apintPortal_FcMode %>"
		, strPortal_SessionID : "<%= apstrPortal_SessionID %>"
		, intWarningDetailsSelectFlg : "<%= apintWarningDetailsSelectFlg %>"
	}

	$("#idSetWorkTimeLayerMeisai").load
		(  "../tbf000/configWarningDetails_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asSearchWorkTimeMeisai_CallBack(text, status);}
		);
}

function asSearchWorkTimeMeisai_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		
		if($("#hidstrResultMsg").val()==""){
			// 明細Divを表示化
			$("#idSetWorkTimeLayerMeisai").show();
			
			//再計算
			if($("#hidNornalSetting").val()=="1"){
				asxKeisan_Syain();
				asxKeisan_PA();
			}
			if($("#hidRyugakuSetting").val()=="1"){
				asxKeisan_Ryugaku();
			}
		}else{
			<%' メッセージ表示 '%>
			afShowMessage_WorkTime($("#hidstrResultMsg").val())
		}
		
		//検索条件部非表示
		 asjToggleSearchLayer(false)
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();
}


/*
	一時保存(ajax)
*/
function asSaveWorkTime() {
	var xSyainValue_ShiftData   = new Array();
	var xPAValue_ShiftData      = new Array();
	var xSyainValue_KintaiData  = new Array();
	var xPAValue_KintaiData     = new Array();
	var xSyainValue_RoukiData   = new Array();
	var xPAValue_RoukiData      = new Array();
	var xRyugakuValue_ShiftData = new Array();
	var xRyugakuValue_KintaiData= new Array();
	var xRyugakuValue_RoukiData = new Array();

	// Wait画像表示
	$("#Ajax_divWait").show();
	// Ajax実行
	$.ajaxSetup({timeout:100000, type:"POST"});
	
	if($("#hidNornalSetting").val()=="1"){
	<%'一般設定%>
		for(var xIdx=0 ; xIdx < 12; xIdx++){
			//警告_シフト_一般(社員)
			xSyainValue_ShiftData.push(parseInt($("#txtSyainValue_Shift_" + xIdx).val()))
			//警告_シフト_一般(PA)
			xPAValue_ShiftData.push(parseInt($("#txtPAValue_Shift_" + xIdx).val()))
			//警告_勤怠_一般(社員)
			xSyainValue_KintaiData.push(parseInt($("#txtSyainValue_Kintai_" + xIdx).val()))
			//警告_勤怠_一般(PA)
			xPAValue_KintaiData.push(parseInt($("#txtPAValue_Kintai_" + xIdx).val()))
			//労基限度_勤怠_一般(社員)
			xSyainValue_RoukiData.push(parseInt($("#txtSyainValue_Rouki_" + xIdx).val()))
			//労基限度_勤怠_一般(PA)
			xPAValue_RoukiData.push(parseInt($("#txtPAValue_Rouki_" + xIdx).val()))
		}
	}
	
	if($("#hidRyugakuSetting").val()=="1"){
	<%'留学設定%>
		for(var xIdx=0 ; xIdx < 12; xIdx++){
			//警告_シフト_一般(留学生)
			xRyugakuValue_ShiftData.push(parseInt($("#txtRyugakuValue_Shift_" + xIdx).val()))
			//警告_勤怠_一般(留学生)
			xRyugakuValue_KintaiData.push(parseInt($("#txtRyugakuValue_Kintai_" + xIdx).val()))
			//労基限度_勤怠_一般(留学生)
			xRyugakuValue_RoukiData.push(parseInt($("#txtRyugakuValue_Rouki_" + xIdx).val()))
		}
	}
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  intHenkeiWork         : "<%= apintHenkeiWork %>"
		, strYearStartDate	    : "<%= apstrYearStartDate %>"
		, strCreateDate		    : "<%= apstrCreateDate %>"
		, intPatternCD		    : $("#hidPatternCd_Warn_Syokichi").val()
		, idSetteiYear          : $("#hidSetteiYear").val()
		, intNornalSetting      : $("#hidNornalSetting").val()
		, intRyugakuSetting     : $("#hidRyugakuSetting").val()
		, intStartMonth         : $("#hidStartMonth").val()
		, intPortal_FcMode	    : "<%= apintPortal_FcMode %>"
		, strPortal_SessionID   : "<%= apstrPortal_SessionID %>"
		, strSourceId           : "short_save"
		, SyainValue_Shift      : xSyainValue_ShiftData.join(",")
		, PAValue_Shift         : xPAValue_ShiftData.join(",")
		, SyainValue_Kintai     : xSyainValue_KintaiData.join(",")
		, PAValue_Kintai        : xPAValue_KintaiData.join(",")
		, SyainValue_Rouki      : xSyainValue_RoukiData.join(",")
		, PAValue_Rouki         : xPAValue_RoukiData.join(",")
		, RyugakuValue_Shift    : xRyugakuValue_ShiftData.join(",")
		, RyugakuValue_Kintai   : xRyugakuValue_KintaiData.join(",")
		, RyugakuValue_Rouki    : xRyugakuValue_RoukiData.join(",")
	}

	$("#idSetWorkTimeLayerMeisai").load
		(  "../tbf000/configWarningDetails_layer_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asSaveDelWorkTime_CallBack(text, status);}
		);
}

function asSaveDelWorkTime_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		try {
			var xResult = $.parseJSON(text);
			<%' メッセージ表示 '%>
			afShowMessage_WorkTime(xResult.strResultMessage)

		} catch (e) {
			// 通信失敗
			alert(MSG_ERR010);
		}
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();
	//明細非表示
	$("#idSetWorkTimeLayerMeisai").hide();
}



/*
	一時削除(ajax)
*/
function asDeleteWorkTime() {
	// Wait画像表示
	$("#Ajax_divWait").show();
	// Ajax実行
	$.ajaxSetup({timeout:100000, type:"POST"});
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  intHenkeiWork         : "<%= apintHenkeiWork %>"
		, strYearStartDate	    : "<%= apstrYearStartDate %>"
		, strCreateDate		    : "<%= apstrCreateDate %>"
		, intPatternCD		    : $("#hidPatternCd_Warn_Syokichi").val()
		, idSetteiYear          : $("#hidSetteiYear").val()
		, intNornalSetting      : $("#hidNornalSetting").val()
		, intRyugakuSetting     : $("#hidRyugakuSetting").val()
		, intPortal_FcMode	    : "<%= apintPortal_FcMode %>"
		, strPortal_SessionID   : "<%= apstrPortal_SessionID %>"
		, strSourceId           : "short_delete"
	}

	$("#idSetWorkTimeLayerMeisai").load
		(  "../tbf000/configWarningDetails_layer_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asSaveDelWorkTime_CallBack(text, status);}
		);
}

/*
	再計算処理(社員)
*/
function asxKeisan_Syain(){
	var xSum_Shift  = 0
	var xSum_Kintai = 0
	var xSum_Rouki  = 0

	for(var xIdx=0 ; xIdx < 12; xIdx++){
		<%'警告_シフト_一般(社員)%>
		xSum_Shift = parseInt(xSum_Shift) + parseInt($("#txtSyainValue_Shift_" + xIdx).val())

		<%'警告_勤怠_一般(社員)%>
		xSum_Kintai = parseInt(xSum_Kintai) + parseInt($("#txtSyainValue_Kintai_" + xIdx).val())

		<%'労基限度_勤怠_一般(社員)%>
		xSum_Rouki = parseInt(xSum_Rouki) + parseInt($("#txtSyainValue_Rouki_" + xIdx).val())
	}
	$("#txtSyainValue_Sum_Shift").text(xSum_Shift)
	$("#txtSyainValue_Sum_Kintai").text(xSum_Kintai)
	$("#txtSyainValue_Sum_Rouki").text(xSum_Rouki)
}

/*
	再計算処理(一般)
*/
function asxKeisan_PA(){
	var xSum_Shift  = 0
	var xSum_Kintai = 0
	var xSum_Rouki  = 0
	
	for(var xIdx=0 ; xIdx < 12; xIdx++){
		<%'警告_シフト_一般(PA)%>
		xSum_Shift = parseInt(xSum_Shift) + parseInt($("#txtPAValue_Shift_" + xIdx).val())

		<%'警告_勤怠_一般(PA)%>
		xSum_Kintai = parseInt(xSum_Kintai) + parseInt($("#txtPAValue_Kintai_" + xIdx).val())
		
		<%'労基限度_勤怠_一般(PA)%>
		xSum_Rouki = parseInt(xSum_Rouki) + parseInt($("#txtPAValue_Rouki_" + xIdx).val())
	}
	$("#txtPAValue_Sum_Shift").text(xSum_Shift)
	$("#txtPAValue_Sum_Kintai").text(xSum_Kintai)
	$("#txtPAValue_Sum_Rouki").text(xSum_Rouki)
}

/*
	再計算処理(留学生)
*/
function asxKeisan_Ryugaku(){
	var xSum_Shift  = 0
	var xSum_Kintai = 0
	var xSum_Rouki  = 0

	for(var xIdx=0 ; xIdx < 12; xIdx++){
		<%'警告_シフト_一般(留学生)%>
		xSum_Shift = parseInt(xSum_Shift) + parseInt($("#txtRyugakuValue_Shift_" + xIdx).val())

		<%'警告_勤怠_一般(留学生)%>
		xSum_Kintai = parseInt(xSum_Kintai) + parseInt($("#txtRyugakuValue_Kintai_" + xIdx).val())
	
		<%'労基限度_勤怠_一般(留学生)%>
		xSum_Rouki = parseInt(xSum_Rouki) + parseInt($("#txtRyugakuValue_Rouki_" + xIdx).val())
	}
	$("#txtRyugakuValue_Sum_Shift").text(xSum_Shift)
	$("#txtRyugakuValue_Sum_Kintai").text(xSum_Kintai)
	$("#txtRyugakuValue_Sum_Rouki").text(xSum_Rouki)
}

/*
	更新後メッセージを表示する
*/
function afShowMessage_WorkTime(vMessage) {
	$("#spanMessage_WorkTime").html(vMessage);
	$("#idMessageBlock_WorkTime").show();
}
// -->
</script>
<%
End Sub
%>
<%
Sub asCreateChangeJavascriptHtml_WorkTime()
'************************************************************************
'*  関数名      : Sub asCreateChangeJavascriptHtml_WorkTime() 
'*  機能概要    : 月/労働時間(ﾚｲﾔｰ)のJavascriptを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
	'共通のJavascriptを読み込み
	Call csSetCookie()
	Call csGetCookie()
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>
$(function(){
	
	<%'登録方法変更時処理%>
	$("input[name=intTourokuMethod]").click(function(){
		afChangeTourokuMethod();
	})
	
	<%'設定条件変更時処理%>
	$("input[name=intSettingMethod]").click(function(){
		afChangeSettingMethod();
	})
	
	<%'複写元セレクト変更処理%>
	$("#idCopyMotoYear").change(function(){
		afChangeCopyMotoList();
	})
	
	<%'初期処理%>
	// Cookie読込
	asjLoadCookie_WorkTimeLayer();
	afChangeTourokuMethod();
	afChangeSettingMethod();
	afChangeCopyMotoList();

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

/*
登録方法変更時処理
*/
function afChangeTourokuMethod() {
	if($("input[name=intTourokuMethod]:checked").val()==<%=P_CON_NORMAL_TOUROKU%>){
    //通常登録
    	$("#tr_CopyMotoLine").hide()
	}else{
	//複写登録
		$("#tr_CopyMotoLine").show()
	}
}

/*
設定条件変更時処理
*/
function afChangeSettingMethod() {
	if($("input[name=intSettingMethod]:checked").val()==<%=P_CON_KIHON_SETTING%>){
    //基本設定
    	$("#idSetteiYear").attr("disabled","disabled")
	}else{
	//年度設定
		$("#idSetteiYear").removeAttr("disabled")
	}
}

/*
複写元セレクト変更処理
*/
function afChangeCopyMotoList() {
	if($("#idCopyMotoYear").val() == 0){
		$("#strNendo").text("")
	}else{
		$("#strNendo").text("年度")
	}
}

/*
検索条件入力部の表示切替
*/
function asChangeKensakuDisplay() {
	asjToggleSearchLayer($("#divHedderOpenClose").css("display") !== "block");
}
/*
検索条件入力部の表示設定
 */
function asjToggleSearchLayer(vFlg){
	if(vFlg){
		$("#divHedderOpenClose").show();
		//画像はCLOSEの画像に
		$("#btnMinimize").attr("src","<%=G_CON_IMG_BTN_MINIMIZE%>");
	}else{
		$("#divHedderOpenClose").hide();
		//画像はOPENの画像に
		$("#btnMinimize").attr("src","<%=G_CON_IMG_BTN_MAXIMIZE%>");
	}
}

/*
	Cookie保存
*/
function asjSetCookie_WorkTimeLayer(){
	csSetCookie("tbf000Setting_WorkTimeLayer", $("input[name=intSettingMethod]:checked").val());	//設定条件
}

/*
	Cookie読込
*/
function asjLoadCookie_WorkTimeLayer(){
	var xValue;
	
	//設定条件(ラジオボタン)	
	xValue = csGetCookie("tbf000Setting_WorkTimeLayer");
	if (xValue == "" || xValue == "undefined") {
		xValue = "<% = P_CON_KIHON_SETTING%>";
	}
	$("#intSettingMethod_" + xValue).attr("checked","checked");
}

// -->
</script>
<%
End Sub
%>
<%
Sub asCreateCheckJavascriptHtml_WorkTime()
'************************************************************************
'*  関数名      : Sub asCreateCheckJavascriptHtml_WorkTime() 
'*  機能概要    : 月/労働時間(ﾚｲﾔｰ)のJavascriptを出力する(Blur時処理)
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>
$(function(){
	
	<%'社員%>
	$("input[name=txtSyainValue_Shift], input[name=txtSyainValue_Kintai], input[name=txtSyainValue_Rouki]").blur(function(){
		// 入力検索条件をチェック
		if (asCheckInput_WorkTime_Meisai(this)) {
			//再計算
			asxKeisan_Syain();
		};
		
	});
	
	<%'PA%>
	$("input[name=txtPAValue_Shift], input[name=txtPAValue_Kintai], input[name=txtPAValue_Rouki]").blur(function(){
		// 入力検索条件をチェック
		if (asCheckInput_WorkTime_Meisai(this)) {
			//再計算
		asxKeisan_PA()
		};
	});
	
	<%'留学生%>
	$("input[name=txtRyugakuValue_Shift], input[name=txtRyugakuValue_Kintai], input[name=txtRyugakuValue_Rouki]").blur(function(){
		// 入力検索条件をチェック
		if (asCheckInput_WorkTime_Meisai(this)) {
			//再計算
			asxKeisan_Ryugaku();
		};
		
	});

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

/*
入力チェック
*/
function asCheckInput_WorkTime_Meisai(vObj) {
	
	if($(vObj).val() == ""){
		$(vObj).val("0")
	}
	
	//数値チェック
	if (!cfValidateIsNumeric(vObj)){return false} 
	//整数チェック
	if (!cfValidateMinus(vObj)){return false} 
	//桁数チェック
	if (!cfValidateIsNumeric2(vObj,3, 0)){return false} 
	
	return true;
}

// -->
</script>
<%
End Sub
%>