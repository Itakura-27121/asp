<!-- Rev 17.4.26 vbs_javascript.asp -->
<%
'************************************************************************
'*  モジュール名	: TA共通Javascrpt
'*  機能概要		: 
'*  備考			: 
'*  更新履歴		: Rev 11.6.22 新規作成 by 鈴木
'************************************************************************
%>

<%
Sub csIncludeCommonJavascript_Ta()
'************************************************************************
'*  関数名　　: Sub csIncludeCommonJavascript_Ta() 
'*  機能概要　: Ta用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.6.22 新規作成 by 鈴木
'*          　: Rev 17.4.26 IE=Edgeでattrが対応してなかったためpropに変更 by 吉村み
'************************************************************************
%>
<script Language="JavaScript">
<!--

var agblnTaCommon_DateFromExist     // 日付開始セレクトの存在フラグ
var agblnTaCommon_DateToExist       // 日付終了セレクトの存在フラグ
var agintTaCommon_InitNendoY_From   // 初期選択年(年度From)
var agintTaCommon_InitGatsudoY_From // 初期選択年(月度From)
var agintTaCommon_InitGatsudoM_From // 初期選択月(月度From)
var agintTaCommon_InitDayY_From     // 初期選択年(日From)
var agintTaCommon_InitDayM_From     // 初期選択月(日From)
var agintTaCommon_InitDayD_From     // 初期選択日(日From)
var agintTaCommon_InitNendoY_To     // 初期選択年(年度To)
var agintTaCommon_InitGatsudoY_To   // 初期選択年(月度To)
var agintTaCommon_InitGatsudoM_To   // 初期選択月(月度To)
var agintTaCommon_InitDayY_To       // 初期選択年(日To)
var agintTaCommon_InitDayM_To       // 初期選択月(日To)
var agintTaCommon_InitDayD_To       // 初期選択日(日To)
var agintTaCommon_CalendarMaxY_From // カレンダー選択可能最大年(From)
var agintTaCommon_CalendarMinY_From // カレンダー選択可能最小年(From)
var agintTaCommon_CalendarMaxY_To   // カレンダー選択可能最大年(To)
var agintTaCommon_CalendarMinY_To   // カレンダー選択可能最小年(To)

$(function(){
	
	// 日付セレクトの存在フラグをセット
	agblnTaCommon_DateFromExist = ($('#idTargetKikanArea_From').size() != 0)
	agblnTaCommon_DateToExist   = ($('#idTargetKikanArea_To').size() != 0)
    
    // 日付対象期間のラジオ変更時処理
	$("*[name=rdoDateKikan]").click(function(){
		if (agblnTaCommon_DateToExist) {
			switch ($(this).val()) {
				case "1": // 単
					$("#idTargetKikanArea_To select, #idTargetKikanArea_To input").attr("disabled", true);
					$("#idCalenderTo1").hide();
					$("#idCalenderTo2").show();
					break;
				case "2": // 範囲
					$("#idTargetKikanArea_To select, #idTargetKikanArea_To input").removeAttr("disabled");
					$("#idCalenderTo1").show();
					$("#idCalenderTo2").hide();
					break;
			}
		}
	})
	
    // 日付検索条件のラジオ変更時処理
	$("*[name=rdoDateJyoken]").click(function(){
		// 年度セレクトのOPTIONを更新
		if (agblnTaCommon_DateFromExist) { cfSetYearSelectOption(true); }
		if (agblnTaCommon_DateToExist)   { cfSetYearSelectOption(false); }
		// セレクトボックスの表示制御
		switch ($(this).val()) {
			case "1": // 年度
				if (agblnTaCommon_DateFromExist) {
					// 年選択のみ表示
					$("#idTargetKikanArea_From_Year label").html("年度");
					$("#idTargetKikanArea_From_Month").hide();
					$("#idTargetKikanArea_From_Day").hide();
					// 年選択の初期値をセット
					$("#idFromYear").val(agintTaCommon_InitNendoY_From);
				}
				if (agblnTaCommon_DateToExist) {
					// 年選択のみ表示
					$("#idTargetKikanArea_To_Year label").html("年度");
					$("#idTargetKikanArea_To_Month").hide();
					$("#idTargetKikanArea_To_Day").hide();
					// 年選択の初期値をセット
					$("#idToYear").val(agintTaCommon_InitNendoY_To);
				}
				// ラベル表示設定
				$("#lblDateKikan_1").html("単年指定");
				// 曜日条件を不活性化
				$("#idWeekDayJyokenArea input").attr("disabled", true);
				break;
			case "2": // 月度
				if (agblnTaCommon_DateFromExist) {
					// 年月選択を表示
					$("#idTargetKikanArea_From_Year label").html("年");
					$("#idTargetKikanArea_From_Month").show();
					$("#idTargetKikanArea_From_Month label").html("月度");
					$("#idTargetKikanArea_From_Day").hide();
					// 年月選択の初期値をセット
					$("#idFromYear").val(agintTaCommon_InitGatsudoY_From);
					$("#idFromMonth").val(agintTaCommon_InitGatsudoM_From);
				}
				if (agblnTaCommon_DateToExist) {
					// 年月選択を表示
					$("#idTargetKikanArea_To_Year label").html("年");
					$("#idTargetKikanArea_To_Month").show();
					$("#idTargetKikanArea_To_Month label").html("月度");
					$("#idTargetKikanArea_To_Day").hide();
					// 年月選択の初期値をセット
					$("#idToYear").val(agintTaCommon_InitGatsudoY_To);
					$("#idToMonth").val(agintTaCommon_InitGatsudoM_To);
				}
				// ラベル表示設定
				$("#lblDateKikan_1").html("単月指定");
				// 曜日条件を不活性化
				$("#idWeekDayJyokenArea input").attr("disabled", true);
				break;
			case "3": // 日(同日)
			case "4": // 日(同曜日)
				if (agblnTaCommon_DateFromExist) {
					// 年月日選択を表示
					$("#idTargetKikanArea_From_Year label").html("年");
					$("#idTargetKikanArea_From_Month").show();
					$("#idTargetKikanArea_From_Month label").html("月");
					$("#idTargetKikanArea_From_Day").show();
					// 年月日選択の初期値をセット
					$("#idFromYear").val(agintTaCommon_InitDayY_From);
					$("#idFromMonth").val(agintTaCommon_InitDayM_From);
					$("#idFromDay").val(agintTaCommon_InitDayD_From);
					// 開始日の曜日セット
					cfGetYoubi_From();
				}
				if (agblnTaCommon_DateToExist) {
					// 年月日選択を表示
					$("#idTargetKikanArea_To_Year label").html("年");
					$("#idTargetKikanArea_To_Month").show();
					$("#idTargetKikanArea_To_Month label").html("月");
					$("#idTargetKikanArea_To_Day").show();
					// 年月日選択の初期値をセット
					$("#idToYear").val(agintTaCommon_InitDayY_To);
					$("#idToMonth").val(agintTaCommon_InitDayM_To);
					$("#idToDay").val(agintTaCommon_InitDayD_To);
					// 終了日の曜日セット
					cfGetYoubi_To();
				}
				// ラベル表示設定
				$("#lblDateKikan_1").html("単日指定");
				// 曜日条件を活性化
				$("#idWeekDayJyokenArea input").removeAttr("disabled");
				break;
		}
	})
	
	
	// 初期化処理
	cfInitDateSelect();
	
})

// 日付セレクト初期化
function cfInitDateSelect() {
	// 日付範囲条件の初期処理
	if ($("*[name=rdoDateKikan]").size() != 0) {
		$("*[name=rdoDateKikan]:checked").trigger("click");
	}
	// 日付検索条件の初期処理
	if ($("*[name=rdoDateJyoken]").size() != 0) {
		$("*[name=rdoDateJyoken]:checked").trigger("click");
	} else {
		if (agblnTaCommon_DateFromExist) { cfSetYearSelectOption(true); }
		if (agblnTaCommon_DateToExist)   { cfSetYearSelectOption(false); }
	}
	// 開始日の曜日セット
	if (agblnTaCommon_DateFromExist) {
		cfGetYoubi_From();
	}
	// 終了日の曜日セット
	if (agblnTaCommon_DateToExist) {
		cfGetYoubi_To();
	}
}

// 開始日の曜日取得
function cfGetYoubi_From() {
	<% csGetDayname "$('#idFromYear')[0]", "$('#idFromMonth')[0]", "$('#idFromDay')[0]","idFromYoubi" %>
}

// 終了日の曜日取得
function cfGetYoubi_To() {
	<% csGetDayname "$('#idToYear')[0]", "$('#idToMonth')[0]", "$('#idToDay')[0]","idToYoubi" %>
}

// 年セレクトのOPTIONを設定する
function cfSetYearSelectOption(xFlagFrom) {
	// 管理者の場合処理を抜ける
	<%If Trim(CStr(Session("ComType"))) = "1" Then%>
	return;
	<%End If%>
	// 年セレクトの最小、最大値を取得
	var xMax;
	var xMin;
	switch ($("*[name=rdoDateJyoken]:checked").val()) {
		case "1": // 年度
			if (xFlagFrom == true) {
				xMax = parseInt($("#idTaCommon_MaxYear_Nendo_From").val());
				xMin = parseInt($("#idTaCommon_MinYear_Nendo_From").val());
			} else {
				xMax = parseInt($("#idTaCommon_MaxYear_Nendo_To").val());
				xMin = parseInt($("#idTaCommon_MinYear_Nendo_To").val());
			}
			break;
		case "2": // 月度
			if (xFlagFrom == true) {
				xMax = parseInt($("#idTaCommon_MaxYear_Gatsudo_From").val());
				xMin = parseInt($("#idTaCommon_MinYear_Gatsudo_From").val());
			} else {
				xMax = parseInt($("#idTaCommon_MaxYear_Gatsudo_To").val());
				xMin = parseInt($("#idTaCommon_MinYear_Gatsudo_To").val());
			}
			break;
		default: // 日
			if (xFlagFrom == true) {
				xMax = parseInt($("#idTaCommon_MaxYear_Day_From").val());
				xMin = parseInt($("#idTaCommon_MinYear_Day_From").val());
			} else {
				xMax = parseInt($("#idTaCommon_MaxYear_Day_To").val());
				xMin = parseInt($("#idTaCommon_MinYear_Day_To").val());
			}
			break;
	}
	// 数値ではない場合、初期値を取得
	if (isNaN(xMin) == true) {
		if (xFlagFrom == true) {
			xMin = agintTaCommon_CalendarMinY_From;
		} else {
			xMin = agintTaCommon_CalendarMinY_To;
		}
	}
	if (isNaN(xMax) == true) {
		if (xFlagFrom == true) {
			xMax = agintTaCommon_CalendarMaxY_From;
		} else {
			xMax = agintTaCommon_CalendarMaxY_To;
		}
	}
	// OPTION文字列の作成
	var xOption = [];
	for (i=xMin; i<=xMax; i++) {
		xOption.push("<option value='" + i + "'>" + i + "</option>");
	}
	// 作成した文字列の返却
	if (xFlagFrom == true) {
		$("#idFromYear").html(xOption.join(""));
		$("#idFromYear").width(); // IE6のエラー回避
	} else {
		$("#idToYear").html(xOption.join(""));
		$("#idToYear").width(); // IE6のエラー回避
	}
}

//管理者の場合の年のチェック
function csjCheckYear(){
	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 2999;
	
	if ($("#idFromYear").val() < J_MIN_YEAR){
		$("#idFromYear").focus();
		alert(MSG_ERR012);
		return false;
	}

	if (J_MAX_YEAR < $("#idFromYear").val()){
		$("#idFromYear").focus();
		alert(MSG_ERR012);
		return false;
	}

	if ($("#idToYear").prop("disabled") == false){
		if ($("#idToYear").val() < J_MIN_YEAR){
			$("#idToYear").focus();
			alert(MSG_ERR012);
			return false;
		}

		if (J_MAX_YEAR < $("#idToYear").val()){
			$("#idToYear").focus();
			alert(MSG_ERR012);
			return false;
		}
	}
	
	return true;
}
//-->
</script>
<%
End Sub
%>
