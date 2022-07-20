<!-- kensaku_js -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 環境設定画面
'*  備考        : 
'*  更新履歴    : Rev 11.7.8  新規作成 by 吉村
'*              : Rev 18.7.11  No.18_011 棚卸数の原価への反映と食材管理マスタの改修(s-833)・Ajaxタイムアウト無しに修正 by 吉村
'*              : Rev 19.9.6   No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'*              : Rev 22.7.19  V2A9-306 売上日報入力の機能追加 by 吉村
'************************************************************************

Sub asMake_JavaScript()
'************************************************************************
'*	関数名			: Sub asMake_JavaScript
'*	機能概要		: 環境設定画面のJavaScript作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
Dim xIdx

'************************************************************************
'*	Javascript関数名: -
'*	機能概要		: 初期ロード処理・コマンドボタン定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
%>
$(document).ready(function(){
	asjInitialize();
});
$(function() {
	// ○コマンド左側
	
	// ○コマンド右側
	// 更新ボタン押下時処理
	// ダウンロードボタン押下時処理
	$("#imgDownload").click(function(){
		asjDownload(true);
	});
	// プレビューボタン押下時処理
	$("#imgPreview").click(function(){
		asjDownload(false);
	});
	// ○タイトル右側ボタン
	$("#idSearchLayer").click(function () {
		$("#divKensaku").toggle()
			if ($("#divKensaku").is(':visible')){
			    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>");
			    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
			}else{
			    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
			    $("#idSearchLayer").attr("alt","出力条件を表示します");
			}
        });
})
<%
'************************************************************************
'*	Javascript関数名: asjInitialize
'*	機能概要		: 初期化処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
%>
function asjInitialize() {
	$("#idFromYear").val(apintTar820_InitDayY);
	$("#idFromMonth").val(apintTar820_InitDayM);
	$("#idFromDay").val(apintTar820_InitDayD);
	var xTemplate = csGetCookie("DefaultTemplate");
	if (xTemplate != "") {
		$("#selTemplate").val(xTemplate);
	}
	asjOnChangeTemplate();
	asjGetYoubi();
}
<%
'------ ○コマンド右側
'************************************************************************
'*	Javascript関数名: asjDownload
'*	機能概要		: ダウンロード処理呼び出し
'*	引数			: isDownload：true:ダウンロード、false:プレビュー
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'*                  : Rev 19.9.6   No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'************************************************************************
%>
function asjDownload(isDownload) {
var xYear;
var xMonth;
var xDay;
var xSelKigyo;
var xTempoList;
	$("#divMeisaiBlock").html("");
	
	xYear = frmMain.selYear;
	xMonth = frmMain.selMonth;
	xDay = frmMain.selDay;
	<%'年チェック%>
	if (!csjCheckYear()) {
		return false;
	}
	<%'対象日・日付妥当性チェック%>
	if (!csFuncChkDate(xYear, xMonth, xDay)) {
		xYear.focus();
		return false;
	}
	<%	If SESSION("PROCID") = "TAR821" Or SESSION("PROCID") = "TAR822" Then %>
	xSelKigyo = $("#idKigyoSelector").val();
	<%	Else %>
	xSelKigyo = "0";
	<%	End If %>
	<%	If CStr(SESSION("wk_ComType")) = CON_TENPO Then %>
	xTempoList = "0";
	<%	Else %>
	<%'店舗名・入力チェック%>
	var xTenpoValues = $("#idTenpoSelector").val() || [];
	if (xTenpoValues.length == 0) {
		<%'店舗名を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "店舗名"));
		$("#idTenpoSelector").focus();
		return false;
	}
	if ($("#idTenpoSelectoeOption_0").attr("selected")) {
		$("#idTenpoSelector > *").attr("selected","true");
		$("#idTenpoSelectoeOption_0").removeAttr("selected");
		xTenpoValues = $("#idTenpoSelector").val() || [];
	}
	if (xTenpoValues.length > <% = P_CON_TENPO_SEL_MAX %>) {
		<%'店舗名は最大10件まで選択できます%>
		alert(cfReplaceMessage(MSG_ERR011, "店舗名", "<% = P_CON_TENPO_SEL_MAX %>"));
		$("#idTenpoSelector").focus();
		return false;
	}
	xTempoList = xTenpoValues.join(",");
	<%	End If %>
	<%'alert("targetDate=[" + xYear.value + "/" + xMonth.value + "/" + xDay.value + "]\n" + "tenpoList=[" + xTenpoValues.join(",") + "]\n" + "template=[" + $("#selTemplate").val() + "]");%>
	csSetCookie("DefaultTemplate",$("#selTemplate").val());
	<%'Wait画像表示%>
	$("#Ajax_divWait").show();
	<%'検索条件非表示%>
	if ($("#divKensaku").is(':visible')){
		$("#idSearchLayer").click();
	}
	<%'ボタンを使用不可に%>
	$("#imgDownload").toggle(false);
	$("#imgPreview").toggle(false);
    $("#imgBackToMenu").toggle(false);
    $("#idSearchLayer").toggle(false);
	<%'ダウンロード非同期通信開始%>
	asjDLAjax_Start("",
					xYear.value + "/" + xMonth.value + "/" + xDay.value,
					$("#idSelect_Common_Mode").val(),
					xSelKigyo,
					xTempoList,
					$("#selTemplate").val(),
					"", "")
	return true;
}
<%
'************************************************************************
'*  JS関数名    : asjDLAjax_Start
'*  機能概要    : ダウンロード非同期通信開始処理
'*  引数        : xCreateDate 作成日時
'*              : xTargetDate 対象日
'*              : xFcMode FCﾓｰﾄﾞ(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR本部)
'*              : xSelKigyo 企業選択
'*              : xTenpoList 店舗選択
'*              : xTemplateId ﾃﾝﾌﾟﾚｰﾄID
'*              : xFilePath 出力ﾌｧｲﾙパス
'*              : xShoriId 処理ID(日報内訳・明細時のみ)
'*  備考        :
'*  更新履歴    : Rev 11.7.8  新規作成 by 吉村
'*              : Rev 18.7.11  No.18_011 棚卸数の原価への反映と食材管理マスタの改修(s-833)・Ajaxタイムアウト無しに修正 by 吉村
'*              : Rev 22.7.19  V2A9-306 売上日報入力の機能追加 by 吉村
'************************************************************************
%>
function asjDLAjax_Start(xCreateDate, xTargetDate, xFcMode, xSelKigyo, xTenpoList, xTemplateId, xFilePath, xShoriId) {
	<%'ajax設定%>
	$.ajaxSetup({timeout:0, type:"GET"});
	<%'ajax処理開始%>
	$("#divMeisaiBlock").load
		(  "../tar820/status.asp #divResult"
		 , {
		   ShoriId		: xShoriId,
		   CreateDate	: xCreateDate,
		   TargetDate	: xTargetDate,
		   FcMode		: xFcMode,
		   SelKigyo		: xSelKigyo,
		   TenpoList	: xTenpoList,
		   TemplateId	: xTemplateId,
		   FilePath		: xFilePath
		 }
		 , function(text, status) {asjDLAjax_CallBack(text, status);}
		);
	$("#divDebugBlock").html("");
}

<%
'************************************************************************
'*  JS関数名    : asjDLAjax_CallBack
'*  機能概要    : ダウンロード非同期通信終了時処理(loadのコールバック)
'*  引数        : text 応答テキスト
'*              : status 結果ステータス
'*  備考        :
'*  更新履歴    : Rev 11.7.8  新規作成 by 吉村
'*              : Rev 22.7.19  V2A9-306 売上日報入力の機能追加 by 吉村
'************************************************************************
%>
function asjDLAjax_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {
		return;
	}
	var xInterval = <% = P_CON_INTERVAL_MSEC %>;
	if (status == "success") {
		// 通信成功
		var xProgress	= $(text).find("#hidProgress").val();
		if (xProgress < 100) {
			var xCreateDate	= $(text).find("#hidCreateDate").val();
			var xTargetDate	= $(text).find("#hidTargetDate").val();
			var xFcMode		= $(text).find("#hidFcMode").val();
			var xSelKigyo	= $(text).find("#hidSelKigyo").val();
			var xTenpoList	= $(text).find("#hidTenpoList").val();
			var xTemplateId	= $(text).find("#hidTemplateId").val();
			var xFilePath	= $(text).find("#hidFilePath").val();
			var xShoriId	= $(text).find("#hidShoriId").val();
			setTimeout(function() {
			    asjDLAjax_Start(xCreateDate, xTargetDate, xFcMode, xSelKigyo, xTenpoList, xTemplateId, xFilePath, xShoriId);
			}, xInterval);
			return;
		}
		var xFileName = $(text).find("#hidFileName").val();
		if (xProgress == 100 && xFileName.substring(xFileName.length - 4) == ".pdf" ) {
			// PDFプレビュー
			var xUrl = "../tar820/pop_pdf.asp?hidPdfName=" + xFileName;
			var xOption = "width=900,height=600,left=50,top=50,menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
			window.open(xUrl, "", xOption);
		}
	} else {
		// 非同期通信に失敗しました
		alert(MSG_ERR010);
		window.console.log(text);
		<% If apblnDegugMode Then Response.Write "$(""#divDebugBlock"").html(text);" End If %>
	}
	// Wait画像非表示
	$("#Ajax_divWait").hide();
	// ボタンを使用可能に
	asjOnChangeTemplate();
}
<%
'************************************************************************
'*	Javascript関数名: asjOnChangeTemplate
'*	機能概要		: 出力ﾃﾝﾌﾟﾚｰﾄの選択更新
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'*                  : Rev 19.9.6   No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'************************************************************************
	If apTemplateListCnt > 0 Then
		Response.Write "var apTypeInfo = new Array();" & vbCrLf
		For xIdx = LBound(apTemplateListTbl, 2) To UBound(apTemplateListTbl, 2)
			Response.Write "apTypeInfo['" & apTemplateListTbl(0, xIdx) & "']=" & apTemplateListTbl(2, xIdx) & ";" & vbCrLf
		Next
	Else
		
	End If
%>
function asjOnChangeTemplate() {
	$("#imgDownload").toggle(false);
	$("#imgPreview").toggle(false);
	if (apTypeInfo) {
		if (apTypeInfo[String($("#selTemplate").val())] == 2) {
			$("#imgPreview").toggle(true);
		} else {
			$("#imgDownload").toggle(true);
		}
	}
    $("#imgBackToMenu").toggle(true);
    $("#idSearchLayer").toggle(true);
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjGetYoubi
'*	機能概要		: 曜日取得
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
%>
function asjGetYoubi() {
	<% csGetDayname "$('#idFromYear')[0]", "$('#idFromMonth')[0]", "$('#idFromDay')[0]","idYoubi" %>
}
<%
'************************************************************************
'*	Javascript関数名: asjReset
'*	機能概要		: 入力リセット
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
%>
function asjReset() {
	frmMain.reset();
	asjInitialize();
}
<%
End Sub
%>
