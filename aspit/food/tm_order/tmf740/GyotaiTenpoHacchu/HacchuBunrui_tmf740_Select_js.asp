<!-- HacchuBunrui_tmf740_Select_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  モジュール名    : HacchuBunrui_tmf740_Select_js.asp
'*  機能概要        : 発注分類セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.2.13 新規作成 by 原田
'************************************************************************

Sub asIncludeHacchuBunrui_tmf740_SelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub asIncludeHacchuBunrui_tmf740_SelectHeader_Param()
'*  機能概要    : 発注分類セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 発注分類セレクトボックスのID（例："idHacchuBunruiSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue        : 初期選択値
'*              : ・(ID名)_FlagNoSelect     : 選択無し表示フラグ(0:表示しない 1:表示する(初期値))
'*              : ・(ID名)_IdKigyoSelect    : 連動させる企業セレクトボックスのID(例："idKigyoSelector"・省略時連動無し)
'*              : ・(ID名)_IdGyotaiSelect   : 連動させる業態セレクトボックスのID(例："idGyotaiSelector"・省略時エラー)
'*              : ・(ID名)_IdTenpoSelect    : 連動させる店舗セレクトボックスのID(例："idTenpoSelector"・省略時エラー)
'*              : ・(ID名)_FlagKeepSelected : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・業態発注分類の場合
'*              :   Value : '0' + 発注分類CD4桁
'*              :   Text  : '(業態)'+[発注分類CD]+発注分類名称
'*              : ・店舗発注分類の場合
'*              :   Value : '1' + 発注分類CD4桁
'*              :   Text  : [発注分類CD]+発注分類名称
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 10000

'■変数（セレクトボックスID）
Dim xId_SelectBox
	xId_SelectBox = cfNullToDefault(vstrSelectBoxId, "")
	If xId_SelectBox = "" Then
		Exit Sub
	End If

'■変数（hiddenのID）
Dim xId_InitValue
Dim xId_FlagNoSelect
Dim xId_IdKigyoSelect
Dim xId_IdGyotaiSelect
Dim xId_IdTenpoSelect
Dim xId_FlagKeepSelected
	xId_InitValue			= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		= xId_SelectBox & "_FlagNoSelect"
	xId_IdKigyoSelect		= xId_SelectBox & "_IdKigyoSelect"
	xId_IdGyotaiSelect		= xId_SelectBox & "_IdGyotaiSelect"
	xId_IdTenpoSelect		= xId_SelectBox & "_IdTenpoSelect"
	xId_FlagKeepSelected	= xId_SelectBox & "_FlagKeepSelected"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_IdKigyoSelect
Dim xAg_IdGyotaiSelect
Dim xAg_ValueTypeGyotai
Dim xAg_IdTenpoSelect
Dim xAg_FlagKeepSelected
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'一意性は常にfalse
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
Dim xAg_ReadyGyotaiSelect
Dim xAg_ReadyTenpoSelect
	xAg_InitValue			= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_IdKigyoSelect		= "ag_" & xId_SelectBox & "_IdKigyoSelect"
	xAg_IdGyotaiSelect		= "ag_" & xId_SelectBox & "_IdGyotaiSelect"
	xAg_ValueTypeGyotai		= "ag_" & xId_SelectBox & "_ValueTypeGyotai"
	xAg_IdTenpoSelect		= "ag_" & xId_SelectBox & "_IdTenpoSelect"
	xAg_FlagKeepSelected	= "ag_" & xId_SelectBox & "_FlagKeepSelected"
	xAg_SetValue			= "ag_" & xId_SelectBox & "_SetValue"
	xAg_IsValueUnique		= "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_InitFlag			= "ag_" & xId_SelectBox & "_InitFlag"
	xAg_DisabledFlag		= "ag_" & xId_SelectBox & "_DisabledFlag"
	xAg_LoadFlag			= "ag_" & xId_SelectBox & "_LoadFlag"
	xAg_ReadyGyotaiSelect	= "ag_" & xId_SelectBox & "_ReadyGyotaiSelect"
	xAg_ReadyTenpoSelect	= "ag_" & xId_SelectBox & "_ReadyTenpoSelect"

	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue			%> = "0";
var <% = xAg_FlagNoSelect		%> = "1";
var <% = xAg_IdKigyoSelect		%> = "";
var <% = xAg_IdGyotaiSelect		%> = "";
var <% = xAg_ValueTypeGyotai	%> = "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdTenpoSelect		%> = "";
var <% = xAg_FlagKeepSelected	%> = "0";
var <% = xAg_SetValue			%> = "0";
var <% = xAg_IsValueUnique		%> = false;
var <% = xAg_InitFlag			%> = true;
var <% = xAg_DisabledFlag		%> = false;
var <% = xAg_LoadFlag			%> = false;
var <% = xAg_ReadyGyotaiSelect	%> = false;
var <% = xAg_ReadyTenpoSelect	%> = false;

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	if ($("#<% = xId_SelectBox %>").size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_InitValue			%>").size() != 0) {<% = xAg_InitValue			%> = $("#<% = xId_InitValue			%>").val();}
		if ($("#<% = xId_FlagNoSelect		%>").size() != 0) {<% = xAg_FlagNoSelect		%> = $("#<% = xId_FlagNoSelect		%>").val();}
		if ($("#<% = xId_IdKigyoSelect		%>").size() != 0) {<% = xAg_IdKigyoSelect		%> = $("#<% = xId_IdKigyoSelect		%>").val();}
		if ($("#<% = xId_IdGyotaiSelect		%>").size() != 0) {<% = xAg_IdGyotaiSelect		%> = $("#<% = xId_IdGyotaiSelect	%>").val();}
		if ($("#<% = xId_IdTenpoSelect		%>").size() != 0) {<% = xAg_IdTenpoSelect		%> = $("#<% = xId_IdTenpoSelect		%>").val();}
		if ($("#<% = xId_FlagKeepSelected	%>").size() != 0) {<% = xAg_FlagKeepSelected	%> = $("#<% = xId_FlagKeepSelected	%>").val();}
		<% = xAg_IsValueUnique %> = false;
		if (<% = xAg_IdGyotaiSelect %> == "" || !cfIsSingleSelectBox(<% = xAg_IdGyotaiSelect %>)) {
			<% If vblnDebugMode Then %>
			alert("デバッグモード警告：<% = xId_IdGyotaiSelect %>が不正です＝[" + <% = xAg_IdGyotaiSelect %> + "]");
			<% End If %>
			return;
		}
		if (<% = xAg_IdTenpoSelect %> == "" || !$("#" + <% = xAg_IdTenpoSelect %>)) {
			<% If vblnDebugMode Then %>
			alert("デバッグモード警告：<% = xAg_IdTenpoSelect %>が不正です＝[" + <% = xAg_IdTenpoSelect %> + "]");
			<% End If %>
			return;
		}
		if ($("#" + <% = xAg_IdGyotaiSelect %> + "_ValueType").size() != 0) {
			<% = xAg_ValueTypeGyotai %> = $("#" + <% = xAg_IdGyotaiSelect %> + "_ValueType").val();
		}
		<% = xAg_SetValue %> = <% = xAg_InitValue %>;
	}
	
	<%'
	' 親セレクトボックスとの連動を設定
	' ・店舗選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・業態選択に連動してセレクトボックス初期化
	%>
	{
		$("#" + <% = xAg_IdTenpoSelect %>).change(function(){
			<% = xAg_ReadyTenpoSelect %> = true;
			if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
				<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
				<% = xAg_InitFlag %> = true;
			}
			if (<% = xAg_ReadyTenpoSelect	%> && <% = xAg_ReadyGyotaiSelect	%>) {
				afLoadSelect_<% = xId_SelectBox %>();
			}
		});
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_InitFlag %> = true;
				<% = xAg_SetValue %> = <% = xAg_InitValue %>;
			});
		}
	}
	{
		$("#" + <% = xAg_IdGyotaiSelect %>).change(function(){
			<% = xAg_ReadyGyotaiSelect %> = true;
			if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
				<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
				<% = xAg_InitFlag %> = true;
			}
			if (<% = xAg_ReadyTenpoSelect	%> && <% = xAg_ReadyGyotaiSelect	%>) {
				afLoadSelect_<% = xId_SelectBox %>();
			}
		});
	}
})
<%'
'************************************************************************
'*  JS関数名    : afLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function afLoadSelect_<% = xId_SelectBox %>() {
	<%' セレクトボックスではない場合は処理を抜ける '%>
	if (!cfIsSelectBox("<% = xId_SelectBox %>")) {
		<% If vblnDebugMode Then %>
		alert("デバッグモード警告：'<% = xId_SelectBox %>'がセレクトボックスでありません");
		<% End If %>
		return;
	}
	
	<%' ロード中の場合処理を抜ける '%>
	if (<% = xAg_LoadFlag %>) { return; }
	<% = xAg_LoadFlag %> = true;
	
	<%' セレクトボックス無効化 '%>
	<% = xAg_DisabledFlag %> = $("#<% = xId_SelectBox %>").prop("disabled");
	$("#<% = xId_SelectBox %>").prop("disabled", true);
	
	<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
	var xSelKigyoCd = "0";
	if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
		xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
	}
	<%' 選択業態CD取得 '%>
	var xSelGyotai = $("#" + <% = xAg_IdGyotaiSelect %>).val();
	switch (<% = xAg_ValueTypeGyotai %>) {
	case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>":
		break;
	case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>":
		if (xSelGyotai != "0") {
			xSelGyotai = xSelGyotai.substring(8) - 0;
		}
		break;
	}
	<%' 選択店舗CD取得 '%>
	var xSelTenpo = $("#" + <% = xAg_IdTenpoSelect %>).val();
	if ($("#" + <% = xAg_IdTenpoSelect %>).prop("multiple")) {
		if (xSelTenpo == null || xSelTenpo == "") {
			xSelTenpo = "0";
		} else if (xSelTenpo.length == 1) {
			xSelTenpo = String(xSelTenpo)
		} else {
			xSelTenpo = xSelTenpo.join(",")
		}
	}
	
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "GyotaiTenpoHacchu/HacchuBunrui_tmf740_Select_ajax.asp"
		  , { strSelectId				: "<% = xId_SelectBox %>"
			, intMode					: agSelect_Common_Mode
			, intFlagMaintenanceOnly	: agSelect_Common_FlagMaintenanceOnly
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: xSelKigyoCd
			, strSelGyotai				: xSelGyotai
			, strSelTenpo				: xSelTenpo
			, intFlgNoSelect			: <% = xAg_FlagNoSelect %>
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			
			, strKizyunbi   : $("input[name=Select_Common_Kizyunbi]").val()
			, strAfter      : $("input[name=Select_Common_After]").val()
			, strNow        : $("input[name=Select_Common_Now]").val()
			, strBefore     : $("input[name=Select_Common_Before]").val()
			, strOr         : $("input[name=Select_Common_Or]").val()
			, strHacchu     : $("input[name=Select_Common_Hacchu]").val()
			, strZaiko      : $("input[name=Select_Common_Zaiko]").val()			
			}
		  , function(text, status) {afLoadSelect_<% = xId_SelectBox %>_CallBack(text, status);}
		);
}
function afLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
	<%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う'
	Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
	%>
}
//-->
</script>
<%
End Sub
%>
