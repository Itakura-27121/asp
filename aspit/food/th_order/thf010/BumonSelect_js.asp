<!-- BumonSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : BumonSelect_js.asp
'*  機能概要        : 部門セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.11.13 新規作成 by安田
'************************************************************************

Sub csIncludeBumonSelectHeader_Param_ALL(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeBumonSelectHeader_Param()
'*  機能概要    : 部門セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 部門セレクトボックスのID（例："idBumonSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue        : 初期選択値
'*              : ・(ID名)_FlagNoSelect     : 選択無し表示フラグ(0:表示しない 1:表示する)
'*              : ・(ID名)_FlagAllBumon		: 全部門表示フラグ(0:「未設定」を表示しない 1:「未設定」を表示する)
'*              : ・(ID名)_NoDataToNoConfig : データ無し時未設定フラグ(0:設定OFF 1:データ無し時「未設定」のみを表示する)
'*              : ・(ID名)_ValueType        : 値の持ち方（0:部門CD、1:部門CD4桁+部門名称、その他:エラー）
'*              : ・(ID名)_IdKigyoSelect    : 連動させる企業セレクトボックスのID(例："idKigyoSelector"・省略時連動無し)
'*              : ・(ID名)_IdTenpoSelect    : 連動させる店舗セレクトボックスのID(例："idTenpoSelector"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝1(G_CON_BUMON_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 部門CD
'*              :   Text  : 部門名称
'*              : ・vintValueType＝1(G_CON_BUMON_SELECT_VALUE_TYPE_NAME)
'*              :   Value : 部門CD4桁+部門名称
'*              :   Text  : (部門CD)+部門名称
'*  更新履歴    : Rev 13.11.13   新規作成 by 安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
'■変数（セレクトボックスID）
Dim xId_SelectBox
	xId_SelectBox = cfNullToDefault(vstrSelectBoxId, "")
	If xId_SelectBox = "" Then
		Exit Sub
	End If

'■変数（hiddenのID）
Dim xId_InitValue
Dim xId_FlagNoSelect
Dim xId_FlagAllBumon
Dim xId_NoDataToNoConfig
Dim xId_ValueType
Dim xId_IdKigyoSelect
Dim xId_IdTenpoSelect
Dim xId_FlagKeepSelected
	xId_InitValue			= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		= xId_SelectBox & "_FlagNoSelect"
	xId_FlagAllBumon		= xId_SelectBox & "_FlagAllBumon"
	xId_NoDataToNoConfig	= xId_SelectBox & "_NoDataToNoConfig"
	xId_ValueType			= xId_SelectBox & "_ValueType"
	xId_IdKigyoSelect		= xId_SelectBox & "_IdKigyoSelect"
	xId_IdTenpoSelect		= xId_SelectBox & "_IdTenpoSelect"
	xId_FlagKeepSelected	= xId_SelectBox & "_FlagKeepSelected"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_FlagAllBumon
Dim xAg_NoDataToNoConfig
Dim xAg_ValueType
Dim xAg_IdKigyoSelect
Dim xAg_IdTenpoSelect
Dim xAg_FlagKeepSelected
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_InitValue			= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_FlagAllBumon		= "ag_" & xId_SelectBox & "_FlagAllBumon"
	xAg_NoDataToNoConfig	= "ag_" & xId_SelectBox & "_NoDataToNoConfig"
	xAg_ValueType			= "ag_" & xId_SelectBox & "_ValueType"
	xAg_IdKigyoSelect		= "ag_" & xId_SelectBox & "_IdKigyoSelect"
	xAg_IdTenpoSelect		= "ag_" & xId_SelectBox & "_IdTenpoSelect"
	xAg_FlagKeepSelected	= "ag_" & xId_SelectBox & "_FlagKeepSelected"
	xAg_SetValue			= "ag_" & xId_SelectBox & "_SetValue"
	xAg_IsValueUnique		= "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_InitFlag			= "ag_" & xId_SelectBox & "_InitFlag"
	xAg_DisabledFlag		= "ag_" & xId_SelectBox & "_DisabledFlag"
	xAg_LoadFlag			= "ag_" & xId_SelectBox & "_LoadFlag"
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue			%> = "0";
var <% = xAg_FlagNoSelect		%> = "1";
var <% = xAg_FlagAllBumon 		%> = "0";
var <% = xAg_NoDataToNoConfig 	%> = "0";
var <% = xAg_ValueType			%> = "<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdKigyoSelect		%> = "";
var <% = xAg_IdTenpoSelect		%> = "";
var <% = xAg_FlagKeepSelected	%> = "0";
var <% = xAg_SetValue			%> = "0";
var <% = xAg_IsValueUnique		%> = false;
var <% = xAg_InitFlag			%> = true;
var <% = xAg_DisabledFlag		%> = false;
var <% = xAg_LoadFlag			%> = false;

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 %>
	if ($("#<% = xId_SelectBox %>").size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_InitValue			%>").size() != 0) {<% = xAg_InitValue			%> = $("#<% = xId_InitValue			%>").val();}
		if ($("#<% = xId_FlagNoSelect		%>").size() != 0) {<% = xAg_FlagNoSelect		%> = $("#<% = xId_FlagNoSelect		%>").val();}
		if ($("#<% = xId_FlagAllBumon		%>").size() != 0) {<% = xAg_FlagAllBumon		%> = $("#<% = xId_FlagAllBumon		%>").val();}
		if ($("#<% = xId_NoDataToNoConfig	%>").size() != 0) {<% = xAg_NoDataToNoConfig	%> = $("#<% = xId_NoDataToNoConfig	%>").val();}
		if ($("#<% = xId_ValueType			%>").size() != 0) {<% = xAg_ValueType			%> = $("#<% = xId_ValueType			%>").val();}
		if ($("#<% = xId_IdKigyoSelect		%>").size() != 0) {<% = xAg_IdKigyoSelect		%> = $("#<% = xId_IdKigyoSelect		%>").val();}
		if ($("#<% = xId_IdTenpoSelect		%>").size() != 0) {<% = xAg_IdTenpoSelect		%> = $("#<% = xId_IdTenpoSelect		%>").val();}
		if ($("#<% = xId_FlagKeepSelected	%>").size() != 0) {<% = xAg_FlagKeepSelected	%> = $("#<% = xId_FlagKeepSelected	%>").val();}
		switch (<% = xAg_ValueType %>) {
		case "<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		case "<% = G_CON_BUMON_SELECT_VALUE_TYPE_NAME %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		default:
			<% If vblnDebugMode Then %>
			alert("デバッグモード警告：<% = xId_ValueType %>が不正です＝[" + <% = xAg_ValueType %> + "]");
			<% End If %>
			return;
		}
		<% = xAg_SetValue %> = <% = xAg_InitValue %>;
	}
	
	<%
	' 親セレクトボックスとの連動を設定しない（初期値取得処理後に初期化される）
	%>
})
<%
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'************************************************************************
%>
function cfLoadSelect_<% = xId_SelectBox %>() {
	<%' セレクトボックスではない場合は処理を抜ける %>
	if (!cfIsSelectBox("<% = xId_SelectBox %>")) {
		<% If vblnDebugMode Then %>
		alert("デバッグモード警告：'<% = xId_SelectBox %>'がセレクトボックスでありません");
		<% End If %>
		return;
	}
	
	<%' ロード中の場合処理を抜ける %>
	if (<% = xAg_LoadFlag %>) { return; }
	<% = xAg_LoadFlag %> = true;
	
	<%' セレクトボックス無効化 %>
	<% = xAg_DisabledFlag %> = $("#<% = xId_SelectBox %>").attr("disabled");
	$("#<% = xId_SelectBox %>").attr("disabled", "disabled");
	
	<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） %>
	var xSelKigyoCd = "0";
	if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
		xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
	}
	<%' 選択店舗の値取得（店舗選択(シングルセレクト)が存在する場合） %>
	var xSelTenpo = 0;
	if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
		xSelTenpo = $("#" + <% = xAg_IdTenpoSelect %>).val();
	}
	
	<%' Ajax処理実施 %>
	csAspitLoad({
	    selector   : "#<% = xId_SelectBox %>"
        ,name       : "cfLoadSelect_<% = xId_SelectBox %>"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../thf010/BumonSelect_ajax.asp"
        ,data       : { strSelectId				: "<% = xId_SelectBox %>"
			            , intMode					: agSelect_Common_Mode
			            , lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			            , strLogonUserId			: agSelect_Common_LogonUserId
			            , intTenpoKubun				: agSelect_Common_TenpoKubun
			            , strKitenDay				: agSelect_Common_KitenDay
			            , lngSelKigyoCd				: xSelKigyoCd
			            , strSelTenpo				: xSelTenpo
			            , intFlgNoSelect			: <% = xAg_FlagNoSelect %>
			            , intFlagAllBumon			: <% = xAg_FlagAllBumon %>
			            , intNoDataToNoConfig		: <% = xAg_NoDataToNoConfig %>
			            , intValueType				: <% = xAg_ValueType %>
			            , blnDebugMode				: "<% = vblnDebugMode %>"
			            , intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
        }
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
        }
        ,error    : function(responseText, textStatus, jqXHR) { // 通信タイムアウト時処理
        }
        ,complete    : cfLoadSelect_<% = xId_SelectBox %>_CallBack
	});

}
function cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
	<%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う
	Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
	%>
}
//-->
</script>
<%
End Sub
%>
