<!-- HacchuMotoShiiresakiSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : HacchuMotoShiiresakiSelect_js.asp
'*  機能概要        : 発注元仕入先(仕入先発注用)セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'************************************************************************

Sub csIncludeHacchuMotoShiiresakiSelectHeader_TN(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeHacchuMotoShiiresakiSelectHeader_TN()
'*  機能概要    : 発注元仕入先セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 発注元仕入先セレクトボックスのID（例："idHacchuMotoShiiresaki"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue        : 初期選択値
'*              : ・(ID名)_FlagNoSelect     : 選択無し表示フラグ(0:表示しない 1:表示する(※初期値))
'*              : ・(ID名)_FlagNoMiddle     : 中帳合無し表示フラグ(0:表示しない(※初期値) 1:表示する)
'*              : ・(ID名)_ValueType        : 値の持ち方（0:発注元仕入先CD(※初期値)、その他:エラー）
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_HACCHU_MOTO_SHIIRESAKI_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 発注元仕入先CD
'*              :   Text  : 仕入先名称
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 10000

'■変数（セレクトボックスID）
Dim xId_SelectBox
Dim xId_Text_Code
	xId_SelectBox = cfNullToDefault(vstrSelectBoxId, "")
	If xId_SelectBox = "" Then
		Exit Sub
	End If
	xId_Text_Code = xId_SelectBox & "_Text"

'■変数（hiddenのID）
Dim xId_InitValue
Dim xId_FlagNoSelect
Dim xId_FlagNoMiddle
Dim xId_ValueType
	xId_InitValue			= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		= xId_SelectBox & "_FlagNoSelect"
	xId_FlagNoMiddle		= xId_SelectBox & "_FlagNoMiddle"
	xId_ValueType			= xId_SelectBox & "_ValueType"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_FlagNoMiddle
Dim xAg_ValueType
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_InitValue			= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_FlagNoMiddle		= "ag_" & xId_SelectBox & "_FlagNoMiddle"
	xAg_ValueType			= "ag_" & xId_SelectBox & "_ValueType"
	xAg_IsValueUnique		= "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_SetValue			= "ag_" & xId_SelectBox & "_SetValue"
	xAg_InitFlag			= "ag_" & xId_SelectBox & "_InitFlag"
	xAg_DisabledFlag		= "ag_" & xId_SelectBox & "_DisabledFlag"
	xAg_LoadFlag			= "ag_" & xId_SelectBox & "_LoadFlag"
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue			%> = "0";
var <% = xAg_FlagNoSelect		%> = "1";
var <% = xAg_FlagNoMiddle		%> = "0";
var <% = xAg_ValueType			%> = "<% = G_CON_HACCHU_MOTO_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_SetValue			%> = "0";
var <% = xAg_IsValueUnique		%> = false;
var <% = xAg_InitFlag			%> = true;
var <% = xAg_DisabledFlag		%> = false;
var <% = xAg_LoadFlag			%> = false;

$(function(){
	var $selectbox = $("#<% = xId_SelectBox %>");
	var $text_code = $("#<% = xId_Text_Code %>");
	<%' HTMLの指定値を取得し、JavaScript変数初期化 %>
	if ($selectbox.size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_InitValue			%>").size() != 0) {<% = xAg_InitValue			%> = $("#<% = xId_InitValue			%>").val();}
		if ($("#<% = xId_FlagNoSelect		%>").size() != 0) {<% = xAg_FlagNoSelect		%> = $("#<% = xId_FlagNoSelect		%>").val();}
		if ($("#<% = xId_FlagNoMiddle		%>").size() != 0) {<% = xAg_FlagNoMiddle		%> = $("#<% = xId_FlagNoMiddle		%>").val();}
		if ($("#<% = xId_ValueType			%>").size() != 0) {<% = xAg_ValueType			%> = $("#<% = xId_ValueType			%>").val();}
		switch (<% = xAg_ValueType %>) {
		case "<% = G_CON_HACCHU_MOTO_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>":
			<% = xAg_IsValueUnique %> = true;
			break;
		default:
			<% If vblnDebugMode Then %>
			alert("デバッグモード警告：<% = xId_ValueType %>が不正です＝[" + <% = xAg_ValueType %> + "]");
			<% End If %>
			return;
		}
		<% = xAg_SetValue %> = <% = xAg_InitValue %>;
		
		<%
		' 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
		%>
		{
			cfLoadSelect_<% = xId_SelectBox %>();
			if (agSelect_Common_FormId != "") {
				$("#" + agSelect_Common_FormId).bind("reset", function() {
					<% = xAg_InitFlag %> = true;
					<% = xAg_SetValue %> = <% = xAg_InitValue %>;
					cfLoadSelect_<% = xId_SelectBox %>();
				});
			}
		}
		
		<%
		' コード入力テキストがある場合、以下のイベント処理を追加
		' ・セレクトボックス変更時、テキストボックスにセレクトボックスの値を設定
		' ・テキストボックスのフォーカスロスト時、テキストボックスの値がセレクトボックスにあればその値を設定する
		' ・
		%>
		if ($text_code.size() != 0) {
			$selectbox.change(function(){
				cfSetSelectedCodeToTextCode($selectbox, $text_code);
			});
			$text_code.blur(function (){
				cfSetTextCodeToSelectbox($selectbox, $text_code, 2, 20);
			});
			$text_code.keypress(function (e) {
				if (cfIsKeyPressEnter(e)) {cfSetTextCodeToSelectbox($selectbox, $text_code, 2, 20);}
			});
		}
	}
})
<%
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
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
	<% = xAg_DisabledFlag %> = $("#<% = xId_SelectBox %>").prop("disabled");
	$("#<% = xId_SelectBox %>").prop("disabled", true);
	
	<%' Ajax処理実施 %>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "../../../food/tn/common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSelect_ajax.asp"
		  , { strSelectId				: "<% = xId_SelectBox %>"
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: agSelect_Common_LogonEigyoshoCd
			, intFlagNoSelect			: <% = xAg_FlagNoSelect %>
			, intFlagNoMiddle			: <% = xAg_FlagNoMiddle %>
			, intValueType				: <% = xAg_ValueType %>
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status);}
		);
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
