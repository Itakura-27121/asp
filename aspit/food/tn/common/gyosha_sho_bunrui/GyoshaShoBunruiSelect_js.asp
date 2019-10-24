<!-- GyoshaShoBunruiSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : GyoshaShoBunruiSelect_js.asp
'*  機能概要        : 業者小分類(仕入先発注用)セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'************************************************************************

Sub csIncludeGyoshaShoBunruiSelectHeader_TN(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeGyoshaShoBunruiSelectHeader_TN()
'*  機能概要    : 業者小分類セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 業者小分類セレクトボックスのID（例："idGyoshaShoBunrui"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue     : 初期選択値
'*              : ・(ID名)_FlagNoSelect  : 選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(業者中分類)が選択無しの場合選択無しのみ)(※初期値))
'*              : ・(ID名)_ValueType     : 値の持ち方（0:小分類CD(※初期値)、その他:エラー）
'*              : ・(ID名)_IdDaiBunrui   : 連動させる業者大分類セレクトボックスのID(例："idGyoshaDaiBunrui"・省略時連動無し)
'*              : ・(ID名)_IdChuBunrui   : 連動させる業者中分類セレクトボックスのID(例："idGyoshaChuBunrui"・省略時連動無し)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_GYOSHA_SHOBUNRUI_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 小分類CD
'*              :   Text  : 小分類名称
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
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
Dim xId_ValueType
Dim xId_IdDaiBunrui
Dim xId_IdChuBunrui
	xId_InitValue			= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		= xId_SelectBox & "_FlagNoSelect"
	xId_ValueType			= xId_SelectBox & "_ValueType"
	xId_IdDaiBunrui			= xId_SelectBox & "_IdDaiBunrui"
	xId_IdChuBunrui			= xId_SelectBox & "_IdChuBunrui"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_ValueType
Dim xAg_IdDaiBunrui
Dim xAg_IdChuBunrui
Dim xAg_FlagKeepSelected
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_InitValue			= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_ValueType			= "ag_" & xId_SelectBox & "_ValueType"
	xAg_IdDaiBunrui			= "ag_" & xId_SelectBox & "_IdDaiBunrui"
	xAg_IdChuBunrui			= "ag_" & xId_SelectBox & "_IdChuBunrui"
	xAg_IsValueUnique		= "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_FlagKeepSelected	= "ag_" & xId_SelectBox & "_FlagKeepSelected"
	xAg_SetValue			= "ag_" & xId_SelectBox & "_SetValue"
	xAg_InitFlag			= "ag_" & xId_SelectBox & "_InitFlag"
	xAg_DisabledFlag		= "ag_" & xId_SelectBox & "_DisabledFlag"
	xAg_LoadFlag			= "ag_" & xId_SelectBox & "_LoadFlag"
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue			%> = "0";
var <% = xAg_FlagNoSelect		%> = "2";
var <% = xAg_ValueType			%> = "<% = G_CON_GYOSHA_SHOBUNRUI_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdDaiBunrui		%> = "";
var <% = xAg_IdChuBunrui		%> = "";
var <% = xAg_FlagKeepSelected	%> = "0";
var <% = xAg_SetValue			%> = "0";
var <% = xAg_IsValueUnique		%> = false;
var <% = xAg_InitFlag			%> = true;
var <% = xAg_DisabledFlag		%> = false;
var <% = xAg_LoadFlag			%> = false;

$(function(){
	var $selectbox = $("#<% = xId_SelectBox %>");
	<%' HTMLの指定値を取得し、JavaScript変数初期化 %>
	if ($selectbox.size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_InitValue			%>").size() != 0) {<% = xAg_InitValue			%> = $("#<% = xId_InitValue			%>").val();}
		if ($("#<% = xId_FlagNoSelect		%>").size() != 0) {<% = xAg_FlagNoSelect		%> = $("#<% = xId_FlagNoSelect		%>").val();}
		if ($("#<% = xId_ValueType			%>").size() != 0) {<% = xAg_ValueType			%> = $("#<% = xId_ValueType			%>").val();}
		if ($("#<% = xId_IdDaiBunrui		%>").size() != 0) {<% = xAg_IdDaiBunrui			%> = $("#<% = xId_IdDaiBunrui		%>").val();}
		if ($("#<% = xId_IdChuBunrui		%>").size() != 0) {<% = xAg_IdChuBunrui			%> = $("#<% = xId_IdChuBunrui		%>").val();}
		switch (<% = xAg_ValueType %>) {
		case "<% = G_CON_GYOSHA_SHOBUNRUI_SELECT_VALUE_TYPE_CODE %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		default:
			<% If vblnDebugMode Then %>
			alert("デバッグモード警告：<% = xId_ValueType %>が不正です＝[" + <% = xAg_ValueType %> + "]");
			<% End If %>
			return;
		}
		<% = xAg_SetValue %> = <% = xAg_InitValue %>;
		
		<%
		' 親セレクトボックスとの連動を設定
		' ・中分類選択(シングルセレクト)が存在する場合 ⇒ 中分類選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
		' ・大分類選択(シングルセレクト)が存在する場合 ⇒ 大分類選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
		' ・親セレクトが存在しない場合                 ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
		%>
		if (<% = xAg_IdChuBunrui %> != "" && cfIsSingleSelectBox(<% = xAg_IdChuBunrui %>)) {
			$("#" + <% = xAg_IdChuBunrui %>).change(function(){
				if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
					<% = xAg_SetValue %> = $selectbox.val();
					<% = xAg_InitFlag %> = true;
				}
				cfLoadSelect_<% = xId_SelectBox %>();
			});
			if (agSelect_Common_FormId != "") {
				$("#" + agSelect_Common_FormId).bind("reset", function() {
					<% = xAg_SetValue %> = <% = xAg_InitValue %>;
					<% = xAg_InitFlag %> = true;
				});
			}
		} else if (<% = xAg_IdDaiBunrui %> != "" && cfIsSingleSelectBox(<% = xAg_IdDaiBunrui %>)) {
			$("#" + <% = xAg_IdDaiBunrui %>).change(function(){
				if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
					<% = xAg_SetValue %> = $selectbox.val();
					<% = xAg_InitFlag %> = true;
				}
				cfLoadSelect_<% = xId_SelectBox %>();
			});
			if (agSelect_Common_FormId != "") {
				$("#" + agSelect_Common_FormId).bind("reset", function() {
					<% = xAg_SetValue %> = <% = xAg_InitValue %>;
					<% = xAg_InitFlag %> = true;
				});
			}
		} else {
			cfLoadSelect_<% = xId_SelectBox %>();
			if (agSelect_Common_FormId != "") {
				$("#" + agSelect_Common_FormId).bind("reset", function() {
					<% = xAg_InitFlag %> = true;
					<% = xAg_SetValue %> = <% = xAg_InitValue %>;
					cfLoadSelect_<% = xId_SelectBox %>();
				});
			}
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
	
	<%' 選択業者大分類取得（大分類選択(単一選択フォームアイテム)が存在する場合） %>
	var xSelDaiBunrui = "0";
	if (<% = xAg_IdDaiBunrui %> != "" && cfIsSingleFormItem(<% = xAg_IdDaiBunrui %>)) {
		xSelDaiBunrui = $("#" + <% = xAg_IdDaiBunrui %>).val();
	}
	<%' 選択業者中分類取得（中分類選択(単一選択フォームアイテム)が存在する場合） %>
	var xSelChuBunrui = "0";
	if (<% = xAg_IdChuBunrui %> != "" && cfIsSingleFormItem(<% = xAg_IdChuBunrui %>)) {
		xSelChuBunrui = $("#" + <% = xAg_IdChuBunrui %>).val();
	}
	
	<%' Ajax処理実施 %>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "../../../food/tn/common/gyosha_sho_bunrui/GyoshaShoBunruiSelect_ajax.asp"
		  , { strSelectId				: "<% = xId_SelectBox %>"
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, strDaiBunrui				: xSelDaiBunrui
			, strChuBunrui				: xSelChuBunrui
			, intFlgNoSelect			: <% = xAg_FlagNoSelect %>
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
