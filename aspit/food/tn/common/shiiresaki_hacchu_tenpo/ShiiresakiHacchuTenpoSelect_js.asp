<!-- ShiiresakiHacchuTenpoSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : ShiiresakiHacchuTenpoSelect_js.asp
'*  機能概要        : 仕入先発注店舗(仕入先発注用)セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'************************************************************************

Sub csIncludeShiiresakiHacchuTenpoSelectHeader_TN(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeShiiresakiHacchuTenpoSelectHeader_TN()
'*  機能概要    : 仕入先発注店舗セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 仕入先発注店舗セレクトボックスのID（例："idShiiresakiHacchuTenpo"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue        : 初期選択値
'*              : ・(ID名)_FlagNoSelect     : 選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(仕入先発注企業)が選択無しの場合選択無しのみ)(※初期値))
'*              : ・(ID名)_RequireEigyosho  : 仕入先営業所絞込フラグ(0:絞込しない(※初期値) 1:絞込する)
'*              : ・(ID名)_ValueType        : 値の持ち方（0:仕入先発注店舗CD(※初期値)、その他:エラー）
'*              : ・(ID名)_IdShiiresaki     : 連動させる発注元仕入先セレクトボックスのID(例："idHacchuMotoShiiresakiSelector"・省略時連動無し)
'*              : ・(ID名)_IdKigyoSelect    : 連動させる仕入先発注企業セレクトボックスのID(例："idShiiresakiHacchuKigyo"・省略時連動無し)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_SHIIRESAKI_HACCHU_TENPO_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 仕入先発注店舗CD
'*              :   Text  : 店舗名称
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
Dim xId_RequireEigyosho
Dim xId_ValueType
Dim xId_IdShiiresaki
Dim xId_IdKigyoSelect
	xId_InitValue			= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		= xId_SelectBox & "_FlagNoSelect"
	xId_RequireEigyosho		= xId_SelectBox & "_RequireEigyosho"
	xId_ValueType			= xId_SelectBox & "_ValueType"
	xId_IdShiiresaki		= xId_SelectBox & "_IdShiiresaki"
	xId_IdKigyoSelect		= xId_SelectBox & "_IdKigyoSelect"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_RequireEigyosho
Dim xAg_ValueType
Dim xAg_IdShiiresaki
Dim xAg_IdKigyoSelect
Dim xAg_FlagKeepSelected
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_InitValue			= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_RequireEigyosho		= "ag_" & xId_SelectBox & "_RequireEigyosho"
	xAg_ValueType			= "ag_" & xId_SelectBox & "_ValueType"
	xAg_IdShiiresaki		= "ag_" & xId_SelectBox & "_IdShiiresaki"
	xAg_IdKigyoSelect		= "ag_" & xId_SelectBox & "_IdKigyoSelect"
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
var <% = xAg_RequireEigyosho	%> = "0";
var <% = xAg_ValueType			%> = "<% = G_CON_SHIIRESAKI_HACCHU_TENPO_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdShiiresaki		%> = "";
var <% = xAg_IdKigyoSelect		%> = "";
var <% = xAg_FlagKeepSelected	%> = "0";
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
		if ($("#<% = xId_RequireEigyosho	%>").size() != 0) {<% = xAg_RequireEigyosho		%> = $("#<% = xId_RequireEigyosho	%>").val();}
		if ($("#<% = xId_ValueType			%>").size() != 0) {<% = xAg_ValueType			%> = $("#<% = xId_ValueType			%>").val();}
		if ($("#<% = xId_IdShiiresaki		%>").size() != 0) {<% = xAg_IdShiiresaki		%> = $("#<% = xId_IdShiiresaki		%>").val();}
		if ($("#<% = xId_IdKigyoSelect		%>").size() != 0) {<% = xAg_IdKigyoSelect		%> = $("#<% = xId_IdKigyoSelect		%>").val();}
		switch (<% = xAg_ValueType %>) {
		case "<% = G_CON_SHIIRESAKI_HACCHU_TENPO_SELECT_VALUE_TYPE_CODE %>":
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
		' 親セレクトボックスとの連動を設定
		' ・仕入先発注企業選択(単一選択フォームアイテム)が存在する場合 ⇒ 仕入先発注企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
		' ・発注元仕入先選択(単一選択フォームアイテム)が存在する場合   ⇒ 発注元仕入先選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
		' ・親セレクトが存在しない場合                                 ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
		%>
		if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdKigyoSelect %>)) {
			$("#" + <% = xAg_IdKigyoSelect %>).change(function(){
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
		} else if (<% = xAg_IdShiiresaki %> != "" && cfIsSingleFormItem(<% = xAg_IdShiiresaki %>)) {
			$("#" + <% = xAg_IdShiiresaki %>).change(function(){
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
				if( $text_code.val() != "" ){
					cfSetTextCodeToSelectbox($selectbox, $text_code, 2, 20);
				}else{
					$selectbox.val("0");
					$selectbox.change();
				}
			});
			$text_code.keypress(function (e) {
				if( $text_code.val() != "" ){
					if (cfIsKeyPressEnter(e)) {cfSetTextCodeToSelectbox($selectbox, $text_code, 2, 20);}
				}else{
					$selectbox.val("0");
					$selectbox.change();
				}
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
	
	<%' 選択発注元仕入先取得（発注元仕入先選択(単一選択フォームアイテム)が存在する場合） %>
	var xSelShiiresaki = "0";
	if (<% = xAg_IdShiiresaki %> != "" && cfIsSingleFormItem(<% = xAg_IdShiiresaki %>)) {
		xSelShiiresaki = $("#" + <% = xAg_IdShiiresaki %>).val();
	}
	<%' 選択仕入先発注企業取得（仕入先発注企業選択(単一選択フォームアイテム)が存在する場合） %>
	var xSelKigyo = "0";
	if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdKigyoSelect %>)) {
		xSelKigyo = $("#" + <% = xAg_IdKigyoSelect %>).val();
	}
	
	<%' Ajax処理実施 %>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "../../../food/tn/common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSelect_ajax.asp"
		  , { strSelectId				: "<% = xId_SelectBox %>"
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: (<% = xAg_RequireEigyosho %> > 0 ? agSelect_Common_LogonEigyoshoCd : -1)
			, strShiiresaki				: xSelShiiresaki
			, strKigyo					: xSelKigyo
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
