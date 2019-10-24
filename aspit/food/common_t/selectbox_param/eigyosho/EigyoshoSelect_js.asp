<!-- EigyoshoSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : EigyoshoSelect_js.asp
'*  機能概要        : 営業所セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.3.20  新規作成 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'************************************************************************

Sub csIncludeEigyoshoSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeEigyoshoSelectHeader_Param()
'*  機能概要    : 営業所セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 営業所セレクトボックスのID（例："intEigyosho"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue           : 初期選択値
'*              : ・(ID名)_FlagNoSelect        : 選択無し表示フラグ(0:表示しない、1:表示する)
'*              : ・(ID名)_ValueType           : 値の持ち方（0:営業所CD、1:営業所CD(テキスト部にもコード)、その他:エラー）
'*              : ・(ID名)_NoSelectLabelType   : 選択なし項目のラベル区分(0:"選択無し"、4:"全営業所")
'*              : ・(ID名)_FlagRefineOnlyKigyo : 絞り込み条件企業限定フラグ(0:店舗でも絞り込む、1:企業のみで絞り込む(※[M_企業仕入先]))
'*              : ・(ID名)_IdKigyoSelect       : 連動させる企業セレクトボックスのID(例："lngKigyo"・省略時連動無し)
'*              : ・(ID名)_IdTenpoSelect       : 連動させる店舗セレクトボックスのID(例："intTenpo"・省略時連動無し)
'*              : ・(ID名)_IdShiiresakiSelect  : 連動させる仕入先セレクトボックスのID(例："lngShiiresaki"・省略時連動無し)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_EIGYOSHO_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 営業所CD
'*              :   Text  : 営業所略称
'*              : ・vintValueType＝1(G_CON_EIGYOSHO_SELECT_VALUE_TYPE_CODE_TEXT)
'*              :   Value : 営業所CD
'*              :   Text  : (営業所CD)+営業所略称
'*  更新履歴    : Rev 14.3.20  新規作成 by 吉村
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
Dim xId_NoSelectLabelType
Dim xId_ValueType
Dim xId_IdKigyoSelect
Dim xId_IdTenpoSelect
Dim xId_IdShiiresakiSelect
Dim xId_FlagRefineOnlyKigyo
	xId_InitValue			= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		= xId_SelectBox & "_FlagNoSelect"
	xId_NoSelectLabelType	= xId_SelectBox & "_NoSelectLabelType"
	xId_ValueType			= xId_SelectBox & "_ValueType"
	xId_IdKigyoSelect		= xId_SelectBox & "_IdKigyoSelect"
	xId_IdTenpoSelect		= xId_SelectBox & "_IdTenpoSelect"
	xId_IdShiiresakiSelect	= xId_SelectBox & "_IdShiiresakiSelect"
	xId_FlagRefineOnlyKigyo	= xId_SelectBox & "_FlagRefineOnlyKigyo"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_ValueType
Dim xAg_IdKigyoSelect
Dim xAg_IdTenpoSelect
Dim xAg_IdShiiresakiSelect
Dim xAg_FlagRefineOnlyKigyo
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_InitValue			= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_NoSelectLabelType	= "ag_" & xId_SelectBox & "_NoSelectLabelType"
	xAg_ValueType			= "ag_" & xId_SelectBox & "_ValueType"
	xAg_IdKigyoSelect		= "ag_" & xId_SelectBox & "_IdKigyoSelect"
	xAg_IdTenpoSelect		= "ag_" & xId_SelectBox & "_IdTenpoSelect"
	xAg_IdShiiresakiSelect	= "ag_" & xId_SelectBox & "_IdShiiresakiSelect"
	xAg_FlagRefineOnlyKigyo	= "ag_" & xId_SelectBox & "_FlagRefineOnlyKigyo"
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
var <% = xAg_NoSelectLabelType	%> = "<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>";
var <% = xAg_ValueType			%> = "<% = G_CON_EIGYOSHO_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdKigyoSelect		%> = "";
var <% = xAg_IdTenpoSelect		%> = "";
var <% = xAg_IdShiiresakiSelect	%> = "";
var <% = xAg_FlagRefineOnlyKigyo%> = "1";
var <% = xAg_SetValue			%> = "0";
var <% = xAg_IsValueUnique		%> = false;
var <% = xAg_InitFlag			%> = true;
var <% = xAg_DisabledFlag		%> = false;
var <% = xAg_LoadFlag			%> = false;

$(function(){
	var $selectbox = $("#<% = xId_SelectBox %>");
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	if ($selectbox.size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_InitValue			%>").size() != 0) {<% = xAg_InitValue			%> = $("#<% = xId_InitValue				%>").val();}
		if ($("#<% = xId_FlagNoSelect		%>").size() != 0) {<% = xAg_FlagNoSelect		%> = $("#<% = xId_FlagNoSelect			%>").val();}
		if ($("#<% = xId_NoSelectLabelType	%>").size() != 0) {<% = xAg_NoSelectLabelType	%> = $("#<% = xId_NoSelectLabelType		%>").val();}
		if ($("#<% = xId_ValueType			%>").size() != 0) {<% = xAg_ValueType			%> = $("#<% = xId_ValueType				%>").val();}
		if ($("#<% = xId_IdKigyoSelect		%>").size() != 0) {<% = xAg_IdKigyoSelect		%> = $("#<% = xId_IdKigyoSelect			%>").val();}
		if ($("#<% = xId_IdTenpoSelect		%>").size() != 0) {<% = xAg_IdTenpoSelect		%> = $("#<% = xId_IdTenpoSelect			%>").val();}
		if ($("#<% = xId_IdShiiresakiSelect	%>").size() != 0) {<% = xAg_IdShiiresakiSelect	%> = $("#<% = xId_IdShiiresakiSelect	%>").val();}
		if ($("#<% = xId_FlagRefineOnlyKigyo%>").size() != 0) {<% = xAg_FlagRefineOnlyKigyo	%> = $("#<% = xId_FlagRefineOnlyKigyo	%>").val();}
		switch (<% = xAg_ValueType %>) {
		case "<% = G_CON_EIGYOSHO_SELECT_VALUE_TYPE_CODE %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		case "<% = G_CON_EIGYOSHO_SELECT_VALUE_TYPE_CODE_TEXT %>":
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
		' ・仕入先選択(単一選択フォームアイテム)が存在する場合 ⇒ 仕入先選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
		' ・店舗選択(単一選択フォームアイテム)が存在する場合 ⇒ 店舗選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
		' ・企業選択(単一選択フォームアイテム)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
		' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる'
		%>
		if (<% = xAg_IdShiiresakiSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdShiiresakiSelect %>)) {
			if (cfIsSingleSelectBox(<% = xAg_IdShiiresakiSelect %>)) {
				$("#" + <% = xAg_IdShiiresakiSelect %>).change(function(){
					cfLoadSelect_<% = xId_SelectBox %>();
				});
			} else {
				cfLoadSelect_<% = xId_SelectBox %>();
			}
			if (agSelect_Common_FormId != "") {
				$("#" + agSelect_Common_FormId).bind("reset", function() {
					<% = xAg_SetValue %> = <% = xAg_InitValue %>;
					<% = xAg_InitFlag %> = true;
					if (cfIsSingleSelectBox(<% = xAg_IdShiiresakiSelect %>)) {
						cfLoadSelect_<% = xId_SelectBox %>();
					}
				});
			}
		} else if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdTenpoSelect %>)) {
			if (cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
				$("#" + <% = xAg_IdTenpoSelect %>).change(function(){
					cfLoadSelect_<% = xId_SelectBox %>();
				});
			} else {
				cfLoadSelect_<% = xId_SelectBox %>();
			}
			if (agSelect_Common_FormId != "") {
				$("#" + agSelect_Common_FormId).bind("reset", function() {
					<% = xAg_SetValue %> = <% = xAg_InitValue %>;
					<% = xAg_InitFlag %> = true;
					if (cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
						cfLoadSelect_<% = xId_SelectBox %>();
					}
				});
			}
		} else if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdKigyoSelect %>)) {
			if (cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
				$("#" + <% = xAg_IdKigyoSelect %>).change(function(){
					cfLoadSelect_<% = xId_SelectBox %>();
				});
			} else {
				cfLoadSelect_<% = xId_SelectBox %>();
			}
			if (agSelect_Common_FormId != "") {
				$("#" + agSelect_Common_FormId).bind("reset", function() {
					<% = xAg_SetValue %> = <% = xAg_InitValue %>;
					<% = xAg_InitFlag %> = true;
					if (cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
						cfLoadSelect_<% = xId_SelectBox %>();
					}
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
<%'
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.20  新規作成 by 吉村
'************************************************************************
%>
function cfLoadSelect_<% = xId_SelectBox %>() {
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
	
	<%' 選択企業CD取得（企業選択(単一選択フォームアイテム)が存在する場合） '%>
	var xSelKigyoCd = "0";
	if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdKigyoSelect %>)) {
		xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
	}
	
	<%' 選択店舗Index取得（店舗選択(単一選択フォームアイテム)が存在する場合） '%>
	var xSelTenpo = "0";
	if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdTenpoSelect %>)) {
		xSelTenpo = $("#" + <% = xAg_IdTenpoSelect %>).val();
	}
	
	<%' 選択仕入先CD取得（仕入先選択(単一選択フォームアイテム)が存在する場合） '%>
	var xSelShiiresaki = "0";
	if (<% = xAg_IdShiiresakiSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdShiiresakiSelect %>)) {
		xSelShiiresaki = $("#" + <% = xAg_IdShiiresakiSelect %>).val();
	}

	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "../../common_t/selectbox_param/eigyosho/EigyoshoSelect_ajax.asp"
		  , { strSelectId				: "<% = xId_SelectBox %>"
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: xSelKigyoCd
			, strSelTenpoIndex			: xSelTenpo
			, strShiiresaki				: xSelShiiresaki
			, intFlgNoSelect			: <% = xAg_FlagNoSelect %>
			, intNoSelectLabelType		: <% = xAg_NoSelectLabelType %>
			, intValueType				: <% = xAg_ValueType %>
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			, intFlagRefineOnlyKigyo	: <% = xAg_FlagRefineOnlyKigyo %>
			}
		  , function(text, status) {cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status);}
		);
}
function cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
	<%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う
	Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
	'%>
}
//-->
</script>
<%
End Sub
%>
