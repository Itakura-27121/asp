<!-- EigyoshoSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : EigyoshoSelect_js.asp
'*  機能概要        : 営業所セレクト(仕入先ログイン用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.10.24 新規作成 by 吉村
'*                  : Rev 14.3.20  VALUE_TYPE追加 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 16.9.12 「EnableNoConfig」、「NoDataToNoConfig」オプションを追加 by 末永
'*                  : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190）「(ID名)_9999AllAnd0None」を追加 by 吉村
'*                  : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）選択なしの値に""を指定 by 廣瀬
'************************************************************************

Sub csIncludeEigyoshoSelectHeader_Shiiresaki(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeEigyoshoSelectHeader_Shiiresaki()
'*  機能概要    : 営業所セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 営業所セレクトボックスのID（例："idEigyoshoSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue         : 初期選択値
'*              : ・(ID名)_FlagNoSelect      : 選択無し表示フラグ(0:表示しない 1:表示する)
'*              : ・(ID名)_NoSelectLabelType : 選択なし項目のラベル区分(0:"選択無し"、4:"全営業所"、12:"全ての営業所")
'*              : ・(ID名)_EnableNoConfig    : 未設定有効化フラグ(0:「営業所設定無し」を表示しない、1:「営業所設定無し」を表示する)
'*              : ・(ID名)_NoDataToNoConfig  : データ無し時未設定フラグ(0:設定OFF、1:データ無し時「営業所設定無し」のみを表示する)
'*              : ・(ID名)_ValueType         : 値の持ち方（100:営業所CD、101:営業所CD(テキスト部にもコード)、その他:エラー）
'*              : ・(ID名)_9999AllAnd0None   : ほかの設定を無視して、値＝9999の"全ての営業所"と値＝0の"営業所設定無し"を表示する場合1
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝100(G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 営業所CD
'*              :   Text  : 営業所略称
'*              : ・vintValueType＝101(G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE_TEXT)
'*              :   Value : 営業所CD
'*              :   Text  : (営業所CD)+営業所略称
'*  更新履歴    : Rev 13.10.24 新規作成 by 吉村
'*              : Rev 16.9.12 「EnableNoConfig」、「NoDataToNoConfig」オプションを追加 by 末永
'*              : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190）「(ID名)_9999AllAnd0None」を追加 by 吉村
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
Dim xId_EnableNoConfig
Dim xId_NoDataToNoConfig
Dim xId_ValueType
Dim xId_9999AllAnd0None
	xId_InitValue			= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		= xId_SelectBox & "_FlagNoSelect"
	xId_NoSelectLabelType	= xId_SelectBox & "_NoSelectLabelType"
    xId_EnableNoConfig      = xId_SelectBox & "_EnableNoConfig"
    xId_NoDataToNoConfig    = xId_SelectBox & "_NoDataToNoConfig"
	xId_ValueType			= xId_SelectBox & "_ValueType"
	xId_9999AllAnd0None		= xId_SelectBox & "_9999AllAnd0None"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_EnableNoConfig
Dim xAg_NoDataToNoConfig
Dim xAg_ValueType
Dim xAg_9999AllAnd0None
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_InitValue			= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_NoSelectLabelType	= "ag_" & xId_SelectBox & "_NoSelectLabelType"
    xAg_EnableNoConfig      = "ag_" & xId_SelectBox & "_EnableNoConfig"
    xAg_NoDataToNoConfig    = "ag_" & xId_SelectBox & "_NoDataToNoConfig"
	xAg_ValueType			= "ag_" & xId_SelectBox & "_ValueType"
	xAg_9999AllAnd0None		= "ag_" & xId_SelectBox & "_9999AllAnd0None"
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
var <% = xAg_EnableNoConfig     %> = "0";
var <% = xAg_NoDataToNoConfig   %> = "0";
var <% = xAg_ValueType			%> = "<% = G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_9999AllAnd0None		%> = "0";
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
		if ($("#<% = xId_NoSelectLabelType	%>").size() != 0) {<% = xAg_NoSelectLabelType	%> = $("#<% = xId_NoSelectLabelType	%>").val();}
		if ($("#<% = xId_EnableNoConfig     %>").size() != 0) {<% = xAg_EnableNoConfig      %> = $("#<% = xId_EnableNoConfig        %>").val();}
		if ($("#<% = xId_NoDataToNoConfig   %>").size() != 0) {<% = xAg_NoDataToNoConfig    %> = $("#<% = xId_NoDataToNoConfig      %>").val();}
		if ($("#<% = xId_ValueType			%>").size() != 0) {<% = xAg_ValueType			%> = $("#<% = xId_ValueType			%>").val();}
		if ($("#<% = xId_9999AllAnd0None	%>").size() != 0) {<% = xAg_9999AllAnd0None		%> = $("#<% = xId_9999AllAnd0None	%>").val();}
		switch (<% = xAg_ValueType %>) {
		case "<% = G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		case "<% = G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE_TEXT %>":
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
	' 営業所セレクトでのキーダウン時処理
	' ・シングルセレクトで『↑』または『↓』キー押下時、キー押下後の営業所CDが今と異なる場合、変更イベントを発生させる
	%>
	if (cfIsSingleSelectBox("<% = xId_SelectBox %>")) {
		$("#<% = xId_SelectBox %>").keydown(function(e) {
			var xValue = $("#<% = xId_SelectBox %>").val();
			var xSelIndex = $("#<% = xId_SelectBox %>")[0].selectedIndex - 0;
			switch (e.keyCode) {
			case 38: <% '『↑』押下時 %>
				if (xSelIndex != 0) {
					xValue = $("#<% = xId_SelectBox %> option")[xSelIndex - 1].value;
				}
				break;
			case 40: <% '『↓』押下時 %>
				if ((xSelIndex + 1) < $("#<% = xId_SelectBox %> option").size()) {
					xValue = $("#<% = xId_SelectBox %> option")[xSelIndex + 1].value;
				}
				break;
			}
			if (xValue != $("#<% = xId_SelectBox %>").val()) {
				$("#<% = xId_SelectBox %>").val(xValue);
				$("#<% = xId_SelectBox %>").trigger("change");
			}
			<% '以降の処理はキャンセル %>
			return false;
		});
	}
	<%
	' 所属フォームリセット時処理
	' ・内容初期化処理呼出
	%>
	if (agSelect_Common_FormId != "") {
		$("#" + agSelect_Common_FormId).bind("reset", function() {
			<% = xAg_InitFlag %> = true;
			<% = xAg_SetValue %> = <% = xAg_InitValue %>;
			cfLoadSelect_<% = xId_SelectBox %>();
		});
	}
	<% '初回の内容初期化処理呼出 %>
	cfLoadSelect_<% = xId_SelectBox %>();
})
<%
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.24 新規作成 by 吉村
'*             : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）選択なしの値に""を指定 by 廣瀬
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
		(  "../../common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect_ajax.asp"
		  , { strSelectId				: "<% = xId_SelectBox %>"
			, intMstReferType			: agSelect_Common_MstReferType
			, intFlagMaintenanceOnly	: agSelect_Common_FlagMaintenanceOnly
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: agSelect_Common_LogonEigyoshoCd
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, intFlgNoSelect			: <% = xAg_FlagNoSelect %>
			, intNoSelectLabelType		: <% = xAg_NoSelectLabelType %>
            , lngEnableNoConfig         : <% = xAg_EnableNoConfig %>
            , lngNoDataToNoConfig       : <% = xAg_NoDataToNoConfig %>
			, intValueType				: <% = xAg_ValueType %>
			, int9999AllAnd0None		: <% = xAg_9999AllAnd0None %>
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status);}
		);
}
function cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
	<%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う
	Call csFunctionLoadSelectCallBack_Param_Special(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, "", vblnDebugMode)
	%>
}
//-->
</script>
<%
End Sub
%>
