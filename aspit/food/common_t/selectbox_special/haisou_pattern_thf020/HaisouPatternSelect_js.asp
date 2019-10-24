<!-- HaisouPatternSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : HaisouPatternSelect_js.asp
'*  機能概要        : 配送パターンセレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.11.29  No.13_001 新受発注システム 新規作成 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 14. 6.18  店舗セレクト対応  by 安田
'************************************************************************

Sub csIncludeHaisouPatternSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeHaisouPatternSelectHeader_Param()
'*  機能概要    : 配送パターンセレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 配送パターンセレクトボックスのID（例："idHaisouPatternSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue          : 初期選択値
'*              : ・(ID名)_FlagNoSelect       : 選択無し表示フラグ(0:表示しない 1:表示する)
'*              : ・(ID名)_NoSelectLabelType  : 選択なし項目のラベル区分(0:"選択無し"、1:"指定無し")
'*              : ・(ID名)_ValueType          : 値の持ち方（0:配送パターンCD、1:区分1桁+配送部門CD4桁+仕入先CD8桁+配送パターンCD4桁、その他:エラー）
'*              : ・(ID名)_IdShiiresakiSelect : 連動させる仕入先セレクトボックスのID(例："idShiiresakiSelector"・省略時連動無し)
'*              : ・(ID名)_IdTenpoSelect      : 店舗セレクトボックスのID(例："idTenpoSelector"・省略時、店舗CD[(ID名)_TenpoCd]に店舗CD必須)
'*              : ・(ID名)_FlagKeepSelected   : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : ・(ID名)_KigyoCd            : 企業CD(必須)
'*              : ・(ID名)_TenpoCd            : 店舗CD(店舗セレクトボックスのIDがない時必須)
'*              : ・(ID名)_ShiiresakiCd       : 仕入先CD(発注状況一覧の○リンクから遷移時必須・配送選択時0、仕入先選択時選択値)
'*              : ・(ID名)_CreateDate         : 作成日時(発注状況一覧の入力ボタンから遷移時必須)
'*              : ・(ID名)_HacchuDate         : 発注日(発注状況一覧の入力ボタンから遷移時必須)
'*              : ・(ID名)_HacchuSoutei       : 発注想定日(上記以外で必須)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 配送パターンCD
'*              :   Text  : 配送パターン名称
'*              : ・vintValueType＝1(G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_KUBUN_BUMON_SHIIRESAKI_PATTERN)
'*              :   Value : 区分1桁+配送部門CD4桁+仕入先CD8桁+配送パターンCD4桁
'*              :   Text  : 配送パターン名称
'*  更新履歴    : Rev 13.11.29  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 6.18  店舗セレクト対応  by 安田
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
Dim xId_IdShiiresakiSelect
Dim xId_IdTenpoSelect
Dim xId_FlagKeepSelected
Dim xId_KigyoCd
Dim xId_TenpoCd
Dim xId_ShiiresakiCd
Dim xId_CreateDate
Dim xId_HacchuDate
Dim xId_HacchuSoutei
Dim xId_WorkCreateDateTime_THF100

	xId_InitValue			      = xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		      = xId_SelectBox & "_FlagNoSelect"
	xId_NoSelectLabelType	      = xId_SelectBox & "_NoSelectLabelType"
	xId_ValueType			      = xId_SelectBox & "_ValueType"
	xId_IdShiiresakiSelect	      = xId_SelectBox & "_IdShiiresakiSelect"
	xId_IdTenpoSelect    	      = xId_SelectBox & "_IdTenpoSelect"
	xId_FlagKeepSelected	      = xId_SelectBox & "_FlagKeepSelected"
	xId_KigyoCd				      = xId_SelectBox & "_KigyoCd"
	xId_TenpoCd				      = xId_SelectBox & "_TenpoCd"
	xId_ShiiresakiCd		      = xId_SelectBox & "_ShiiresakiCd"
	xId_CreateDate			      = xId_SelectBox & "_CreateDate"
	xId_HacchuDate			      = xId_SelectBox & "_HacchuDate"
	xId_HacchuSoutei		      = xId_SelectBox & "_HacchuSoutei"
    xId_WorkCreateDateTime_THF100 = xId_SelectBox & "_WorkCreateDateTime_THF100"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_ValueType
Dim xAg_IdShiiresakiSelect
Dim xAg_IdTenpoSelect
Dim xAg_KigyoCd
Dim xAg_TenpoCd
Dim xAg_ShiiresakiCd
Dim xAg_CreateDate
Dim xAg_HacchuDate
Dim xAg_HacchuSoutei
Dim xAg_FlagKeepSelected
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
Dim xAg_WorkCreateDateTime_THF100

	xAg_InitValue			      = "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		      = "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_NoSelectLabelType	      = "ag_" & xId_SelectBox & "_NoSelectLabelType"
	xAg_ValueType			      = "ag_" & xId_SelectBox & "_ValueType"
	xAg_IdShiiresakiSelect	      = "ag_" & xId_SelectBox & "_IdShiiresakiSelect"
	xAg_IdTenpoSelect		      = "ag_" & xId_SelectBox & "_IdTenpoSelect"
	xAg_KigyoCd				      = "ag_" & xId_SelectBox & "_KigyoCd"
	xAg_TenpoCd				      = "ag_" & xId_SelectBox & "_TenpoCd"
	xAg_ShiiresakiCd		      = "ag_" & xId_SelectBox & "_ShiiresakiCd"
	xAg_CreateDate			      = "ag_" & xId_SelectBox & "_CreateDate"
	xAg_HacchuDate			      = "ag_" & xId_SelectBox & "_HacchuDate"
	xAg_HacchuSoutei		      = "ag_" & xId_SelectBox & "_HacchuSoutei"
	xAg_FlagKeepSelected	      = "ag_" & xId_SelectBox & "_FlagKeepSelected"
	xAg_SetValue			      = "ag_" & xId_SelectBox & "_SetValue"
	xAg_IsValueUnique		      = "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_InitFlag			      = "ag_" & xId_SelectBox & "_InitFlag"
	xAg_DisabledFlag		      = "ag_" & xId_SelectBox & "_DisabledFlag"
	xAg_LoadFlag			      = "ag_" & xId_SelectBox & "_LoadFlag"
	xAg_WorkCreateDateTime_THF100 = "ag_" & xId_SelectBox & "_WorkCreateDateTime_THF100"
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue			      %> = "0";
var <% = xAg_FlagNoSelect		      %> = "1";
var <% = xAg_NoSelectLabelType	      %> = "0";
var <% = xAg_ValueType			      %> = "<% = G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdShiiresakiSelect	      %> = "";
var <% = xAg_IdTenpoSelect		      %> = "";
var <% = xAg_KigyoCd			      %> = 0;
var <% = xAg_TenpoCd			      %> = 0;
var <% = xAg_ShiiresakiCd		      %> = 999999999;
var <% = xAg_CreateDate			      %> = "";
var <% = xAg_HacchuDate			      %> = "";
var <% = xAg_HacchuSoutei		      %> = "";
var <% = xAg_FlagKeepSelected	      %> = "0";
var <% = xAg_SetValue			      %> = "0";
var <% = xAg_IsValueUnique		      %> = false;
var <% = xAg_InitFlag			      %> = true;
var <% = xAg_DisabledFlag		      %> = false;
var <% = xAg_LoadFlag			      %> = false;
var <% = xAg_WorkCreateDateTime_THF100%> = "";

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	if ($("#<% = xId_SelectBox %>").size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_InitValue			      %>").size() != 0) {<% = xAg_InitValue			       %> = $("#<% = xId_InitValue				  %>").val();}
		if ($("#<% = xId_FlagNoSelect		      %>").size() != 0) {<% = xAg_FlagNoSelect		       %> = $("#<% = xId_FlagNoSelect			  %>").val();}
		if ($("#<% = xId_NoSelectLabelType	      %>").size() != 0) {<% = xAg_NoSelectLabelType	       %> = $("#<% = xId_NoSelectLabelType		  %>").val();}
		if ($("#<% = xId_ValueType			      %>").size() != 0) {<% = xAg_ValueType			       %> = $("#<% = xId_ValueType				  %>").val();}
		if ($("#<% = xId_IdShiiresakiSelect	      %>").size() != 0) {<% = xAg_IdShiiresakiSelect       %> = $("#<% = xId_IdShiiresakiSelect	      %>").val();}
		if ($("#<% = xId_IdTenpoSelect		      %>").size() != 0) {<% = xAg_IdTenpoSelect		       %> = $("#<% = xId_IdTenpoSelect		      %>").val();}
		if ($("#<% = xId_KigyoCd			      %>").size() != 0) {<% = xAg_KigyoCd			       %> = $("#<% = xId_KigyoCd				  %>").val();}
		if ($("#<% = xId_TenpoCd			      %>").size() != 0) {<% = xAg_TenpoCd			       %> = $("#<% = xId_TenpoCd				  %>").val();}
		if ($("#<% = xId_ShiiresakiCd		      %>").size() != 0) {<% = xAg_ShiiresakiCd		       %> = $("#<% = xId_ShiiresakiCd			  %>").val();}
		if ($("#<% = xId_CreateDate			      %>").size() != 0) {<% = xAg_CreateDate		       %> = $("#<% = xId_CreateDate			      %>").val();}
		if ($("#<% = xId_HacchuDate			      %>").size() != 0) {<% = xAg_HacchuDate		       %> = $("#<% = xId_HacchuDate			      %>").val();}
		if ($("#<% = xId_HacchuSoutei		      %>").size() != 0) {<% = xAg_HacchuSoutei		       %> = $("#<% = xId_HacchuSoutei			  %>").val();}
		if ($("#<% = xId_WorkCreateDateTime_THF100%>").size() != 0) {<% = xAg_WorkCreateDateTime_THF100%> = $("#<% = xId_WorkCreateDateTime_THF100%>").val();}

		switch (<% = xAg_ValueType %>) {
		case "<% = G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		case "<% = G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_KUBUN_BUMON_SHIIRESAKI_PATTERN %>":
			<% = xAg_IsValueUnique %> = true;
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
	' 親セレクトボックスとの連動を設定
	' ・仕入先(シングルセレクト)が存在する場合   ⇒ 仕入先選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
	%>
	if (<% = xAg_IdShiiresakiSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdShiiresakiSelect %>)) {
		$("#" + <% = xAg_IdShiiresakiSelect %>).change(function(){
			if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
				<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
				<% = xAg_InitFlag %> = true;
			}
			cfLoadSelect_<% = xId_SelectBox %>();
		});
		
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_InitFlag %> = true;
				<% = xAg_SetValue %> = <% = xAg_InitValue %>;
			});
		}
	} else {
		cfLoadSelect_<% = xId_SelectBox %>();
		if (agSelect_Common_FormId != "") {
			$("#" + agSelect_Common_FormId).bind("reset", function() {
				<% = xAg_SetValue %> = <% = xAg_InitValue %>;
				<% = xAg_InitFlag %> = true;
				cfLoadSelect_<% = xId_SelectBox %>();
			});
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.29  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 6.18  店舗セレクト対応  by 安田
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
	
	<%' 選択仕入先CD取得（仕入先選択(単一選択フォームアイテム)が存在する場合） '%>
    var xShiiresakiKubun;   //仕入先区分(0:選択無し、1:仕入先、2:配送部門)
	var xSelShiiresaki = <% = xAg_ShiiresakiCd %>;
	if (<% = xAg_IdShiiresakiSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdShiiresakiSelect %>)) {
        var xTempValue = xSelShiiresaki = $("#" + <% = xAg_IdShiiresakiSelect %>).val();
        xShiiresakiKubun = xTempValue.substring(0,1);
        xSelShiiresaki = xTempValue.substring(1);
	}
	
	<%' 選択店舗CD取得（店舗選択(単一選択フォームアイテム)が存在する場合） '%>
	var xSelTenpoIndex
	if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
		xSelTenpoIndex = $("#" + <% = xAg_IdTenpoSelect %>).val();
	}else{
		xSelTenpoIndex = 0;
	}
	
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "../../common_t/selectbox_special/haisou_pattern_thf020/HaisouPatternSelect_ajax.asp"
		  , { strSelectId				   : "<% = xId_SelectBox %>"
		    , intMode					   : agSelect_Common_Mode
			, lngLogonKigyoCd			   : agSelect_Common_LogonKigyoCd
			, strLogonUserId			   : agSelect_Common_LogonUserId
			, intTenpoKubun				   : agSelect_Common_TenpoKubun
			, lngKigyoCd				   : <% = xAg_KigyoCd %>
			, intTenpoCd				   : <% = xAg_TenpoCd %>
			, lngTenpoIndex				   : xSelTenpoIndex
			, intShiiresakiKubun		   : xShiiresakiKubun
			, lngShiiresakiCd			   : xSelShiiresaki
			, strCreateDate				   : <% = xAg_CreateDate %>
			, strHacchuDate				   : <% = xAg_HacchuDate %>
			, strHacchuSoutei			   : <% = xAg_HacchuSoutei %>
			, intFlgNoSelect			   : <% = xAg_FlagNoSelect %>
			, intNoSelectLabelType		   : <% = xAg_NoSelectLabelType %>
			, intValueType				   : <% = xAg_ValueType %>
			, blnDebugMode				   : "<% = vblnDebugMode %>"
			, intDefaultDBConnection	   : "<% = agintDefaultDBConnection %>"
			, strWorkCreateDateTime_THF100 : <% = xAg_WorkCreateDateTime_THF100 %>
			}
		  , function(text, status) {cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status);}
		);
}
function cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
	<%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う'
	Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
	%>
}
//-->
</script>
<%
End Sub
%>
