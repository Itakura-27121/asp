<!-- ShiiresakiHaisouPatternSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : ShiiresakiHaisouPatternSelect_js.asp
'*  機能概要        : 仕入先配送パターン(仕入先ログイン用)セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.12.9  仕入先ログイン用追加 新規作成 by 吉村
'*                  : Rev 14.1.8   「(ID名)_FlagNoSelect」に値2をサポート by 吉村
'*                  : Rev 14.1.8   「(ID名)_CouplingType」オプション追加 by 吉村
'*                  : Rev 14.1.8   「(ID名)_SpecialValueType」オプション追加 by 吉村
'*                  : Rev 14.2.13  「(ID名)_SpecialValueType」＝1の場合の挙動を変更 by 吉村
'*                  : Rev 14.3.20  「(ID名)_ReferHacchuControl」オプション追加 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 17.9.25  No.17_040　タイムアウトを無効化 by 松尾
'*                  : Rev 17.11.16 No.17_066 買掛締済の未検品、未出荷伝票の表示制御(s-50) by 吉村み
'*                  : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190）「(ID名)_IdEigyoshoSelect」を追加 by 吉村
'************************************************************************

Sub csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki()
'*  機能概要    : 仕入先配送パターンセレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 仕入先配送パターンセレクトボックスのID（例："idShiiresakiHaisouPatternSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue             : 初期選択値
'*              : ・(ID名)_FlagNoSelect          : 選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(企業)が"選択無し"の場合基本配送のみ)
'*              : ・(ID名)_ValueType             : 値の持ち方（100:配送パターンCD、101:企業CD8桁+仕入先CD8桁+配送パターンCD4桁、102:企業CD8桁+配送パターンCD4桁、その他:エラー）
'*              : ・(ID名)_IdEigyoshoSelect      : 連動させる連動元セレクトボックスのID(例："idEigyoshoSelector"・省略時連動無し)
'*              : ・(ID名)_IdKigyoSelect         : 連動させる企業セレクトボックスのID(例："idKigyoSelector"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected      : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : ・(ID名)_CouplingType          : 連動種別(0:単一選択フォームアイテム限定 1:単一値限定・マルチセレクトで複数選択時は"選択無し"(値=0)選択と同一扱い)
'*              : ・(ID名)_SpecialValueType      : 特殊値オプション(0:使用しない 1:最先頭項目に値=-999の"選択無し"を追加)
'*              :                                : ※特殊値オプション＝1の時、連動親の企業セレクトが選択無しならば、基本配送を表示しない
'*              : ・(ID名)_ReferHacchuControl    : 発注コントロール参照区分(0:参照無し 1:連動親企業CDが[M_発注コントロール].[企業CD]に存在する場合のみ)
'*              : ・(ID名)_SpecialValueLabelType : 特殊値オプションの選択無し項目のラベル区分
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 配送パターンCD
'*              :   Text  : 配送パターン名称
'*              : ・vintValueType＝1(G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_SHIIRESAKI_HAISOU_PATTERN)
'*              :   Value : 企業CD8桁+仕入先CD8桁+配送パターンCD4桁
'*              :   Text  : 配送パターン名称
'*              : ・vintValueType＝1(G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_HAISOU_PATTERN)
'*              :   Value : 企業CD8桁+配送パターンCD4桁
'*              :   Text  : 配送パターン名称
'*  更新履歴    : Rev 13.12.9  仕入先ログイン用追加 新規作成 by 吉村
'*              : Rev 17.9.25  No.17_040　タイムアウトを無効化 by 松尾
'*              : Rev 17.11.16 No.17_066 買掛締済の未検品、未出荷伝票の表示制御(s-50) by 吉村み
'*              : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190）「(ID名)_IdEigyoshoSelect」を追加 by 吉村
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 0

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
Dim xId_IdEigyoshoSelect
Dim xId_IdKigyoSelect
Dim xId_FlagKeepSelected
Dim xId_CouplingType
Dim xId_SpecialValueType
Dim xId_ReferHacchuControl
Dim xId_SpecialValueLabelType
	xId_InitValue			  = xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		  = xId_SelectBox & "_FlagNoSelect"
	xId_NoSelectLabelType	  = xId_SelectBox & "_NoSelectLabelType"
	xId_ValueType			  = xId_SelectBox & "_ValueType"
	xId_IdEigyoshoSelect	  = xId_SelectBox & "_IdEigyoshoSelect"
	xId_IdKigyoSelect		  = xId_SelectBox & "_IdKigyoSelect"
	xId_FlagKeepSelected	  = xId_SelectBox & "_FlagKeepSelected"
	xId_CouplingType		  = xId_SelectBox & "_CouplingType"
	xId_SpecialValueType	  = xId_SelectBox & "_SpecialValueType"
	xId_ReferHacchuControl	  = xId_SelectBox & "_ReferHacchuControl"
    xId_SpecialValueLabelType = xId_SelectBox & "_SpecialValueLabelType"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_ValueType
Dim xAg_IdEigyoshoSelect
Dim xAg_IdKigyoSelect
Dim xAg_FlagKeepSelected
Dim xAg_CouplingType
Dim xAg_SpecialValueType
Dim xAg_ReferHacchuControl
Dim xAg_SpecialValueLabelType
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_InitValue			  = "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		  = "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_NoSelectLabelType	  = "ag_" & xId_SelectBox & "_NoSelectLabelType"
	xAg_ValueType			  = "ag_" & xId_SelectBox & "_ValueType"
	xAg_IdEigyoshoSelect	  = "ag_" & xId_SelectBox & "_IdEigyoshoSelect"
	xAg_IdKigyoSelect		  = "ag_" & xId_SelectBox & "_IdKigyoSelect"
	xAg_IsValueUnique		  = "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_FlagKeepSelected	  = "ag_" & xId_SelectBox & "_FlagKeepSelected"
	xAg_CouplingType		  = "ag_" & xId_SelectBox & "_CouplingType"
	xAg_SpecialValueType	  = "ag_" & xId_SelectBox & "_SpecialValueType"
	xAg_ReferHacchuControl	  = "ag_" & xId_SelectBox & "_ReferHacchuControl"
    xAg_SpecialValueLabelType = "ag_" & xId_SelectBox & "_SpecialValueLabelType"
	xAg_SetValue			  = "ag_" & xId_SelectBox & "_SetValue"
	xAg_InitFlag			  = "ag_" & xId_SelectBox & "_InitFlag"
	xAg_DisabledFlag		  = "ag_" & xId_SelectBox & "_DisabledFlag"
	xAg_LoadFlag			  = "ag_" & xId_SelectBox & "_LoadFlag"
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue			  %> = "0";
var <% = xAg_FlagNoSelect		  %> = "1";
var <% = xAg_NoSelectLabelType	  %> = "<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>";
var <% = xAg_ValueType			  %> = "<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdEigyoshoSelect	  %> = "";
var <% = xAg_IdKigyoSelect		  %> = "";
var <% = xAg_FlagKeepSelected	  %> = "0";
var <% = xAg_CouplingType		  %> = "<% = G_CON_COUPLING_TYPE_SINGLE_FORM_ONLY %>";
var <% = xAg_SpecialValueType	  %> = "<% = G_CON_SPECIAL_VALUE_TYPE_DEFAULT %>";
var <% = xAg_ReferHacchuControl	  %> = "0";
var <% = xAg_SpecialValueLabelType%> = "<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>";
var <% = xAg_SetValue			  %> = "0";
var <% = xAg_IsValueUnique		  %> = false;
var <% = xAg_InitFlag			  %> = true;
var <% = xAg_DisabledFlag		  %> = false;
var <% = xAg_LoadFlag			  %> = false;

$(function(){
	
	<%' HTMLの指定値を取得し、JavaScript変数初期化 %>
	if ($("#<% = xId_SelectBox %>").size() != 0) {
		cfInitialze_Select_Common();
		if ($("#<% = xId_InitValue			  %>").size() != 0) {<% = xAg_InitValue			   %> = $("#<% = xId_InitValue			%>").val();}
		if ($("#<% = xId_FlagNoSelect		  %>").size() != 0) {<% = xAg_FlagNoSelect		   %> = $("#<% = xId_FlagNoSelect		%>").val();}
		if ($("#<% = xId_NoSelectLabelType	  %>").size() != 0) {<% = xAg_NoSelectLabelType	   %> = $("#<% = xId_NoSelectLabelType	%>").val();}
		if ($("#<% = xId_ValueType			  %>").size() != 0) {<% = xAg_ValueType			   %> = $("#<% = xId_ValueType			%>").val();}
		if ($("#<% = xId_IdEigyoshoSelect	  %>").size() != 0) {<% = xAg_IdEigyoshoSelect	   %> = $("#<% = xId_IdEigyoshoSelect	%>").val();}
		if ($("#<% = xId_IdKigyoSelect		  %>").size() != 0) {<% = xAg_IdKigyoSelect		   %> = $("#<% = xId_IdKigyoSelect		%>").val();}
		if ($("#<% = xId_FlagKeepSelected	  %>").size() != 0) {<% = xAg_FlagKeepSelected	   %> = $("#<% = xId_FlagKeepSelected	%>").val();}
		if ($("#<% = xId_CouplingType		  %>").size() != 0) {<% = xAg_CouplingType		   %> = $("#<% = xId_CouplingType		%>").val();}
		if ($("#<% = xId_SpecialValueType	  %>").size() != 0) {<% = xAg_SpecialValueType	   %> = $("#<% = xId_SpecialValueType	%>").val();}
		if ($("#<% = xId_ReferHacchuControl	  %>").size() != 0) {<% = xAg_ReferHacchuControl   %> = $("#<% = xId_ReferHacchuControl%>").val();}
		if ($("#<% = xId_SpecialValueLabelType%>").size() != 0) {<% = xAg_SpecialValueLabelType%> = $("#<% = xId_SpecialValueLabelType%>").val();}
		switch (<% = xAg_ValueType %>) {
		case "<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>":
		case "<% = G_CON_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>":
		case "<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_HAISOU_PATTERN %>":
			<% = xAg_IsValueUnique %> = false;
			break;
		case "<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_SHIIRESAKI_HAISOU_PATTERN %>":
		case "<% = G_CON_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_SHIIRESAKI_HAISOU_PATTERN %>":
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
	' ・企業選択(シングルセレクト)が存在する場合（※「(ID名)_CouplingType」≠0ならシングルセレクトでなくても良い）
	' ・                                         ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
	' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
	%>
	if (<% = xAg_IdKigyoSelect %> != "" && (<% = xAg_CouplingType %> != "<% = G_CON_COUPLING_TYPE_SINGLE_FORM_ONLY %>" || cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>))) {
		$("#" + <% = xAg_IdKigyoSelect %>).change(function(){
			if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
				if (cfIsMultchSelectBox("<% = xId_SelectBox %>")) {
					<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val().join();
				} else {
					<% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
				}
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
        if (<% = xAg_IdEigyoshoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdEigyoshoSelect %>)) {
            //営業所連動あり
            $("#" + <% = xAg_IdEigyoshoSelect %>).change(function(){
                if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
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
            //連動無し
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
'*  更新履歴    : Rev 13.12.9  仕入先ログイン用追加 新規作成 by 吉村
'*              : Rev 17.11.16 No.17_066 買掛締済の未検品、未出荷伝票の表示制御(s-50) by 吉村み
'*              : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190）「(ID名)_IdEigyoshoSelect」を追加 by 吉村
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
	
	<%' 選択企業CD取得（企業選択が存在する場合） %>
	var xSelKigyoCd = "0";
	switch (<% = xAg_CouplingType %>) {
	case "<% = G_CON_COUPLING_TYPE_ONE_VALUE_FILTER %>":
		if (<% = xAg_IdKigyoSelect %> != "") {
			xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
			if (cfIsMultchSelectBox(<% = xAg_IdKigyoSelect %>)) {
				if (xSelKigyoCd == null || xSelKigyoCd.length != 1) {
					xSelKigyoCd = "0";
				} else {
					xSelKigyoCd = String(xSelKigyoCd)
				}
			}
		}
		break;
	default:
		if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdKigyoSelect %>)) {
			xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
		}
		break;
	}
    <%' 選択営業所CD取得 %>
    var xEigyoshoCode = agSelect_Common_LogonEigyoshoCd;
    if (cfIsSingleSelectBox(<% = xAg_IdEigyoshoSelect %>)) {
        xEigyoshoCode = $("#" + <% = xAg_IdEigyoshoSelect %>).val();
    }
	
	<%' Ajax処理実施 %>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "../../common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_ajax.asp"
		  , { strSelectId				: "<% = xId_SelectBox %>"
			, intMstReferType			: agSelect_Common_MstReferType
			, intFlagMaintenanceOnly	: agSelect_Common_FlagMaintenanceOnly
			, lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
			, intLogonEigyoshoCd		: xEigyoshoCode
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: xSelKigyoCd
			, intFlgNoSelect			: <% = xAg_FlagNoSelect %>
			, intNoSelectLabelType		: <% = xAg_NoSelectLabelType %>
			, intValueType				: <% = xAg_ValueType %>
			, intSpecialValueType		: <% = xAg_SpecialValueType %>
			, intReferHacchuControl		: <% = xAg_ReferHacchuControl %>
            , intSpecialValueLabelType	: <% = xAg_SpecialValueLabelType %>
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status);}
		);
}
function cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
	<%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う
	Call csFunctionLoadSelectCallBack_Param_Special(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, "-999", vblnDebugMode)
	%>
}
//-->
</script>
<%
End Sub
%>
