<!-- ShiiresakiSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : ShiiresakiSelect_js.asp
'*  機能概要        : 仕入先セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.10.10 「(ID名)_FlagRefineOnlyKigyo」の追加 by 吉村
'*                  : Rev 13.12.17 「(ID名)_ExcludeAutoKenpinKubun」の追加 by 吉村
'*                  : Rev 13.12.20 「FlgNoSelect」オプションに値2の動作を追加 by 吉村
'*                  : Rev 14.3.20  「(ID名)_ReferTorihikiSetting」の追加 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 15.2.10  「FlagNoSelect」＝2に関するバグ修正 by 吉村
'*                  : Rev 15.3.18  「FlagKeepSelected」のマルチセレクト時バグを修正 by 吉村
'*                  : Rev 16.1.13  パラーメータ追加（選択無し表示ラベル変更） by 鈴木
'*                  : Rev 23.10.3  V2A9-509 未取引企業名の非表示対応について(s-1222)  by 鷺山
'************************************************************************

Sub csIncludeShiiresakiSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeShiiresakiSelectHeader_Param()
'*  機能概要    : 仕入先セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 仕入先セレクトボックスのID（例："idShiiresakiSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue              : 初期選択値
'*              : ・(ID名)_FlagNoSelect           : 選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
'*              : ・(ID名)_NoSelectLabelType      : 選択無し項目のラベル区分
'*              : ・(ID名)_ValueType              : 値の持ち方（0:仕入先CD、2:仕入先CD8桁+配送店舗CD4桁、その他:エラー）
'*              : ・(ID名)_IdKigyoSelect          : 連動させる企業セレクトボックスのID(例："idKigyoSelector"・省略時連動無し)
'*              : ・(ID名)_IdTenpoSelect          : 連動させる店舗セレクトボックスのID(例："idTenpoSelector"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected       : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : ・(ID名)_FlagRefineOnlyKigyo    : 絞り込み条件企業限定フラグ(0:店舗でも絞り込む 1:企業のみで絞り込む(※[M_企業仕入先]))
'*              : ・(ID名)_ExcludeAutoKenpinKubun : 除外する自動検品区分の設定（※現在は1の場合だけ、自動検品区分<>1とする）
'*              : ・(ID名)_ReferTorihikiSetting   : 取引設定参照区分(0:参照無し 1:[M_取引設定].[企業営業所設定区分] = 1で絞り込み)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE)
'*              :   Value : [M_企業仕入先].[仕入先CD]
'*              :   Text  : [M_企業仕入先].[仕入先略称]
'*              : ・vintValueType＝1(G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_NAME)
'*              :   Value : 仕入先CD4桁+仕入先略称
'*              :   Text  : (仕入先CD)+仕入先略称
'*              : ・vintValueType＝2(G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU)
'*              :   Value : 仕入先CD8桁+配送店舗CD4桁
'*              :   Text  : 仕入先略称 or 店舗名称
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 16.1.13  パラーメータ追加（選択無し表示ラベル変更） by 鈴木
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
Dim xId_FlagKeepSelected
Dim xId_FlagRefineOnlyKigyo
Dim xId_ExcludeAutoKenpinKubun
Dim xId_ReferTorihikiSetting
Dim xId_ShowNotTraded
	xId_InitValue				= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect			= xId_SelectBox & "_FlagNoSelect"
	xId_NoSelectLabelType   	= xId_SelectBox & "_NoSelectLabelType"
	xId_ValueType				= xId_SelectBox & "_ValueType"
	xId_IdKigyoSelect			= xId_SelectBox & "_IdKigyoSelect"
	xId_IdTenpoSelect			= xId_SelectBox & "_IdTenpoSelect"
	xId_FlagKeepSelected		= xId_SelectBox & "_FlagKeepSelected"
	xId_FlagRefineOnlyKigyo		= xId_SelectBox & "_FlagRefineOnlyKigyo"
	xId_ExcludeAutoKenpinKubun	= xId_SelectBox & "_ExcludeAutoKenpinKubun"
	xId_ReferTorihikiSetting	= xId_SelectBox & "_ReferTorihikiSetting"
	xId_ShowNotTraded	        = xId_SelectBox & "xId_ShowNotTraded"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_ValueType
Dim xAg_IdKigyoSelect
Dim xAg_IdTenpoSelect
Dim xAg_FlagKeepSelected
Dim xAg_FlagRefineOnlyKigyo
Dim xAg_ExcludeAutoKenpinKubun
Dim xAg_ReferTorihikiSetting
Dim xAg_ShowNotTraded
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_InitValue				= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect			= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_NoSelectLabelType	    = "ag_" & xId_SelectBox & "_NoSelectLabelType"
	xAg_ValueType				= "ag_" & xId_SelectBox & "_ValueType"
	xAg_IdKigyoSelect			= "ag_" & xId_SelectBox & "_IdKigyoSelect"
	xAg_IdTenpoSelect			= "ag_" & xId_SelectBox & "_IdTenpoSelect"
	xAg_IsValueUnique			= "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_FlagKeepSelected		= "ag_" & xId_SelectBox & "_FlagKeepSelected"
	xAg_FlagRefineOnlyKigyo		= "ag_" & xId_SelectBox & "_FlagRefineOnlyKigyo"
	xAg_ExcludeAutoKenpinKubun	= "ag_" & xId_SelectBox & "_ExcludeAutoKenpinKubun"
	xAg_ReferTorihikiSetting	= "ag_" & xId_SelectBox & "_ReferTorihikiSetting"
	xAg_ShowNotTraded	        = "ag_" & xId_SelectBox & "_ShowNotTraded"
	xAg_SetValue				= "ag_" & xId_SelectBox & "_SetValue"
	xAg_InitFlag				= "ag_" & xId_SelectBox & "_InitFlag"
	xAg_DisabledFlag			= "ag_" & xId_SelectBox & "_DisabledFlag"
	xAg_LoadFlag				= "ag_" & xId_SelectBox & "_LoadFlag"
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue				%> = "0";
var <% = xAg_FlagNoSelect			%> = "1";
var <% = xAg_NoSelectLabelType  	%> = "<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>";
var <% = xAg_ValueType				%> = "<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdKigyoSelect			%> = "";
var <% = xAg_IdTenpoSelect			%> = "";
var <% = xAg_FlagKeepSelected		%> = "0";
var <% = xAg_FlagRefineOnlyKigyo	%> = "0";
var <% = xAg_ExcludeAutoKenpinKubun	%> = "";
var <% = xAg_ReferTorihikiSetting	%> = "0";
var <% = xAg_ShowNotTraded      	%> = "0";
var <% = xAg_SetValue				%> = "0";
var <% = xAg_IsValueUnique			%> = false;
var <% = xAg_InitFlag				%> = true;
var <% = xAg_DisabledFlag			%> = false;
var <% = xAg_LoadFlag				%> = false;

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        cfInitialze_Select_Common();
        if ($("#<% = xId_InitValue              %>").size() != 0) {<% = xAg_InitValue               %> = $("#<% = xId_InitValue                 %>").val();}
        if ($("#<% = xId_FlagNoSelect           %>").size() != 0) {<% = xAg_FlagNoSelect            %> = $("#<% = xId_FlagNoSelect              %>").val();}
        if ($("#<% = xId_NoSelectLabelType  	%>").size() != 0) {<% = xAg_NoSelectLabelType   	%> = $("#<% = xId_NoSelectLabelType     	%>").val();}
        if ($("#<% = xId_ValueType              %>").size() != 0) {<% = xAg_ValueType               %> = $("#<% = xId_ValueType                 %>").val();}
        if ($("#<% = xId_IdKigyoSelect          %>").size() != 0) {<% = xAg_IdKigyoSelect           %> = $("#<% = xId_IdKigyoSelect             %>").val();}
        if ($("#<% = xId_IdTenpoSelect          %>").size() != 0) {<% = xAg_IdTenpoSelect           %> = $("#<% = xId_IdTenpoSelect             %>").val();}
        if ($("#<% = xId_FlagKeepSelected       %>").size() != 0) {<% = xAg_FlagKeepSelected        %> = $("#<% = xId_FlagKeepSelected          %>").val();}
        if ($("#<% = xId_FlagRefineOnlyKigyo    %>").size() != 0) {<% = xAg_FlagRefineOnlyKigyo     %> = $("#<% = xId_FlagRefineOnlyKigyo       %>").val();}
        if ($("#<% = xId_ExcludeAutoKenpinKubun %>").size() != 0) {<% = xAg_ExcludeAutoKenpinKubun  %> = $("#<% = xId_ExcludeAutoKenpinKubun    %>").val();}
        if ($("#<% = xId_ReferTorihikiSetting   %>").size() != 0) {<% = xAg_ReferTorihikiSetting    %> = $("#<% = xId_ReferTorihikiSetting      %>").val();}
        if ($("#<% = xId_ShowNotTraded          %>").size() != 0) {<% = xAg_ShowNotTraded           %> = $("#<% = xId_ShowNotTraded             %>").val();}
        switch (<% = xAg_ValueType %>) {
        case "<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>":
            <% = xAg_IsValueUnique %> = true;
            break;
        case "<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_NAME %>":
            <% = xAg_IsValueUnique %> = false;
            break;
        case "<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU %>":
            <% = xAg_IsValueUnique %> = false;
            break;
        default:
            <% If vblnDebugMode Then %>
            alert("デバッグモード警告：<% = xId_ValueType %>が不正です＝[" + <% = xAg_ValueType %> + "]");
            <% End If %>
            return;
        }
        <% = xAg_SetValue %> = <% = xAg_InitValue %>;
        
        if (<% = xAg_FlagNoSelect %> == "2") {
            if (!(<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>))) {
                <% = xAg_FlagNoSelect %> = "1";
            }
        }
        
        <%
        ' 親セレクトボックスとの連動を設定
        ' ・店舗選択(シングルセレクト)が存在する場合 ⇒ 店舗選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
        %>
        if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
            $("#" + <% = xAg_IdTenpoSelect %>).change(function(){
                if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                    if ($("#<% = xId_SelectBox %>").prop("multiple")) {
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
        } else if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
            $("#" + <% = xAg_IdKigyoSelect %>).change(function(){
                if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                    if ($("#<% = xId_SelectBox %>").prop("multiple")) {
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
            cfLoadSelect_<% = xId_SelectBox %>();
            if (agSelect_Common_FormId != "") {
                $("#" + agSelect_Common_FormId).bind("reset", function() {
                    <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                    <% = xAg_InitFlag %> = true;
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
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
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
	
	<%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
	var xSelKigyoCd = "0";
	if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
		xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
	}
	
	<%' 選択店舗Index取得（店舗選択(シングルセレクト)が存在する場合） '%>
	var xSelTenpo = "0";
	if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
		xSelTenpo = $("#" + <% = xAg_IdTenpoSelect %>).val();
	}
	
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#<% = xId_SelectBox %>").load
		(  "../../common_t/selectbox_param/shiiresaki/ShiiresakiSelect_ajax.asp"
		  , { strSelectId				: "<% = xId_SelectBox %>"
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, lngSelKigyoCd				: xSelKigyoCd
			, strSelTenpoIndex			: xSelTenpo
			, intFlgNoSelect			: <% = xAg_FlagNoSelect %>
			, intNoSelectLabelType		: <% = xAg_NoSelectLabelType %>
			, intValueType				: <% = xAg_ValueType %>
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			, intFlagRefineOnlyKigyo	: <% = xAg_FlagRefineOnlyKigyo %>
			, strExcludeAutoKenpinKubun	: <% = xAg_ExcludeAutoKenpinKubun %>
			, intReferTorihikiSetting	: <% = xAg_ReferTorihikiSetting %>
			, intShowNotTraded          : <% = xAg_ShowNotTraded %> 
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
