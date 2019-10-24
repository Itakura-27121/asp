<!-- ShiiresakiSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : ShiiresakiSelect_js.asp
'*  機能概要        : 仕入先セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************

Sub asIncludeShiiresakiSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub asIncludeShiiresakiSelectHeader_Param()
'*  機能概要    : 仕入先セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 仕入先セレクトボックスのID（例："idShiiresakiSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue           : 初期選択値
'*              : ・(ID名)_FlagNoSelect        : 選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
'*              : ・(ID名)_ValueType           : 値の持ち方（0:仕入先CD、2:仕入先CD8桁+配送店舗CD4桁、その他:エラー）
'*              : ・(ID名)_IdKigyoSelect       : 連動させる企業セレクトボックスのID(例："idKigyoSelector"・省略時連動無し)
'*              : ・(ID名)_IdTenpoSelect       : 連動させる店舗セレクトボックスのID(例："idTenpoSelector"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected    : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : ・(ID名)_FlagRefineOnlyKigyo : 絞り込み条件企業限定フラグ(0:店舗でも絞り込む 1:企業のみで絞り込む(※[M_企業仕入先]))
'*              : ・(ID名)_ExcludeAutoKenpinKubun : 除外する自動検品区分の設定（※現在は1の場合だけ、自動検品区分<>1とする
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
'*  更新履歴    : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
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
Dim xId_IdKigyoSelect
Dim xId_IdTenpoSelect
Dim xId_FlagKeepSelected
Dim xId_FlagRefineOnlyKigyo
Dim xId_ExcludeAutoKenpinKubun
	xId_InitValue				= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect			= xId_SelectBox & "_FlagNoSelect"
	xId_ValueType				= xId_SelectBox & "_ValueType"
	xId_IdKigyoSelect			= xId_SelectBox & "_IdKigyoSelect"
	xId_IdTenpoSelect			= xId_SelectBox & "_IdTenpoSelect"
	xId_FlagKeepSelected		= xId_SelectBox & "_FlagKeepSelected"
	xId_FlagRefineOnlyKigyo		= xId_SelectBox & "_FlagRefineOnlyKigyo"
	xId_ExcludeAutoKenpinKubun	= xId_SelectBox & "_ExcludeAutoKenpinKubun"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_ValueType
Dim xAg_IdKigyoSelect
Dim xAg_IdTenpoSelect
Dim xAg_FlagKeepSelected
Dim xAg_FlagRefineOnlyKigyo
Dim xAg_ExcludeAutoKenpinKubun
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_InitValue				= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect			= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_ValueType				= "ag_" & xId_SelectBox & "_ValueType"
	xAg_IdKigyoSelect			= "ag_" & xId_SelectBox & "_IdKigyoSelect"
	xAg_IdTenpoSelect			= "ag_" & xId_SelectBox & "_IdTenpoSelect"
	xAg_IsValueUnique			= "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_FlagKeepSelected		= "ag_" & xId_SelectBox & "_FlagKeepSelected"
	xAg_FlagRefineOnlyKigyo		= "ag_" & xId_SelectBox & "_FlagRefineOnlyKigyo"
	xAg_ExcludeAutoKenpinKubun	= "ag_" & xId_SelectBox & "_ExcludeAutoKenpinKubun"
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
var <% = xAg_ValueType				%> = "<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdKigyoSelect			%> = "";
var <% = xAg_IdTenpoSelect			%> = "";
var <% = xAg_FlagKeepSelected		%> = "0";
var <% = xAg_FlagRefineOnlyKigyo	%> = "0";
var <% = xAg_ExcludeAutoKenpinKubun	%> = "";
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
        if ($("#<% = xId_ValueType              %>").size() != 0) {<% = xAg_ValueType               %> = $("#<% = xId_ValueType                 %>").val();}
        if ($("#<% = xId_IdKigyoSelect          %>").size() != 0) {<% = xAg_IdKigyoSelect           %> = $("#<% = xId_IdKigyoSelect             %>").val();}
        if ($("#<% = xId_IdTenpoSelect          %>").size() != 0) {<% = xAg_IdTenpoSelect           %> = $("#<% = xId_IdTenpoSelect             %>").val();}
        if ($("#<% = xId_FlagKeepSelected       %>").size() != 0) {<% = xAg_FlagKeepSelected        %> = $("#<% = xId_FlagKeepSelected          %>").val();}
        if ($("#<% = xId_FlagRefineOnlyKigyo    %>").size() != 0) {<% = xAg_FlagRefineOnlyKigyo     %> = $("#<% = xId_FlagRefineOnlyKigyo       %>").val();}
        if ($("#<% = xId_ExcludeAutoKenpinKubun %>").size() != 0) {<% = xAg_ExcludeAutoKenpinKubun  %> = $("#<% = xId_ExcludeAutoKenpinKubun    %>").val();}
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
                afLoadSelect_<% = xId_SelectBox %>();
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
                afLoadSelect_<% = xId_SelectBox %>();
            });
            if (agSelect_Common_FormId != "") {
                $("#" + agSelect_Common_FormId).bind("reset", function() {
                    <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                    <% = xAg_InitFlag %> = true;
                });
            }
        } else {
            afLoadSelect_<% = xId_SelectBox %>();
            if (agSelect_Common_FormId != "") {
                $("#" + agSelect_Common_FormId).bind("reset", function() {
                    <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                    <% = xAg_InitFlag %> = true;
                    afLoadSelect_<% = xId_SelectBox %>();
                });
            }
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : afLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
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
	
	<%' 選択店舗Index取得（店舗選択(シングルセレクト)が存在する場合） '%>
	var xSelTenpo = "0";
	if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
		xSelTenpo = $("#" + <% = xAg_IdTenpoSelect %>).val();
	}
	
	csAspitLoad({
	    selector   : "#<% = xId_SelectBox %>"
        ,name       : "afLoadSelect_<% = xId_SelectBox %>"
        ,url        : "../tsf050/shiiresaki/ShiiresakiSelect_ajax.asp"
        ,data       : { strSelectId				: "<% = xId_SelectBox %>"
			            , intMode					: agSelect_Common_Mode
			            , lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			            , strLogonUserId			: agSelect_Common_LogonUserId
			            , intTenpoKubun				: agSelect_Common_TenpoKubun
			            , strKitenDay				: agSelect_Common_KitenDay
			            , lngSelKigyoCd				: xSelKigyoCd
			            , strSelTenpoIndex			: xSelTenpo
			            , intFlgNoSelect			: <% = xAg_FlagNoSelect %>
			            , intValueType				: <% = xAg_ValueType %>
			            , blnDebugMode				: "<% = vblnDebugMode %>"
			            , intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			            , intFlagRefineOnlyKigyo	: <% = xAg_FlagRefineOnlyKigyo %>
			            , strExcludeAutoKenpinKubun	: <% = xAg_ExcludeAutoKenpinKubun %>
			            }
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : afLoadSelect_<% = xId_SelectBox %>_success
        ,error      : afLoadSelect_<% = xId_SelectBox %>_error
        });

}
function afLoadSelect_<% = xId_SelectBox %>_success(text, status) {
    switch(text) {
        case "<%=G_CON_RESULT_CODE_NG_RETRY_POSSIBLE%>":
            $("#divHeader").hide();
            $("#divMeisai").hide();
            $("#divSetumei").hide();
            $("#idCommonCommentBlock").hide();
            $(".CommandButton").hide();
            afShowMessage("<%= MSG_ERR001%>");
            break;
        case "<%=G_CON_RESULT_CODE_NG%>":
            $("#divHeader").hide();
            $("#divMeisai").hide();
            $("#divSetumei").hide();
            $("#idCommonCommentBlock").hide();
            $(".CommandButton").hide();
            afShowMessage("<%= MSG_ERR057%>");
            break;
        default:
            <%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う'
            Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
            %>
            break;
    }

}

function afLoadSelect_<% = xId_SelectBox %>_error(text, status) {
    $("#divHeader").hide();
    $("#divMeisai").hide();
    $("#divSetumei").hide();
    $("#idCommonCommentBlock").hide();
    $(".CommandButton").hide();
    afShowMessage("<%= MSG_ERR057%>");
}
//-->
</script>
<%
End Sub
%>
