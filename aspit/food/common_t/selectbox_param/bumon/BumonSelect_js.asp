<!-- BumonSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : BumonSelect_js.asp
'*  機能概要        : 部門セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.8.5   先頭行の表示「未設定」を追加 by 吉村
'*                  : Rev 13.10.17 「NoDataToNoConfig」オプションを追加 by 吉村
'*                  : Rev 13.12.20 「FlgNoSelect」オプションに値2の動作を追加 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 15.1.29  「NoSelectLabelType」「OneDataAutoSelected」オプションを追加 by 吉村
'*                  : Rev 15.2.10  「FlagNoSelect」＝2に関するバグ修正 by 吉村
'*                  : Rev 15.3.13  「DisableAutoLinkage」オプションを追加 by 吉村
'*                  : Rev 15.4.14  「BumonKitenDate」オプションを追加 by 吉村
'*                  : Rev 16.9.8   No.16_028 スマホ一発発注　他 「(ID名)_ValueKigyoCd」「(ID名)_ValueTenpoCd」オプションを追加 by 吉村
'************************************************************************

Sub csIncludeBumonSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeBumonSelectHeader_Param()
'*  機能概要    : 部門セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 部門セレクトボックスのID（例："intBumon"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue            : 初期選択値
'*              : ・(ID名)_DisableAutoLinkage   : 自動連動無効化フラグ(0:自動連動を無効化しない(自動連動設定する)、1:自動連動を無効化する)
'*              : ・(ID名)_FlagNoSelect         : 選択無し表示フラグ(0:表示しない、1:表示する、2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
'*              : ・(ID名)_ValueType            : 値の持ち方（0:部門CD、1:部門CD4桁+部門名称、その他:エラー）
'*              : ・(ID名)_FlagKeepSelected     : 連動時値保持フラグ(0:保持しない、1:保持する)
'*              : ・(ID名)_NoSelectLabelType    : 選択なし項目のラベル区分(0:"選択無し"、5:"空白")
'*              : ・(ID名)_EnableNoConfig       : 未設定有効化フラグ(0:「未設定」を表示しない、1:「未設定」を表示する)
'*              : ・(ID名)_NoDataToNoConfig     : データ無し時未設定フラグ(0:設定OFF、1:データ無し時「未設定」のみを表示する)
'*              : ・(ID名)_OneDataAutoSelected  : 単一時自動セレクトフラグ(0:設定OFF、1:データが１つの場合はそのデータのみになる)
'*              : ・(ID名)_BumonKitenDate       : 部門基点日(M_部門.終了日付≧部門基点日…を表示する・未指定時は共通の起点日を使用する)
'*              : ・(ID名)_IdKigyoSelect        : 連動させる企業セレクトボックスのID(例："lngKigyo"・省略時連動無し)
'*              : ・(ID名)_IdTenpoSelect        : 連動させる店舗セレクトボックスのID(例："intTenpo"・省略時連動無し)
'*              : ・(ID名)_ValueKigyoCd         : 企業CD（指定時、(ID名)_IdKigyoSelectによる連動無効）
'*              : ・(ID名)_ValueTenpoCd         : 店舗CD（指定時、(ID名)_IdTenpoSelectによる連動無効）
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_BUMON_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 部門CD
'*              :   Text  : 部門名称
'*              : ・vintValueType＝1(G_CON_BUMON_SELECT_VALUE_TYPE_NAME)
'*              :   Value : 部門CD4桁+部門名称
'*              :   Text  : (部門CD)+部門名称
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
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
Dim xId_DisableAutoLinkage
Dim xId_FlagNoSelect
Dim xId_NoSelectLabelType
Dim xId_EnableNoConfig
Dim xId_NoDataToNoConfig
Dim xId_OneDataAutoSelected
Dim xId_BumonKitenDate
Dim xId_ValueType
Dim xId_IdKigyoSelect
Dim xId_IdTenpoSelect
Dim xId_ValueKigyoCd
Dim xId_ValueTenpoCd
Dim xId_FlagKeepSelected
    xId_InitValue           = xId_SelectBox & "_InitValue"
    xId_DisableAutoLinkage  = xId_SelectBox & "_DisableAutoLinkage"
    xId_FlagNoSelect        = xId_SelectBox & "_FlagNoSelect"
    xId_NoSelectLabelType   = xId_SelectBox & "_NoSelectLabelType"
    xId_EnableNoConfig      = xId_SelectBox & "_EnableNoConfig"
    xId_NoDataToNoConfig    = xId_SelectBox & "_NoDataToNoConfig"
    xId_OneDataAutoSelected = xId_SelectBox & "_OneDataAutoSelected"
    xId_BumonKitenDate      = xId_SelectBox & "_BumonKitenDate"
    xId_ValueType           = xId_SelectBox & "_ValueType"
    xId_IdKigyoSelect       = xId_SelectBox & "_IdKigyoSelect"
    xId_IdTenpoSelect       = xId_SelectBox & "_IdTenpoSelect"
    xId_ValueKigyoCd        = xId_SelectBox & "_ValueKigyoCd"
    xId_ValueTenpoCd        = xId_SelectBox & "_ValueTenpoCd"
    xId_FlagKeepSelected    = xId_SelectBox & "_FlagKeepSelected"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_DisableAutoLinkage
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_EnableNoConfig
Dim xAg_NoDataToNoConfig
Dim xAg_OneDataAutoSelected
Dim xAg_ValueType
Dim xAg_IdKigyoSelect
Dim xAg_IdTenpoSelect
Dim xAg_ValueKigyoCd
Dim xAg_ValueTenpoCd
Dim xAg_FlagKeepSelected
Dim xAg_SetValue            '設定値
Dim xAg_IsValueUnique       'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag            '初期表示フラグ
Dim xAg_DisabledFlag        '不活性フラグ
Dim xAg_LoadFlag            'ロード中フラグ
    xAg_InitValue           = "ag_" & xId_SelectBox & "_InitValue"
    xAg_DisableAutoLinkage  = "ag_" & xId_SelectBox & "_DisableAutoLinkage"
    xAg_FlagNoSelect        = "ag_" & xId_SelectBox & "_FlagNoSelect"
    xAg_NoSelectLabelType   = "ag_" & xId_SelectBox & "_NoSelectLabelType"
    xAg_EnableNoConfig      = "ag_" & xId_SelectBox & "_EnableNoConfig"
    xAg_NoDataToNoConfig    = "ag_" & xId_SelectBox & "_NoDataToNoConfig"
    xAg_OneDataAutoSelected = "ag_" & xId_SelectBox & "_OneDataAutoSelected"
    xAg_ValueType           = "ag_" & xId_SelectBox & "_ValueType"
    xAg_IdKigyoSelect       = "ag_" & xId_SelectBox & "_IdKigyoSelect"
    xAg_IdTenpoSelect       = "ag_" & xId_SelectBox & "_IdTenpoSelect"
    xAg_ValueKigyoCd        = "ag_" & xId_SelectBox & "_ValueKigyoCd"
    xAg_ValueTenpoCd        = "ag_" & xId_SelectBox & "_ValueTenpoCd"
    xAg_FlagKeepSelected    = "ag_" & xId_SelectBox & "_FlagKeepSelected"
    xAg_SetValue            = "ag_" & xId_SelectBox & "_SetValue"
    xAg_IsValueUnique       = "ag_" & xId_SelectBox & "_IsValueUnique"
    xAg_InitFlag            = "ag_" & xId_SelectBox & "_InitFlag"
    xAg_DisabledFlag        = "ag_" & xId_SelectBox & "_DisabledFlag"
    xAg_LoadFlag            = "ag_" & xId_SelectBox & "_LoadFlag"
    
    Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue          %> = "0";
var <% = xAg_DisableAutoLinkage %> = "0";
var <% = xAg_FlagNoSelect       %> = "1";
var <% = xAg_NoSelectLabelType  %> = "<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>";
var <% = xAg_EnableNoConfig     %> = "0";
var <% = xAg_NoDataToNoConfig   %> = "0";
var <% = xAg_OneDataAutoSelected%> = "0";
var <% = xAg_ValueType          %> = "<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdKigyoSelect      %> = "";
var <% = xAg_IdTenpoSelect      %> = "";
var <% = xAg_ValueKigyoCd       %> = "0";
var <% = xAg_ValueTenpoCd       %> = "0";
var <% = xAg_FlagKeepSelected   %> = "0";
var <% = xAg_SetValue           %> = "0";
var <% = xAg_IsValueUnique      %> = false;
var <% = xAg_InitFlag           %> = true;
var <% = xAg_DisabledFlag       %> = false;
var <% = xAg_LoadFlag           %> = false;

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 %>
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        cfInitialze_Select_Common();
        cfInitialze_Select_<% = xId_SelectBox %>();
        <% = xAg_SetValue %> = <% = xAg_InitValue %>;
        
        if (<% = xAg_DisableAutoLinkage %> !== "1") {
            cfBindAutoLinkage_<% = xId_SelectBox %>();
        }
    }
})
<%
'************************************************************************
'*  JS関数名    : cfInitialze_Select_(ID名)
'*  機能概要    : 変数の初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.13  新規作成 by 吉村
'************************************************************************
%>
function cfInitialze_Select_<% = xId_SelectBox %>() {
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        if ($("#<% = xId_InitValue          %>").size() != 0) {<% = xAg_InitValue           %> = $("#<% = xId_InitValue             %>").val();}
        if ($("#<% = xId_DisableAutoLinkage %>").size() != 0) {<% = xAg_DisableAutoLinkage  %> = $("#<% = xId_DisableAutoLinkage    %>").val();}
        if ($("#<% = xId_FlagNoSelect       %>").size() != 0) {<% = xAg_FlagNoSelect        %> = $("#<% = xId_FlagNoSelect          %>").val();}
        if ($("#<% = xId_NoSelectLabelType  %>").size() != 0) {<% = xAg_NoSelectLabelType   %> = $("#<% = xId_NoSelectLabelType     %>").val();}
        if ($("#<% = xId_EnableNoConfig     %>").size() != 0) {<% = xAg_EnableNoConfig      %> = $("#<% = xId_EnableNoConfig        %>").val();}
        if ($("#<% = xId_NoDataToNoConfig   %>").size() != 0) {<% = xAg_NoDataToNoConfig    %> = $("#<% = xId_NoDataToNoConfig      %>").val();}
        if ($("#<% = xId_OneDataAutoSelected%>").size() != 0) {<% = xAg_OneDataAutoSelected %> = $("#<% = xId_OneDataAutoSelected   %>").val();}
        if ($("#<% = xId_ValueType          %>").size() != 0) {<% = xAg_ValueType           %> = $("#<% = xId_ValueType             %>").val();}
        if ($("#<% = xId_IdKigyoSelect      %>").size() != 0) {<% = xAg_IdKigyoSelect       %> = $("#<% = xId_IdKigyoSelect         %>").val();}
        if ($("#<% = xId_IdTenpoSelect      %>").size() != 0) {<% = xAg_IdTenpoSelect       %> = $("#<% = xId_IdTenpoSelect         %>").val();}
        if ($("#<% = xId_ValueKigyoCd       %>").size() != 0) {<% = xAg_ValueKigyoCd        %> = $("#<% = xId_ValueKigyoCd          %>").val();}
        if ($("#<% = xId_ValueTenpoCd       %>").size() != 0) {<% = xAg_ValueTenpoCd        %> = $("#<% = xId_ValueTenpoCd          %>").val();}
        if ($("#<% = xId_FlagKeepSelected   %>").size() != 0) {<% = xAg_FlagKeepSelected    %> = $("#<% = xId_FlagKeepSelected      %>").val();}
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
        
        if (<% = xAg_FlagNoSelect %> == "2") {
            if (!(<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>))) {
                <% = xAg_FlagNoSelect %> = "1";
            }
        }
    }
}
<%
'************************************************************************
'*  JS関数名    : cfBindAutoLinkage_(ID名)
'*  機能概要    : 自動連動設定処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.13  新規作成 by 吉村
'************************************************************************
%>
function cfBindAutoLinkage_<% = xId_SelectBox %>() {
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        <%
        ' 親セレクトボックスとの連動を設定
        ' ・店舗選択(シングルセレクト)が存在し、店舗CD指定なしの場合 ⇒ 店舗選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・企業選択(シングルセレクト)が存在し、企業CD指定なしの場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
        %>
        if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>) && <% = xAg_ValueTenpoCd %> == "0") {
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
                    cfOnReset_<% = xId_SelectBox %>(false);
                });
            }
        } else if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>) && <% = xAg_ValueKigyoCd %> == "0") {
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
                    cfOnReset_<% = xId_SelectBox %>(false);
                });
            }
        } else {
            cfLoadSelect_<% = xId_SelectBox %>();
            if (agSelect_Common_FormId != "") {
                $("#" + agSelect_Common_FormId).bind("reset", function() {
                    cfOnReset_<% = xId_SelectBox %>(true);
                });
            }
        }
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnReset_(ID名)
'*  機能概要    : リセット時処理
'*  引数        : vRequireLoad : 連動の親ならばtrue、連動の子ならばfalse
'*  備考        : 
'*  更新履歴    : Rev 15.3.13  新規作成 by 吉村
'************************************************************************
%>
function cfOnReset_<% = xId_SelectBox %>(vRequireLoad) {
    <% = xAg_SetValue %> = <% = xAg_InitValue %>;
    <% = xAg_InitFlag %> = true;
    if (vRequireLoad) {
        cfLoadSelect_<% = xId_SelectBox %>();
    }
}
<%
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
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
    
    if (<% = xAg_DisableAutoLinkage %> == "1") {
        <%' 変数の再初期化 %>
        cfInitialze_Select_<% = xId_SelectBox %>();
    }
    
    <%' 選択企業CD取得（企業選択(シングルセレクト)が存在し、選択企業CD指定なしの場合） %>
    var xSelKigyoCd = "0";
    if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>) && <% = xAg_ValueKigyoCd %> == "0") {
        xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
    }
    <%' 選択店舗の値取得（店舗選択(シングルセレクト)が存在し、店舗CD指定なしの場合） %>
    var xSelTenpo = 0;
    if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>) && <% = xAg_ValueTenpoCd %> == "0") {
        xSelTenpo = $("#" + <% = xAg_IdTenpoSelect %>).val();
    }
    <%' 部門基点日の取得 %>
    var xBumonKitenDate = agSelect_Common_KitenDay;
    if ($("#<% = xId_BumonKitenDate %>").val()) {
        xBumonKitenDate = $("#<% = xId_BumonKitenDate %>").val();
    }
    
    <%' Ajax処理実施 %>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#<% = xId_SelectBox %>").load
        (  "../../common_t/selectbox_param/bumon/BumonSelect_ajax.asp"
          , { strSelectId               : "<% = xId_SelectBox %>"
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , lngSelKigyoCd             : xSelKigyoCd
            , strSelTenpo               : xSelTenpo
            , lngKigyoCd                : <% = xAg_ValueKigyoCd %>
            , lngTenpoCd                : <% = xAg_ValueTenpoCd %>
            , intFlgNoSelect            : <% = xAg_FlagNoSelect %>
            , intNoSelectLabelType      : <% = xAg_NoSelectLabelType %>
            , intEnableNoConfig         : <% = xAg_EnableNoConfig %>
            , intNoDataToNoConfig       : <% = xAg_NoDataToNoConfig %>
            , intOneDataAutoSelected    : <% = xAg_OneDataAutoSelected %>
            , strBumonKitenDate         : xBumonKitenDate
            , intValueType              : <% = xAg_ValueType %>
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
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
