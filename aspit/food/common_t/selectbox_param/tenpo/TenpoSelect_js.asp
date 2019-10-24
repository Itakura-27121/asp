<!-- TenpoSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : TenpoSelect_js.asp
'*  機能概要        : 店舗セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.11.8  「(ID名)_AddHaisouTenpo」追加 by 吉村
'*                  : Rev 14.4.9   「(ID名)_IdGyotaiSelect」追加 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 14.12.11 xAg_ValueTypeの初期値指定誤りを修正 by 吉村
'*                  : Rev 15.3.12  企業セレクトの「DataFilterKubun」オプションに対応 by 吉村
'*                  : Rev 15.3.18  「FlagKeepSelected」のマルチセレクト時バグを修正 by 吉村
'*                  : Rev 15.4.16  「FlagNoSelect」オプションに値2の動作を追加 by 吉村
'*                  : Rev 16.1.13  パラーメータ追加（選択無し表示ラベル変更） by 鈴木
'*                  : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*                  : Rev 18.3.2   「DisableAutoLinkage」オプション、「(ID名)_IdChikuSelect」追加を追加 by 鈴木
'************************************************************************

Sub csIncludeTenpoSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeTenpoSelectHeader_Param()
'*  機能概要    : 店舗セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 店舗セレクトボックスのID（例："idTenpoSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue            : 初期選択値
'*              : ・(ID名)_DisableAutoLinkage   : 自動連動無効化フラグ(0:自動連動を無効化しない(自動連動設定する)、1:自動連動を無効化する)
'*              : ・(ID名)_FlagNoSelect         : 選択無し表示フラグ(0:表示しない、1:表示する、2:連動の直近の親(企業)が選択無しの場合選択無しのみ)
'*              : ・(ID名)_NoSelectLabelType    : 選択無し項目のラベル区分
'*              : ・(ID名)_FlagTenpoTanka       : 絞込用店舗単価適用区分(0:店舗単価適用しない店舗のみ 1:店舗単価適用する店舗のみ 9:全て)
'*              : ・(ID名)_FlagHacchuBunrui     : 発注分類必須フラグ(0:なし 1:発注分類必須)
'*              : ・(ID名)_ValueType            : 値の持ち方（0:店舗INDEX、その他:エラー）
'*              : ・(ID名)_IdKigyoSelect        : 連動させる企業セレクトボックスのID(例："idKigyoSelector"・省略時連動無し)
'*              : ・(ID名)_IdGyotaiSelect       : 連動させる業態セレクトボックスのID(例："idGyotaiSelector"・省略時連動無し)
'*              : ・(ID名)_IdChikuSelect        : 連動させる地区セレクトボックスのID(例："idChikuSelector"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected     : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : ・(ID名)_ThisTenpoKubun       : このセレクトボックス専用の店舗区分
'*              : ・(ID名)_AddHaisouTenpo       : 9999:"配送部門（店舗設定）"の追加フラグ(0:追加しない 1:追加する)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX)
'*              :   Value : 店舗INDEX
'*              :   Text  : 店舗名称
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 16.1.13  パラーメータ追加（選択無し表示ラベル変更） by 鈴木
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*              : Rev 18.3.2   地区追加対応 by 鈴木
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
Dim xId_DisableAutoLinkage
Dim xId_FlagNoSelect
Dim xId_NoSelectLabelType
Dim xId_FlagTenpoTanka
Dim xId_FlagHacchuBunrui
Dim xId_ValueType
Dim xId_IdKigyoSelect
Dim xId_IdGyotaiSelect
Dim xId_IdChikuSelect
Dim xId_FlagKeepSelected
Dim xId_ThisTenpoKubun
Dim xId_AddHaisouTenpo
    xId_InitValue           = xId_SelectBox & "_InitValue"
    xId_DisableAutoLinkage  = xId_SelectBox & "_DisableAutoLinkage"
    xId_FlagNoSelect        = xId_SelectBox & "_FlagNoSelect"
    xId_NoSelectLabelType	= xId_SelectBox & "_NoSelectLabelType"
	xId_FlagTenpoTanka      = xId_SelectBox & "_FlagTenpoTanka"
    xId_FlagHacchuBunrui    = xId_SelectBox & "_FlagHacchuBunrui"
    xId_ValueType           = xId_SelectBox & "_ValueType"
    xId_IdKigyoSelect       = xId_SelectBox & "_IdKigyoSelect"
    xId_IdGyotaiSelect      = xId_SelectBox & "_IdGyotaiSelect"
    xId_IdChikuSelect       = xId_SelectBox & "_IdChikuSelect"
    xId_FlagKeepSelected    = xId_SelectBox & "_FlagKeepSelected"
    xId_ThisTenpoKubun      = xId_SelectBox & "_ThisTenpoKubun"
    xId_AddHaisouTenpo      = xId_SelectBox & "_AddHaisouTenpo"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_DisableAutoLinkage
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_FlagTenpoTanka
Dim xAg_FlagHacchuBunrui
Dim xAg_ValueType
Dim xAg_IdKigyoSelect
Dim xAg_IdGyotaiSelect
Dim xAg_ValueTypeGyotai
Dim xAg_IdChikuSelect
Dim xAg_ValueTypeChiku
Dim xAg_FlagKeepSelected
Dim xAg_ThisTenpoKubun
Dim xAg_AddHaisouTenpo
Dim xAg_SetValue            '設定値
Dim xAg_IsValueUnique       'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag            '初期表示フラグ
Dim xAg_DisabledFlag        '不活性フラグ
Dim xAg_LoadFlag            'ロード中フラグ
    xAg_InitValue           = "ag_" & xId_SelectBox & "_InitValue"
    xAg_DisableAutoLinkage  = "ag_" & xId_SelectBox & "_DisableAutoLinkage"
    xAg_FlagNoSelect        = "ag_" & xId_SelectBox & "_FlagNoSelect"
    xAg_NoSelectLabelType	= "ag_" & xId_SelectBox & "_NoSelectLabelType"
	xAg_FlagTenpoTanka      = "ag_" & xId_SelectBox & "_FlagTenpoTanka"
    xAg_FlagHacchuBunrui    = "ag_" & xId_SelectBox & "_FlagHacchuBunrui"
    xAg_ValueType           = "ag_" & xId_SelectBox & "_ValueType"
    xAg_IdKigyoSelect       = "ag_" & xId_SelectBox & "_IdKigyoSelect"
    xAg_IdGyotaiSelect      = "ag_" & xId_SelectBox & "_IdGyotaiSelect"
    xAg_ValueTypeGyotai     = "ag_" & xId_SelectBox & "_ValueTypeGyotai"
    xAg_IdChikuSelect       = "ag_" & xId_SelectBox & "_IdChikuSelect"
    xAg_ValueTypeChiku      = "ag_" & xId_SelectBox & "_ValueTypeChiku"
    xAg_FlagKeepSelected    = "ag_" & xId_SelectBox & "_FlagKeepSelected"
    xAg_ThisTenpoKubun      = "ag_" & xId_SelectBox & "_ThisTenpoKubun"
    xAg_AddHaisouTenpo      = "ag_" & xId_SelectBox & "_AddHaisouTenpo"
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
var <% = xAg_NoSelectLabelType	%> = "<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>";
var <% = xAg_FlagTenpoTanka     %> = "9";
var <% = xAg_FlagHacchuBunrui   %> = "0";
var <% = xAg_ValueType          %> = "<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>";
var <% = xAg_IdKigyoSelect      %> = "";
var <% = xAg_IdGyotaiSelect     %> = "";
var <% = xAg_ValueTypeGyotai    %> = "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdChikuSelect      %> = "";
var <% = xAg_ValueTypeChiku     %> = "<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_FlagKeepSelected   %> = "0";
var <% = xAg_ThisTenpoKubun     %> = "";
var <% = xAg_AddHaisouTenpo     %> = "0";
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
'*  更新履歴    : Rev 15.3.18  新規作成 by 吉村
'*              : Rev 18.3.2   地区追加対応 by 鈴木
'************************************************************************
%>
function cfInitialze_Select_<% = xId_SelectBox %>() {
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        cfInitialze_Select_Common();
        if ($("#<% = xId_InitValue          %>").size() != 0) {<% = xAg_InitValue           %> = $("#<% = xId_InitValue          %>").val();}
        if ($("#<% = xId_DisableAutoLinkage %>").size() != 0) {<% = xAg_DisableAutoLinkage  %> = $("#<% = xId_DisableAutoLinkage %>").val();}
        if ($("#<% = xId_FlagNoSelect       %>").size() != 0) {<% = xAg_FlagNoSelect        %> = $("#<% = xId_FlagNoSelect       %>").val();}
        if ($("#<% = xId_NoSelectLabelType	%>").size() != 0) {<% = xAg_NoSelectLabelType	%> = $("#<% = xId_NoSelectLabelType  %>").val();}
        if ($("#<% = xId_FlagTenpoTanka     %>").size() != 0) {<% = xAg_FlagTenpoTanka      %> = $("#<% = xId_FlagTenpoTanka     %>").val();}
        if ($("#<% = xId_FlagHacchuBunrui   %>").size() != 0) {<% = xAg_FlagHacchuBunrui    %> = $("#<% = xId_FlagHacchuBunrui   %>").val();}
        if ($("#<% = xId_ValueType          %>").size() != 0) {<% = xAg_ValueType           %> = $("#<% = xId_ValueType          %>").val();}
        if ($("#<% = xId_IdKigyoSelect      %>").size() != 0) {<% = xAg_IdKigyoSelect       %> = $("#<% = xId_IdKigyoSelect      %>").val();}
        if ($("#<% = xId_IdGyotaiSelect     %>").size() != 0) {<% = xAg_IdGyotaiSelect      %> = $("#<% = xId_IdGyotaiSelect     %>").val();}
        if ($("#<% = xId_IdChikuSelect      %>").size() != 0) {<% = xAg_IdChikuSelect       %> = $("#<% = xId_IdChikuSelect      %>").val();}
        if ($("#<% = xId_FlagKeepSelected   %>").size() != 0) {<% = xAg_FlagKeepSelected    %> = $("#<% = xId_FlagKeepSelected   %>").val();}
        if ($("#<% = xId_ThisTenpoKubun     %>").size() != 0) {<% = xAg_ThisTenpoKubun      %> = $("#<% = xId_ThisTenpoKubun     %>").val();}
        if ($("#<% = xId_AddHaisouTenpo     %>").size() != 0) {<% = xAg_AddHaisouTenpo      %> = $("#<% = xId_AddHaisouTenpo     %>").val();}
        switch (<% = xAg_ValueType %>) {
        case "<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>":
            <% = xAg_IsValueUnique %> = true;
            break;
        default:
            <% If vblnDebugMode Then %>
            alert("デバッグモード警告：<% = xId_ValueType %>が不正です＝[" + <% = xAg_ValueType %> + "]");
            <% End If %>
            return;
        }
        if ($("#" + <% = xAg_IdGyotaiSelect %> + "_ValueType").size() != 0) {
            <% = xAg_ValueTypeGyotai %> = $("#" + <% = xAg_IdGyotaiSelect %> + "_ValueType").val();
        }
        if ($("#" + <% = xAg_IdChikuSelect %> + "_ValueType").size() != 0) {
            <% = xAg_ValueTypeChiku %> = $("#" + <% = xAg_IdChikuSelect %> + "_ValueType").val();
        }

        if (<% = xAg_FlagNoSelect %> == "2") {
            if (!(<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>))) {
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
'*  更新履歴    : Rev 15.3.18  新規作成 by 吉村
'*              : Rev 18.3.2   地区追加対応 by 鈴木
'************************************************************************
%>
function cfBindAutoLinkage_<% = xId_SelectBox %>() {
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        <%
        ' 親セレクトボックスとの連動を設定
        ' ・業態選択(シングルセレクト)が存在する場合 ⇒ 業態選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・地区選択(シングルセレクト)が存在する場合 ⇒ 地区選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
        %>
        if (<% = xAg_IdGyotaiSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdGyotaiSelect %>)) {
            $("#" + <% = xAg_IdGyotaiSelect %>).change(function(){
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
        } else if (<% = xAg_IdChikuSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdChikuSelect %>)) {
            $("#" + <% = xAg_IdChikuSelect %>).change(function(){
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
}
<%'
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 18.3.2   地区追加対応 by 鈴木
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
    
    if (<% = xAg_DisableAutoLinkage %> == "1") {
        <%' 変数の再初期化 %>
        cfInitialze_Select_<% = xId_SelectBox %>();
    }

    <%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） '%>
    var xSelKigyoCd = "0";
    var xintKigyoDataFilterKubun = "<% = G_CON_KIGYO_DATA_FILTER_NONE %>";
    if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
        xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
    }
    if ($("#" + <% = xAg_IdKigyoSelect %> + "_DataFilterKubun").size() != 0) {
        xintKigyoDataFilterKubun = $("#" + <% = xAg_IdKigyoSelect %> + "_DataFilterKubun").val();
    }
    <%' 選択業態CD取得（業態選択(シングルセレクト)が存在する場合） '%>
    var xSelGyotai = "0";
    if (<% = xAg_IdGyotaiSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdGyotaiSelect %>)) {
        xSelGyotai = $("#" + <% = xAg_IdGyotaiSelect %>).val();
        switch (<% = xAg_ValueTypeGyotai %>) {
        case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>":
            break;
        case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>":
            if (xSelGyotai.length >= 8) {
                xSelGyotai = xSelGyotai.substring(8) - 0;
            }
            break;
        }
    }
    <%' 選択地区CD取得（地区選択(シングルセレクト)が存在する場合） '%>
    var xSelChiku = "0";
    if (<% = xAg_IdChikuSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdChikuSelect %>)) {
        xSelChiku = $("#" + <% = xAg_IdChikuSelect %>).val();
        switch (<% = xAg_ValueTypeChiku %>) {
            case "<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>":
                break;
            case "<% = G_CON_CHIKU_SELECT_VALUE_TYPE_KIGYO_CHIKU %>":
                if (xSelChiku.length >= 8) {
                    xSelChiku = xSelChiku.substring(8) - 0;
                }
                break;
        }
    }
    
    <%' Ajax処理実施 '%>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#<% = xId_SelectBox %>").load
        (  "../../common_t/selectbox_param/tenpo/TenpoSelect_ajax.asp"
          , { strSelectId               : "<% = xId_SelectBox %>"
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : (<% = xAg_ThisTenpoKubun %> == "") ? agSelect_Common_TenpoKubun : <% = xAg_ThisTenpoKubun %>
            , strKitenDay               : agSelect_Common_KitenDay
            , lngSelKigyoCd             : xSelKigyoCd
            , strSelGyotai              : xSelGyotai
            , strSelChiku               : xSelChiku
            , intKigyoDataFilterKubun   : xintKigyoDataFilterKubun
            , intFlgNoSelect            : <% = xAg_FlagNoSelect %>
            , intNoSelectLabelType		: <% = xAg_NoSelectLabelType %>
			, intFilterTankaKubun       : <% = xAg_FlagTenpoTanka %>
            , intRequireHacchuBunrui    : <% = xAg_FlagHacchuBunrui %>
            , intAddHaisouTenpo         : <% = xAg_AddHaisouTenpo %>
            , intValueType              : <% = xAg_ValueType %>
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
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
