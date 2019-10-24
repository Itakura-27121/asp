<!-- ShokuzaiChuBunruiSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : ShokuzaiChuBunruiSelect_js.asp
'*  機能概要        : 食材中分類セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.10.30 FlagNoSelectオプションで「2:連動の直近の親(大分類)が選択無しの場合選択無しのみ」を追加 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 15.2.2   大分類のValueType＝1を加味 by 吉村
'*                  : Rev 15.2.10  「FlagNoSelect」＝2に関するバグ修正 by 吉村
'*                  : Rev 15.3.18  「FlagKeepSelected」のマルチセレクト時バグを修正 by 吉村
'*                  : Rev 15.4.14  「IdTenpoSelect」オプションを追加 by 吉村
'*                  : Rev 16.1.13  パラーメータ追加（選択無し表示ラベル変更） by 鈴木
'************************************************************************

Sub csIncludeShokuzaiChuBunruiSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeShokuzaiChuBunruiSelectHeader_Param()
'*  機能概要    : 食材中分類セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 食材中分類セレクトボックスのID（例："intChuBunrui"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue         : 初期選択値
'*              : ・(ID名)_FlagNoSelect      : 選択無し表示フラグ(0:表示しない、1:表示する、2:連動の直近の親(大分類)が選択無しの場合選択無しのみ)
'*              : ・(ID名)_NoSelectLabelType : 選択無し項目のラベル区分
'*              : ・(ID名)_ValueType         : 値の持ち方（0:中分類CD、1:大分類CD4桁+中分類CD4桁、その他:エラー）
'*              : ・(ID名)_FlagKeepSelected  : 連動時値保持フラグ(0:保持しない、1:保持する)
'*              : ・(ID名)_IdKigyoSelect     : 連動させる企業セレクトボックスのID(例："lngKigyo"・省略時連動無し)
'*              : ・(ID名)_IdTenpoSelect     : SVRの場合に連動させる店舗セレクトボックスのID(例："intTenpo"・省略時連動無し)
'*              : ・(ID名)_IdDaiBunrui       : 連動させる大分類セレクトボックスのID(例："intDaiBunrui"・省略時連動無し)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 中分類CD
'*              :   Text  : 中分類名称
'*              : ・vintValueType＝1(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI)
'*              :   Value : 大分類CD4桁+中分類CD4桁
'*              :   Text  : 中分類名称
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
Dim xId_IdDaiBunrui
Dim xId_FlagKeepSelected
    xId_InitValue           = xId_SelectBox & "_InitValue"
    xId_FlagNoSelect        = xId_SelectBox & "_FlagNoSelect"
    xId_NoSelectLabelType	= xId_SelectBox & "_NoSelectLabelType"
	xId_ValueType           = xId_SelectBox & "_ValueType"
    xId_IdKigyoSelect       = xId_SelectBox & "_IdKigyoSelect"
    xId_IdTenpoSelect       = xId_SelectBox & "_IdTenpoSelect"
    xId_IdDaiBunrui         = xId_SelectBox & "_IdDaiBunrui"
    xId_FlagKeepSelected    = xId_SelectBox & "_FlagKeepSelected"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_ValueType
Dim xAg_IdKigyoSelect
Dim xAg_IdTenpoSelect
Dim xAg_IdDaiBunrui
Dim xAg_FlagKeepSelected
Dim xAg_SetValue            '設定値
Dim xAg_IsValueUnique       'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag            '初期表示フラグ
Dim xAg_DisabledFlag        '不活性フラグ
Dim xAg_LoadFlag            'ロード中フラグ
    xAg_InitValue           = "ag_" & xId_SelectBox & "_InitValue"
    xAg_FlagNoSelect        = "ag_" & xId_SelectBox & "_FlagNoSelect"
    xAg_NoSelectLabelType	= "ag_" & xId_SelectBox & "_NoSelectLabelType"
	xAg_ValueType           = "ag_" & xId_SelectBox & "_ValueType"
    xAg_IdKigyoSelect       = "ag_" & xId_SelectBox & "_IdKigyoSelect"
    xAg_IdTenpoSelect       = "ag_" & xId_SelectBox & "_IdTenpoSelect"
    xAg_IdDaiBunrui         = "ag_" & xId_SelectBox & "_IdDaiBunrui"
    xAg_IsValueUnique       = "ag_" & xId_SelectBox & "_IsValueUnique"
    xAg_FlagKeepSelected    = "ag_" & xId_SelectBox & "_FlagKeepSelected"
    xAg_SetValue            = "ag_" & xId_SelectBox & "_SetValue"
    xAg_InitFlag            = "ag_" & xId_SelectBox & "_InitFlag"
    xAg_DisabledFlag        = "ag_" & xId_SelectBox & "_DisabledFlag"
    xAg_LoadFlag            = "ag_" & xId_SelectBox & "_LoadFlag"
    
    Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue          %> = "0";
var <% = xAg_FlagNoSelect       %> = "1";
var <% = xAg_NoSelectLabelType	%> = "<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>";
var <% = xAg_ValueType          %> = "<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdKigyoSelect      %> = "";
var <% = xAg_IdTenpoSelect      %> = "";
var <% = xAg_IdDaiBunrui        %> = "";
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
        if ($("#<% = xId_InitValue          %>").size() != 0) {<% = xAg_InitValue           %> = $("#<% = xId_InitValue         %>").val();}
        if ($("#<% = xId_FlagNoSelect       %>").size() != 0) {<% = xAg_FlagNoSelect        %> = $("#<% = xId_FlagNoSelect      %>").val();}
        if ($("#<% = xId_NoSelectLabelType	%>").size() != 0) {<% = xAg_NoSelectLabelType	%> = $("#<% = xId_NoSelectLabelType	%>").val();}
        if ($("#<% = xId_ValueType          %>").size() != 0) {<% = xAg_ValueType           %> = $("#<% = xId_ValueType         %>").val();}
        if ($("#<% = xId_IdKigyoSelect      %>").size() != 0) {<% = xAg_IdKigyoSelect       %> = $("#<% = xId_IdKigyoSelect     %>").val();}
        if ($("#<% = xId_IdTenpoSelect      %>").size() != 0) {<% = xAg_IdTenpoSelect       %> = $("#<% = xId_IdTenpoSelect     %>").val();}
        if ($("#<% = xId_IdDaiBunrui        %>").size() != 0) {<% = xAg_IdDaiBunrui         %> = $("#<% = xId_IdDaiBunrui       %>").val();}
        if ($("#<% = xId_FlagKeepSelected   %>").size() != 0) {<% = xAg_FlagKeepSelected    %> = $("#<% = xId_FlagKeepSelected  %>").val();}
        switch (<% = xAg_ValueType %>) {
        case "<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE %>":
            <% = xAg_IsValueUnique %> = false;
            break;
        case "<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>":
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
            if (agSelect_Common_Mode == "<% = G_CON_FC_MODE_SVR %>") {
                if (!(<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>))) {
                    <% = xAg_FlagNoSelect %> = "1";
                }
            } else {
                if (!(<% = xAg_IdDaiBunrui %> != "" && cfIsSingleSelectBox(<% = xAg_IdDaiBunrui %>))) {
                    <% = xAg_FlagNoSelect %> = "1";
                }
            }
        }
        
        <%
        ' 親セレクトボックスとの連動を設定
        ' ・大分類選択(シングルセレクト)が存在する場合 ⇒ 大分類選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・SVRの場合に店舗選択(シングルセレクト)が存在する場合 ⇒ 店舗選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・企業選択(シングルセレクト)が存在する場合   ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・親セレクトが存在しない場合                 ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
        %>
        if (<% = xAg_IdDaiBunrui %> != "" && cfIsSingleSelectBox(<% = xAg_IdDaiBunrui %>)) {
            $("#" + <% = xAg_IdDaiBunrui %>).change(function(){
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
        } else if (agSelect_Common_Mode == "<% = G_CON_FC_MODE_SVR %>" && <% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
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
<%
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 15.2.2   大分類のValueType＝1を加味 by 吉村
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
    
    <%' 選択企業CD取得（企業選択(単一選択フォームアイテム)が存在する場合） %>
    var xSelKigyoCd = "0";
    if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleFormItem(<% = xAg_IdKigyoSelect %>)) {
        xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
    }
    <%' 選択店舗の値取得（SVRの場合で、店舗選択(シングルセレクト)が存在する場合） %>
    var xSelTenpo = "0";
    if (agSelect_Common_Mode == "<% = G_CON_FC_MODE_SVR %>" && <% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
        xSelTenpo = $("#" + <% = xAg_IdTenpoSelect %>).val();
    }
    
    <%' 選択大分類CD取得（大分類選択(単一選択フォームアイテム)が存在する場合） %>
    var xSelDaiBunrui = "0";
    if (<% = xAg_IdDaiBunrui %> != "" && cfIsSingleFormItem(<% = xAg_IdDaiBunrui %>)) {
        xSelDaiBunrui = $("#" + <% = xAg_IdDaiBunrui %>).val();
        if (cfIsSingleSelectBox(<% = xAg_IdDaiBunrui %>)) {
            switch ($("#<% = xAg_IdDaiBunrui %>_ValueType").val()) {
            case "<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>":
                break;
            case "<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_BUNRUI %>":
                xSelDaiBunrui = xSelDaiBunrui.substr(8, 4) - 0;
                break;
            }
        }
    }
    
    <%' Ajax処理実施 %>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#<% = xId_SelectBox %>").load
        (  "../../common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_ajax.asp"
          , { strSelectId               : "<% = xId_SelectBox %>"
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , lngSelKigyoCd             : xSelKigyoCd
            , strSelTenpo               : xSelTenpo
            , strDaiBunrui              : xSelDaiBunrui
            , intFlgNoSelect            : <% = xAg_FlagNoSelect %>
            , intNoSelectLabelType		: <% = xAg_NoSelectLabelType %>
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
