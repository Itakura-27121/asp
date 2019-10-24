<!-- KigyoSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : KigyoSelect_js.asp
'*  機能概要        : 企業セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 15.2.20  「RequireZaikoControl」オプションの追加 by 吉村
'*                  : Rev 15.3.4   「RequireZaikoControl」オプションを廃止し、
'*                  :              「DataFilterKubun」オプションを追加 by 吉村
'*                  : Rev 16.1.13  パラーメータ追加（選択無し表示ラベル変更） by 鈴木
'*                  : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'************************************************************************

Sub csIncludeKigyoSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeKigyoSelectHeader_Param()
'*  機能概要    : 企業セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 企業セレクトボックスのID（例："idKigyoSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue         : 初期選択値
'*              : ・(ID名)_FlagNoSelect      : 選択無し表示フラグ(0:表示しない 1:表示する)
'*              : ・(ID名)_NoSelectLabelType : 選択無し項目のラベル区分
'*              : ・(ID名)_ValueType         : 値の持ち方（0:企業CD、その他:エラー）
'*              : ・(ID名)_DataFilterKubun   : データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 企業CD
'*              :   Text  : 企業名称
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 16.1.13  パラーメータ追加（選択無し表示ラベル変更） by 鈴木
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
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
Dim xId_DataFilterKubun
    xId_InitValue           = xId_SelectBox & "_InitValue"
    xId_FlagNoSelect        = xId_SelectBox & "_FlagNoSelect"
    xId_NoSelectLabelType	= xId_SelectBox & "_NoSelectLabelType"
	xId_ValueType           = xId_SelectBox & "_ValueType"
    xId_DataFilterKubun     = xId_SelectBox & "_DataFilterKubun"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_ValueType
Dim xAg_DataFilterKubun
Dim xAg_SetValue            '設定値
Dim xAg_IsValueUnique       'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag            '初期表示フラグ
Dim xAg_DisabledFlag        '不活性フラグ
Dim xAg_LoadFlag            'ロード中フラグ
    xAg_InitValue           = "ag_" & xId_SelectBox & "_InitValue"
    xAg_FlagNoSelect        = "ag_" & xId_SelectBox & "_FlagNoSelect"
    xAg_NoSelectLabelType	= "ag_" & xId_SelectBox & "_NoSelectLabelType"
	xAg_ValueType           = "ag_" & xId_SelectBox & "_ValueType"
    xAg_DataFilterKubun     = "ag_" & xId_SelectBox & "_DataFilterKubun"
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
var <% = xAg_FlagNoSelect       %> = "1";
var <% = xAg_NoSelectLabelType	%> = "<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>";
var <% = xAg_ValueType          %> = "<% = G_CON_KIGYO_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_DataFilterKubun    %> = "<% = G_CON_KIGYO_DATA_FILTER_NONE %>";
var <% = xAg_SetValue           %> = "0";
var <% = xAg_IsValueUnique      %> = false;
var <% = xAg_InitFlag           %> = true;
var <% = xAg_DisabledFlag       %> = false;
var <% = xAg_LoadFlag           %> = false;

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 %>
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        cfInitialze_Select_Common();
        if ($("#<% = xId_InitValue          %>").size() != 0) {<% = xAg_InitValue           %> = $("#<% = xId_InitValue             %>").val();}
        if ($("#<% = xId_FlagNoSelect       %>").size() != 0) {<% = xAg_FlagNoSelect        %> = $("#<% = xId_FlagNoSelect          %>").val();}
        if ($("#<% = xId_NoSelectLabelType	%>").size() != 0) {<% = xAg_NoSelectLabelType	%> = $("#<% = xId_NoSelectLabelType	%>").val();}
        if ($("#<% = xId_ValueType          %>").size() != 0) {<% = xAg_ValueType           %> = $("#<% = xId_ValueType             %>").val();}
        if ($("#<% = xId_DataFilterKubun    %>").size() != 0) {<% = xAg_DataFilterKubun     %> = $("#<% = xId_DataFilterKubun       %>").val();}
        switch (<% = xAg_ValueType %>) {
        case "<% = G_CON_KIGYO_SELECT_VALUE_TYPE_CODE %>":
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
    ' 企業セレクトでのキーダウン時処理
    ' ・シングルセレクトで『↑』または『↓』キー押下時、キー押下後の企業CDが今と異なる場合、変更イベントを発生させる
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
    
    <%' Ajax処理実施 %>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#<% = xId_SelectBox %>").load
        (  "../../common_t/selectbox_param/kigyo/KigyoSelect_ajax.asp"
          , { strSelectId               : "<% = xId_SelectBox %>"
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , intFlgNoSelect            : <% = xAg_FlagNoSelect %>
            , intNoSelectLabelType		: <% = xAg_NoSelectLabelType %>
			, intValueType              : <% = xAg_ValueType %>
            , intDataFilterKubun        : <% = xAg_DataFilterKubun %>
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
