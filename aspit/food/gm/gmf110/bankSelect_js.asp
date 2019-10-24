<!-- bankSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : bankSelect_js.asp
'*  機能概要        : 銀行セレクトJavascript処理
'*  備考            : 
'*  更新履歴        : Rev 17.3.2  新規作成　レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
'************************************************************************


Sub asIncludeBankSelectHeader(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub asIncludeBankSelectHeader()
'*  機能概要    : 銀行セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 銀行セレクトボックスのID（例："idBankSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue         : 初期選択値
'*              : ・(ID名)_FlagNoSelect      : 選択無し表示フラグ(0:表示しない 1:表示する)
'*              : ・(ID名)_ValueType         : 値の持ち方（0:銀行CD、その他:エラー）
'*              : セレクトボックスの中身について、以下の通り
'*              :   Value : 銀行CD
'*              :   Text  : 銀行名称
'*  更新履歴    : Rev 17.3.2  新規作成　レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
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
    xId_InitValue           = xId_SelectBox & "_InitValue"
    xId_FlagNoSelect        = xId_SelectBox & "_FlagNoSelect"
	xId_ValueType           = xId_SelectBox & "_ValueType"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_ValueType
Dim xAg_SetValue            '設定値
Dim xAg_IsValueUnique       'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag            '初期表示フラグ
Dim xAg_DisabledFlag        '不活性フラグ
Dim xAg_LoadFlag            'ロード中フラグ
    xAg_InitValue           = "ag_" & xId_SelectBox & "_InitValue"
    xAg_FlagNoSelect        = "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_ValueType           = "ag_" & xId_SelectBox & "_ValueType"
    xAg_SetValue            = "ag_" & xId_SelectBox & "_SetValue"
    xAg_IsValueUnique       = "ag_" & xId_SelectBox & "_IsValueUnique"
    xAg_InitFlag            = "ag_" & xId_SelectBox & "_InitFlag"
    xAg_DisabledFlag        = "ag_" & xId_SelectBox & "_DisabledFlag"
    xAg_LoadFlag            = "ag_" & xId_SelectBox & "_LoadFlag"
    
    Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% cwStr(xAg_InitValue)          %> = "0";
var <% cwStr(xAg_FlagNoSelect)       %> = "1";
var <% cwStr(xAg_ValueType)          %> = "0";
var <% cwStr(xAg_SetValue)           %> = "0";
var <% cwStr(xAg_IsValueUnique)      %> = false;
var <% cwStr(xAg_InitFlag)           %> = true;
var <% cwStr(xAg_DisabledFlag)       %> = false;
var <% cwStr(xAg_LoadFlag)           %> = false;

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 %>
    if ($("#<% cwStr(xId_SelectBox) %>").size() != 0) {
        cfInitialze_Select_Common();
        if ($("#<% cwStr(xId_InitValue)          %>").size() != 0) {<% cwStr(xAg_InitValue)           %> = $("#<% cwStr(xId_InitValue)             %>").val();}
        if ($("#<% cwStr(xId_FlagNoSelect)       %>").size() != 0) {<% cwStr(xAg_FlagNoSelect)        %> = $("#<% cwStr(xId_FlagNoSelect)          %>").val();}
        if ($("#<% cwStr(xId_ValueType)          %>").size() != 0) {<% cwStr(xAg_ValueType)           %> = $("#<% cwStr(xId_ValueType)             %>").val();}
        switch (<% cwStr(xAg_ValueType) %>) {
        case "0":
            <% cwStr(xAg_IsValueUnique) %> = true;
            break;
        default:
            <% If vblnDebugMode Then %>
            alert("デバッグモード警告：<% cwStr(xId_ValueType) %>が不正です＝[" + <% cwStr(xAg_ValueType) %> + "]");
            <% End If %>
            return;
        }
        <% cwStr(xAg_SetValue) %> = <% cwStr(xAg_InitValue) %>;
    }
    
    <%
    ' 銀行セレクトでのキーダウン時処理
    ' ・シングルセレクトで『↑』または『↓』キー押下時、キー押下後の銀行CDが今と異なる場合、変更イベントを発生させる
    %>
    if (cfIsSingleSelectBox("<% cwStr(xId_SelectBox) %>")) {
        $("#<% cwStr(xId_SelectBox) %>").keydown(function(e) {
            var xValue = $("#<% cwStr(xId_SelectBox) %>").val();
            var xSelIndex = $("#<% cwStr(xId_SelectBox) %>")[0].selectedIndex - 0;
            switch (e.keyCode) {
                case 38: <% '『↑』押下時 %>
                    if (xSelIndex != 0) {
                        xValue = $("#<% cwStr(xId_SelectBox) %> option")[xSelIndex - 1].value;
                    }
                    break;
                case 40: <% '『↓』押下時 %>
                    if ((xSelIndex + 1) < $("#<% cwStr(xId_SelectBox) %> option").size()) {
                        xValue = $("#<% cwStr(xId_SelectBox) %> option")[xSelIndex + 1].value;
                    }
                    break;
            }
            if (xValue != $("#<% cwStr(xId_SelectBox) %>").val()) {
                $("#<% cwStr(xId_SelectBox) %>").val(xValue);
                $("#<% cwStr(xId_SelectBox) %>").trigger("change");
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
            <% cwStr(xAg_InitFlag) %> = true;
            <% cwStr(xAg_SetValue) %> = <% cwStr(xAg_InitValue) %>;
            afLoadSelect_<% cwStr(xId_SelectBox) %>();
        });
    }
    <% '初回の内容初期化処理呼出 %>
    afLoadSelect_<% cwStr(xId_SelectBox) %>();
})
<%
'************************************************************************
'*  JS関数名    : afLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.2  新規作成　レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
'************************************************************************
%>
function afLoadSelect_<% cwStr(xId_SelectBox) %>() {
    <%' セレクトボックスではない場合は処理を抜ける %>
    if (!cfIsSelectBox("<% cwStr(xId_SelectBox) %>")) {
        <% If vblnDebugMode Then %>
        alert("デバッグモード警告：'<% cwStr(xId_SelectBox) %>'がセレクトボックスでありません");
        <% End If %>
        return;
    }
    
    <%' ロード中の場合処理を抜ける %>
    if (<% cwStr(xAg_LoadFlag) %>) { return; }
    <% cwStr(xAg_LoadFlag) %> = true;
    
    <%' セレクトボックス無効化 %>
    <% cwStr(xAg_DisabledFlag) %> = $("#<% cwStr(xId_SelectBox) %>").prop("disabled");
    $("#<% cwStr(xId_SelectBox) %>").prop("disabled", true);
    
    <%' Ajax処理実施 %>
    $.ajaxSetup({timeout:<% cwStr(X_CON_AJAX_TIMEOUT) %>, type:"POST"});
    $("#<% cwStr(xId_SelectBox) %>").load
        (  "../gmf110/bankSelect_ajax.asp"
          , { strSelectId               : "<% cwStr(xId_SelectBox) %>"
            , lngFlgNoSelect            : <% cwStr(xAg_FlagNoSelect) %>
   			, lngValueType              : <% cwStr(xAg_ValueType) %>
            , blnDebugMode              : "<% cwStr(vblnDebugMode) %>"
            , intDefaultDBConnection    : "<% cwStr(agintDefaultDBConnection) %>"
            }
          , function(text, status) {afLoadSelect_<% cwStr(xId_SelectBox) %>_CallBack(text, status);}
        );
}
    function afLoadSelect_<% cwStr(xId_SelectBox) %>_CallBack(text, status) {
    <%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う
    Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
    %>
    <%'預金種別、口座番号（必須画像）、口座名（必須画像）の制御　%>
    afSetEtc();
}
//-->
</script>
<%
End Sub
%>
