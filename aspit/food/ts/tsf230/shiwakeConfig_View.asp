<!-- shiwakeConfig_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : shiwakeConfig_View.asp
'*  機能概要    : 会計連携ダウンロード：売上・小口現金仕訳設定画面＆JavaScript
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************

Sub asCreateShiwakeConfigHtml()
'************************************************************************
'*  関数名      : Sub asCreatePatternHtml
'*  機能概要    : 売上・小口現金仕訳設定の処理画面作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = TS_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_PATH %>">
<title><% = apstrTitle %></title>
</head>
<body>

<div class="divHeader">
    <%'コマンド画面%>
    <div class="divCommand">
    <!--#INCLUDE FILE="../tsf230/command.asp"-->
    </div>
    <%'タイトル画面%>
    <div class="divTitle">
    <!--#INCLUDE FILE="../tsf230/title.asp"-->
    </div>
</div>

<div class="divMain">
<%  Call asCreateShiwakeConfigHtml_Kensaku()%>
</div>
<div id="divMeisai" style="display:none"></div>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>


<%'【POPUP】検索画面%>
<%  '--- 店舗 %>
<% Call csCreateTenpoSearchHtml()%>
<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="idSearch_Tenpo_LayerTop" value="50">
<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="idSearch_Tenpo_LayerLeft" value="50">
<%'共通使用div読込み用%>
<% Call csCommonDivHtml()%>

</body>
<%  Call asCreateJavascriptHtml_Common() %>
<%  Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie() %>
<script type="text/javascript" language="JavaScript">
<!--
    history.forward();

<%
    Call asCreateShiwakeConfigJavascriptHtml()
%>
//-->
</script>
<% 
    Call csIncludeTenpoSelectHeader()
    Call csIncludeTenpoSearchHeader()
%>
</html>
<%
End Sub


Sub asCreateShiwakeConfigHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateShiwakeConfigHtml_Kensaku
'*  機能概要    : 売上・小口現金仕訳設定の処理画面の検索条件部作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
    Dim xIdx
%>
<form name="frmKensaku" id="frmKensaku" action="default.asp" target="_self"  onSubmit="return false;" method="POST">
<div id="divKensaku" style="height:auto; width:650px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td width="120px" class="cell_header">
            表示件数
        </td>
        <td width="*" class="cell_field">
            <select id="intDisplayCount" class="selNum3">
                <option value="5">5</option>
                <option value="10">10</option>
                <option value="15">15</option>
                <option value="20">20</option>
                <option value="25">25</option>
                <option value="50">50</option>
                <option value="100">100</option>
            </select>
            件
        </td>
    </tr>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpener">
            店舗
            <img src="<%cwStr(G_CON_IMG_ICON_SEARCH_ICON_TS)%>" id="imgTenpoSearch" class="img_button" style="vertical-align: middle;">
        </td>
        <td class="cell_field">
            <select id="idTenpoSelector" name="selTenpoList" class="sel_100per"  multiple size="5"></select>
            <input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="0">
            <input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            設定
        </td>
        <td class="cell_field">
            <label for="rdoExistsFilter_<% cwStr(P_CON_FILTER_EXISTS) %>">
                <input type="radio" name="rdoExistsFilter" id="rdoExistsFilter_<% cwStr(P_CON_FILTER_EXISTS) %>"
                 value="<% cwStr(P_CON_FILTER_EXISTS) %>" />設定済
            </label>
            <label for="rdoExistsFilter_<% cwStr(P_CON_FILTER_NOT_EXISTS) %>">
                <input type="radio" name="rdoExistsFilter" id="rdoExistsFilter_<% cwStr(P_CON_FILTER_NOT_EXISTS) %>"
                 value="<% cwStr(P_CON_FILTER_NOT_EXISTS) %>" />未設定
            </label>
            <label for="rdoExistsFilter_<% cwStr(P_CON_FILTER_ALL) %>">
                <input type="radio" name="rdoExistsFilter" id="rdoExistsFilter_<% cwStr(P_CON_FILTER_ALL) %>"
                 value="<% cwStr(P_CON_FILTER_ALL) %>" checked />全て
            </label>
        </td>
    </tr>
    </table>
    
    <div id="divRequestArea">
        TODO：検索ボタン
    </div>
</div>
<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
<input type="hidden" id="idSelect_Common_KitenDay"	   name="Select_Common_KitenDay"	 value="<%= apstrDefault_KitenDay%>">
<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintDefault_FcMode%>">
<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Session("wk_ComCd")%>">
<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LogonId")%>">
<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
<input type="hidden" id="idSelect_Common_FormId"	   name="Select_Common_FormId"		 value="idfrmJyoken">
<%
'セッションチェック用hidden項目
Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub


Sub asCreateShiwakeConfigJavascriptHtml()
'************************************************************************
'*  関数名      : Sub asCreateShiwakeConfigJavascriptHtml
'*  機能概要    : 売上・小口現金仕訳設定のJavaScript定義
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
%>

//初期実行
$(function() {
    var intDisplayCount = csLoadCookie("DisplayCount", 10);
    $("#intDisplayCount").val(intDisplayCount);
});

//検索時 ： csSaveCookie("DisplayCount", intDisplayCount);


/**
 * 検索条件入力部の表示切替
 */
function asChangeKensakuDisplay() {
    asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}

/**
 * 検索条件入力部の表示設定
 *
 * @param {boolean} vFlg : true:表示する、false:非表示にする
 */
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    if (vFlg) {
        $("#idSearchLayer").attr("title","検索条件を閉じる")
                           .attr("alt","検索条件を閉じる")
                           .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH%>");
                           
    } else {
        $("#idSearchLayer").attr("title","検索条件を開く")
                           .attr("alt","検索条件を開く")
                           .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH%>");
    }
}
<%
End Sub
%>
