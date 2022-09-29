<%@ Language=VBScript %>
<% Option Explicit %>
<!-- shiwakeConfig_loadMeisai.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<%
'************************************************************************
'*  ファイル名  : shiwakeConfig_loadMeisai.asp
'*  機能概要    : 売上・小口現金仕訳設定画面の店舗検索明細画面
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
'TODO: 後で考える
    
    '--------------------------------------------------
    ' HTML作成
    '--------------------------------------------------
    Call asCreateHtml()

Sub asCreateHtml()
'************************************************************************
'*  関数名      : Function asCreateHtml()
'*  機能概要    : HTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************

    'HTML作成
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<table id="tblShiwakeConfig_TenpoList" class="tbl_shadow tbl_border">
<thead>
    <tr>
        <td width="60px" class="cell_header cell_center">設定</td>
        <td width="60px" class="cell_header cell_center">店舗CD</td>
        <td width="300px" class="cell_header cell_center">店舗名</td>
    </tr>
</thead>
<tbody>
    <tr>
        <td class="cell_header cell_center">
            有
        </td>
        <td class="cell_header cell_left" colspan="2">
            <span class="forLinkText" style="color: white;" onclick="asLoadConfig(0)">企業基本設定</span>
        </td>
    </tr>
    <tr>
        <td class="cell_field cell_center">
            有
        </td>
        <td class="cell_field cell_right">
            2
        </td>
        <td class="cell_field cell_left">
            <span class="forLinkText" onclick="asLoadConfig(2)">天神店</span>
        </td>
    </tr>
    <tr>
        <td class="cell_field cell_center">
            
        </td>
        <td class="cell_field cell_right">
            3
        </td>
        <td class="cell_field cell_left">
            <span class="forLinkText" onclick="asLoadConfig(3)">大名店</span>
        </td>
    </tr>
    <tr>
        <td class="cell_field cell_center">
            有
        </td>
        <td class="cell_field cell_right">
            4
        </td>
        <td class="cell_field cell_left">
            <span class="forLinkText" onclick="asLoadConfig(4)">大橋店</span>
        </td>
    </tr>
</tbody>
</table>
<%
End Sub
%>
