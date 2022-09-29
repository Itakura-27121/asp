<%@ Language=VBScript %>
<% Option Explicit %>
<!-- shiwakeConfig_loadLayerCopy.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../tsf230/common_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : shiwakeConfig_loadLayerCopy.asp
'*  機能概要    : 売上・小口現金仕訳設定 設定複写レイヤ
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
<div class="common_search_div_title">
    <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
    <div style="float: left;">売上・小口現金仕訳設定（複写）</div>
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopupAtLevel(2);" />
    <div style="clear:both;"></div>
</div>
<div id="divShiwakeConfig_LayerCopyContainer">
    <div>
        <table class="tbl_shadow tbl_border">
        <tr>
            <td class="cell_header cell_left">複写元</td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                天神店
            </td>
        </tr>
        </table>
    </div>
    <div>
        →
    </div>
    <div>
        <table class="tbl_shadow tbl_border">
        <tr>
            <td class="cell_header cell_left">複写先</td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                <select class="sel_100per">
                    <option value="1234">大名店</option>
                </select>
            </td>
        </tr>
        </table>
    </div>
</div>
<div id="divShiwakeConfig_LayerCopyButton">
    <img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" alt="保存" class="img_button" onclick="onClickShiwakeConfig_CopySave();" />
</div>
<%
End Sub
%>
