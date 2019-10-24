<!-- HacchuBunruiGyotai_tmfk20_Search.asp -->

<%
'************************************************************************
'*  モジュール名    : HacchuBunruiGyotai_tmfk20_Search.asp
'*  機能概要        : 業態発注分類検索レイヤー共通処理
'*  備考            : 
'*  更新履歴        : Rev 16.2.4  新規作成 by 八太
'************************************************************************

Sub csCreateHacchuBunruiGyotai_tmfk20_SearchLayerHtml_Shiiresaki(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateHacchuBunruiGyotai_tmfk20_SearchLayerHtml_Shiiresaki
'*  機能概要    : 業態発注分類検索画面のHTMLを作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
Dim xSecond
    xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki" class="PopupWrapper<% = xSecond %> common_search_background" style="width:400px; height:auto;">
    
    <%'タイトル部%>
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left">業態発注分類検索</div>
        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
    </div>
    
    <%'検索条件入力部%>
    <div style="width:100%; text-align:left;">
        <form id="frmHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki" class="clearfix">
            <table style="width:100%; float:left;">
            <colgroup>
                <col width="80px">
                <col width="*">
            </colgroup>
            <tr>
                <td colspan="2" class="common_search_cell_header">業態発注分類検索</td>
            </tr>
            <tr>
                <td class="common_search_cell_header">
                    表示件数
                </td>
                <td class="common_search_cell_field">
                    <select id="idHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_selDispMaxCnt" class="selNum2">
                        <option value="5">5</option>
                        <option value="10" selected>10</option>
                        <option value="15">15</option>
                        <option value="20">20</option>
                        <option value="25">25</option>
                    </select>件
                </td>
            </tr>
            <tr>
                <td class="common_search_cell_header">
                    コード
                </td>
                <td class="common_search_cell_field">
                    <input type="text" id="idHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_txtCodeFrom" maxlength="4" class="txtNum4">
                    ～
                    <input type="text" id="idHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_txtCodeTo" maxlength="4" class="txtNum4">
                </td>
            </tr>
            <tr>
                <td class="common_search_cell_header">
                    名称
                </td>
                <td class="common_search_cell_field">
                    ＊<input type="text" id="idHacchuBunruiGyotai_tmfk20_Search<% = xSecond %>_Shiiresaki_txtName" maxlength="20" style="width:200px;">＊
                </td>
            </tr>
            </table>
        </form>
    </div>
    
    <%'明細部%>
    <div id="idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
    
    <%'コマンドボタン部%>
    <div id="idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_CommandWrapper" style="width:100%; height:30px;">
        <table width="100%">
        <tr>
            <td width="50%" align="center">
                <img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnClear" alt="クリア" title="クリア" />
            </td>
            <td width="50%" align="center">
                <img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idHacchuBunruiGyotai_tmfk20_SearchArea<% = xSecond %>_Shiiresaki_btnSearch" alt="検索" title="検索" />
            </td>
        </tr>
        </table>
    </div>
</div>
<%
End Sub
%>
