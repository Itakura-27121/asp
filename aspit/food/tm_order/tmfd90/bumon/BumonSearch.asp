<!-- BumonSearch.asp -->

<%
'************************************************************************
'*  モジュール名 : BumonSearch.asp
'*  機能概要     : 部門検索レイヤー処理
'*  備考         : tmfd90専用機能
'*  更新履歴     : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************

Sub csCreateBumonSearchLayerHtml_Param()
'************************************************************************
'*  関数名      : Sub csCreateBumonSearchLayerHtml_Param
'*  機能概要    : 部門検索画面のHTMLを作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
<div id="idBumonSearchAreaSecond" class="PopupWrapperSecond common_search_background" style="width:400px; height:auto;">
    
    <%'タイトル部%>
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left">部門検索</div>
        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloserSecond" alt="閉じる" title="閉じる">
    </div>
    
    <%'検索条件入力部%>
    <div style="width:100%; text-align:left;">
        <form id="frmBumonSearchSecond" class="clearfix">
            <table style="width:100%; float:left;">
            <colgroup>
                <col style="width:80px;">
                <col width="*">
            </colgroup>
            <tr>
                <td colspan="2" class="common_search_cell_header">部門検索</td>
            </tr>
            <tr>
                <td class="common_search_cell_header">
                    表示件数
                </td>
                <td class="common_search_cell_field">
                    <select id="idBumonSearchSecond_selDispMaxCnt" class="selNum2">
                        <option value="5">5</option>
                        <option value="10" selected>10</option>
                        <option value="15">15</option>
                        <option value="20">20</option>
                        <option value="25">25</option>
                    </select>件
                </td>
            </tr>
            <tr id="idBumonSearchSecond_trTenpoSelect">
                <td class="common_search_cell_header">
                    選択店舗
                </td>
                <td class="common_search_cell_field">
                    <label id="idBumonSearchSecond_lblTenpoSelect" ></label>
                </td>
            </tr>
            <tr>
                <td class="common_search_cell_header">
                    コード
                </td>
                <td class="common_search_cell_field">
                    <input type="text" id="idBumonSearchSecond_txtCodeFrom" maxlength="4" class="txtNum4">
                    ～
                    <input type="text" id="idBumonSearchSecond_txtCodeTo" maxlength="4" class="txtNum4">
                </td>
            </tr>
            <tr>
                <td class="common_search_cell_header">
                    名称
                </td>
                <td class="common_search_cell_field">
                    ＊<input type="text" id="idBumonSearchSecond_txtName" maxlength="30" style="width:200px;">＊
                </td>
            </tr>
            </table>
        </form>
    </div>
    
    <%'明細部%>
    <div id="idBumonSearchAreaSecond_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
    
    <%'コマンドボタン部%>
    <div id="idBumonSearchAreaSecond_CommandWrapper" style="width:100%; height:30px;">
        <table style="width:100%">
        <tr>
            <td style="width:50%; text-align:center">
                <img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idBumonSearchAreaSecond_btnClear" alt="クリア" title="クリア" />
            </td>
            <td style="width:50%; text-align:center">
                <img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idBumonSearchAreaSecond_btnSearch" alt="検索" title="検索" />
            </td>
        </tr>
        </table>
    </div>
</div>
<%
End Sub

%>
