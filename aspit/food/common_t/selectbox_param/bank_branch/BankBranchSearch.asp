<!-- BankBranchSearch.asp -->

<%
'************************************************************************
'*  ファイル名  : BankBranchSearch.asp
'*  機能概要    : 銀行支店検索レイヤ用HTML
'*  備考        : ★★★ 注意事項 ★★★
'*              : ドキュメントモード「Edge」を前提とする
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************

Sub csCreateLayerHtml_BankBranchSearch()
'************************************************************************
'*  関数名      : Sub csCreateLayerHtml_BankBranchSearch
'*  機能概要    : 銀行検索レイヤのHTMLを作成
'*  引数        : 無し
'*  備考        : 呼び出し方はdescription.aspを参照。
'*              : 階層レベル指定型のため、１～３段目として使われる
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
<div id="idPopupLayer_BankBranchSearch" class="PopupWrapperAtLevel common_search_background" style="width:400px; height:auto;">
    
    <%'タイトル部%>
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left">銀行支店検索</div>
        <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" id="idPopupLayer_btnClose_BankBranchSearch" class="img_button img_right" alt="閉じる" title="閉じる">
    </div>
    <div style="margin: 5px 5px 2px 5px; text-align: left;">
        設定を行いたい銀行支店が検索結果に表示されない場合は、<br>
        お手数ですがアスピットへご連絡ください。
    </div>
    
    <%'検索条件入力部%>
    <div style="width:100%; text-align:left;">
        <form id="frmBankBranchSearch" class="clearfix">
            <table style="width:100%; float:left;">
            <colgroup>
                <col width="80px">
                <col width="*">
            </colgroup>
            <tr>
                <td colspan="2" class="common_search_cell_header">銀行支店検索</td>
            </tr>
            <tr>
                <td class="common_search_cell_header">
                    表示件数
                </td>
                <td class="common_search_cell_field">
                    <select id="idPopupLayer_selDispMaxCnt_BankBranchSearch" class="selNum2">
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
                    <input type="text" id="idPopupLayer_txtCodeFrom_BankBranchSearch" maxlength="4" class="txtNum4">
                    ～
                    <input type="text" id="idPopupLayer_txtCodeTo_BankBranchSearch" maxlength="4" class="txtNum4">
                </td>
            </tr>
            <tr>
                <td class="common_search_cell_header">
                    名称
                </td>
                <td class="common_search_cell_field">
                    ＊<input type="text" id="idPopupLayer_txtName_BankBranchSearch" maxlength="50" style="width:200px;">＊
                </td>
            </tr>
            </table>
        </form>
    </div>
    
    <%'コマンドボタン部%>
    <div id="idPopupLayer_divCommand_BankBranchSearch" style="margin: 5px;">
        <table width="100%">
        <tr>
            <td style="width: 50%; text-align: left;">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_CLEAR) %>" class="img_button" id="idPopupLayer_btnClear_BankBranchSearch" alt="クリア" title="クリア" />
            </td>
            <td style="width: 50%; text-align: right;">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH) %>" class="img_button" id="idPopupLayer_btnSearch_BankBranchSearch" alt="検索" title="検索" />
            </td>
        </tr>
        </table>
    </div>
    
    <%'明細部%>
    <div id="idPopupLayer_divMeisai_BankBranchSearch" style="width:100%;"></div>
</div>
<%
End Sub
%>
