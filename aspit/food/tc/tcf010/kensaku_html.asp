<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（レイアウトの一部修正） by 吉村
'************************************************************************
    Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divWrapKensaku">
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:<% cwStr(cfIIf(cfEqDeviceType(G_CON_DEVICE_TABLET), 660, 620)) %>px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border" style="table-layout: fixed;">
    <% If Not apblnIsTenpo Then %>
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="strTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;">
            <select id="strTenpo" class="sel_100per" size="5" multiple>
            </select>
            <input type="hidden" aspitignore="true" id="strTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="strTenpo_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="strTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="strTenpo_IdKigyoSelect" value="lngKigyo">
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_header" width="120px">
            対象期間
        </td>
        <td class="cell_field">
            <select id="dateRangeDateFrom_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateRangeDateFrom), NULL) %>
            </select>年
            <select id="dateRangeDateFrom_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateRangeDateFrom), NULL) %>
            </select>月
            <select id="dateRangeDateFrom_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateRangeDateFrom), NULL) %>
            </select>日
            <span id="dateRangeDateFrom_W">　</span>
            <img name="imgRangeDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            　から　
            <select id="lngRangeDateDays">
                <% Call csMakeNumberList(1, 14, 2, cfZeroFill(aplngRangeDateDays, 2), NULL) %>
            </select>日間
            [<span id="idRangeDateTo"></span>]
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            ﾒﾆｭｰ表示件数
        </td>
        <td class="cell_field" width="200px">
            <select id="lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    </table>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>
<%'見た目調整'
If cfEqDeviceType(G_CON_DEVICE_TABLET) Then Response.Write "<br><br>"
%>
    
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(aplngFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
</div>
</form>
</div>


<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>


<%
'--------------------------------------------------
' 店舗別日別明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' ﾒﾆｭｰ別生産計画入力表示部
'--------------------------------------------------
%>
<div id="divMenuMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
If Not(apblnIsTenpo) Then
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If

'--------------------------------------------------
' 累計金額/原価表示レイヤ
'--------------------------------------------------
Call asCreateHtml_RuikeiLayer()

'--------------------------------------------------
' 商品分類別表示レイヤ
'--------------------------------------------------
Call asCreateHtml_BunruiBetsuLayer()

End Sub


Sub asCreateHtml_RuikeiLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_RuikeiLayer()
'*  機能概要    : 累計金額/原価表示レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
<div id="divRuikeiLayer" class="PopupWrapper">
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left">累計金額/原価情報</div>
        <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" class="img_button img_right PopupCloser" alt="閉じる" title="閉じる">
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_RuikeiLayer" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_RuikeiLayer" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Ruikei" style="margin-top: 10px;">
        <table width="300px" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header" width="80px">
                累計金額
            </td>
            <td class="cell_field cell_right" nowrap>
                <span id="idRuikei_Kingaku">9,999</span>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="80px">
                累計原価
            </td>
            <td class="cell_field cell_right" nowrap>
                <span id="idRuikei_Genka">9,999</span>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="80px">
                累計原価率
            </td>
            <td class="cell_field cell_right" nowrap>
                <span id="idRuikei_GenkaRate">100%</span>
            </td>
        </tr>
        </table>
    </div>
</div>
<%
End Sub


Sub asCreateHtml_BunruiBetsuLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_BunruiBetsuLayer()
'*  機能概要    : 商品分類別表示レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（レイアウトの一部修正） by 吉村
'************************************************************************
%>
<div id="divBunruiBetsuLayer" class="PopupWrapper">
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left">商品分類別集計</div>
        <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" class="img_button img_right PopupCloser" alt="閉じる" title="閉じる">
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_BunruiBetsu" style="margin-top: 10px;">
    </div>
</div>
<%
End Sub
%>
