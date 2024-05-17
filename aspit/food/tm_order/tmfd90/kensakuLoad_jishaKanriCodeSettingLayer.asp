<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_jishaKanriCodeSettingLayer.asp
'*  機能概要    : 自社管理コード設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap    = New RequestDataMap
    aplngSelectedKigyoCode  = apRequestDataMap.GetStr("lngSelectedKigyoCode")
    apstrWorkCreateDate     = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngDisplayCount       = apRequestDataMap.GetLng("lngEigyoshoSettingDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    agstrLogName            = apRequestDataMap.GetStr("strLogName")

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_JishaKanriCodeSettingSearch()
    Else
        Call asCreateHtml_JishaKanriCodeSettingSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    

Sub asCreateHtml_JishaKanriCodeSettingSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_JishaKanriCodeSettingSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23  No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
Dim xIdx

%>
<form id="frmJishaKanriCodeSettingKensaku" name="frmJishaKanriCodeSettingKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:650px;border:none;">
    <div id="divJishaKanriCodeSearchToggle">
        自社管理コード検索
        <span class="spanPMToggle">
            <img src="<% cwStr(G_CON_IMG_ICON_TREE_CLOSE) %>" class="img_tree_icon group_0 img_button img_nodisp"/>
            <img src="<% cwStr(G_CON_IMG_ICON_TREE_OPEN) %>" class="img_tree_icon group_0 img_button " />
        </span>
    </div>
    <table id="tblJishaKanriCodeSearch" class="tbl_radius tbl_shadow tbl_border group_0">
        <tr>
            <td class="cell_header" style="width:120px">
                表示件数
            </td>
            <td colspan="3" class="cell_field">
                <select id="lngJishaKanriCodeSettingDisplayCount" class="selNum3">
                <% For xIdx = 0 To UBound(aparrJishaKanriCodeSearchMaxCount) %>
                    <option value="<% cwStr(aparrJishaKanriCodeSearchMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrJishaKanriCodeSearchMaxCount(xIdx))) %>><% cwStr(aparrEigyoshoSearchMaxCount(xIdx)) %></option>
                <% Next %>
                </select>
                件
            </td>
        </tr>
	    <tr>
            <td class="cell_header_search TenpoSearchAreaOpenerSecond_Shiiresaki searchArea_jishaKanri" nowrap>
                店舗名
                <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" class="imgSearchGrass"/>
                <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
                <input type="hidden" class="Id_KigyoSelect" value="idKigyoSelector" />
                <input type="hidden" class="LayerTop" value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" style="padding:3px; width:205px;">
                <input type="hidden" id="idKigyoSelector" value="<% = aplngSelectedKigyoCode %>" />
                <select id="idTenpoSelector" name="selTenpo" class="sel_100per"></select>
                <input type="hidden" id="idTenpoSelector_InitValue"         value="<% = 0 %>">
                <input type="hidden" id="idTenpoSelector_FlagNoSelect"      value="1">
                <input type="hidden" id="idTenpoSelector_ValueType"         value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">
                <input type="hidden" id="idTenpoSelector_IdKigyoSelect"     value="idKigyoSelector">
            </td>
            <td class="cell_header_search BumonSearchAreaOpener searchArea_jishaKanri">
                部門名
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS)%>" class="imgSearchGrass">
            </td>
            <td class="cell_field" style="padding:3px; width:205px;">
                <select id="idBumonSelector" name="selBumon" class="sel_100per">
                </select>
                <input type="hidden" id="idBumonSelector_InitValue"         value="<% = 0 %>">
                <input type="hidden" id="idBumonSelector_FlagNoSelect"      value="1">
                <input type="hidden" id="idBumonSelector_NoDataToNoConfig"  value="1">
                <input type="hidden" id="idBumonSelector_ValueType"         value="<% = G_CON_S_BUMON_SELECT_VALUE_TYPE_CODE %>">
                <input type="hidden" id="idBumonSelector_IdKigyoSelect"     value="idKigyoSelector">
                <input type="hidden" id="idBumonSelector_IdTenpoSelect"     value="idTenpoSelector">
            </td>
	    </tr>
        <%'店舗・部門のセレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", agblnDebugMode)
        Call csIncludeBumonSelectHeader_Shiiresaki("idBumonSelector", agblnDebugMode)
        %>

    </table>

    <div id="idPopupLayer_divCommand_JishaKanriCodeSettingSearch" style="margin: 5px;">
        <table style="width:100%">
        <tbody><tr>
            <td style="width: 50%; text-align: left;">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_CLEAR) %>" class="img_button" name="imgClear_JishaKanriCodeSettingSearch" id="idPopupLayer_btnClear_JishaKanriCodeSetting" alt="クリア" title="クリア">
            </td>
            <td style="width: 50%; text-align: right;">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_DOWNLOAD) %>" class="img_button" name="imgJishaKanriCodeDownload_inLayer" id="idJishaKanriCodeDownloadInLayer" alt="ポップアップレイヤ内の自社管理コードダウンロード" title="ポップアップレイヤ内の自社管理コードダウンロード">
            </td>
            <td style="width: 50%; text-align: right;">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH) %>" class="img_button" name="imgJishaKanriCodeSettingSearch" id="Img1" alt="検索" title="検索">
            </td>
        </tr>
        </tbody></table>
    </div>

    <input type="hidden" id="strJishaKanriCodeSettingWorkCreateDate"      value="<% cwStr(apstrWorkCreateDate) %>" />
    <input type="hidden" id="hidJishaKanriCodeSettingSearchLayer"         value="<% cwStr(aplngResultCode) %>" />
    <input type="hidden" id="hidJishaKanriCodeSettingSelectedKigyoCode"   value="<% cwStr(aplngSelectedKigyoCode) %>" />

    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_MstReferType"      value="<% cwStr(aplngMstReferType) %>" />
    <input type="hidden" id="idSelect_Common_LogonShiiresakiCd" value="<% cwStr(aplngLogonShiiresakiCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonEigyoshoCd"   value="<% cwStr(aplngLogonEigyoshoCd) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmJishaKanriCodeSettingKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />

</div>
</form>
<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divJishaKanriCodeSettingMeisai" style="height:auto;">
</div>

<%

End Sub

Sub asCreateHtml_JishaKanriCodeSettingSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_JishaKanriCodeSettingSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidJishaKanriCodeSettingSearchLayer" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
