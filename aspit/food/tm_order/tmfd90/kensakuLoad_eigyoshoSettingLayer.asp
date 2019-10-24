<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_eigyoshoSettingLayer.asp
'*  機能概要    : 営業所設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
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
        Call asCreateHtml_EigyoshoSettingSearch()
    Else
        Call asCreateHtml_EigyoshoSettingSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    

Sub asCreateHtml_EigyoshoSettingSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_EigyoshoSettingSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23  No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
Dim xIdx

%>
<form id="frmEigyoshoSettingKensaku" name="frmEigyoshoSettingKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:650px;border:none;">
    <div id="divEigyoshoSearchToggle">
        営業所検索
        <span class="spanPMToggle">
            <img src="<% cwStr(G_CON_IMG_ICON_TREE_CLOSE) %>" class="img_tree_icon group_0 img_button img_nodisp"/>
            <img src="<% cwStr(G_CON_IMG_ICON_TREE_OPEN) %>" class="img_tree_icon group_0 img_button " />
        </span>
    </div>
    <table width="100%" id="tblEigyoshoSearch" class="tbl_radius tbl_shadow tbl_border group_0">
    <tr>
        <td class="cell_header" width="120px">
            表示件数
        </td>
        <td class="cell_field" width="200px">
            <select id="lngEigyoshoSettingDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrEigyoshoSearchMaxCount) %>
                <option value="<% cwStr(aparrEigyoshoSearchMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrEigyoshoSearchMaxCount(xIdx))) %>><% cwStr(aparrEigyoshoSearchMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>

    <tr>
        <td class="cell_header" width="120px">
            <span>
                コード
            </span>
        </td>
        <td class="cell_field" colspan="3">
            <div id="idEigyoshoCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="strEigyoshoCodeFrom" class="txtAlphabet txtNum8" maxlength="3" />
            </div>
            <div id="idKigyoCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="strEigyoshoCodeTo" class="txtAlphabet txtNum8" maxlength="3" />
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            <span>
               名称
            </span>
        </td>
        <td class="cell_field">
            <div id="idKigyoNameText" class="left">
                ＊<input type="text" id="strEigyoshoName" style="width:340px;" maxlength="50" />＊
            </div>
        </td>
    </tr>

    </table>

    <div id="idPopupLayer_divCommand_EigyoshoSettingSearch" style="margin: 5px;">
        <table width="100%">
        <tbody><tr>
            <td style="width: 50%; text-align: left;">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_CLEAR) %>" class="img_button" name="imgClear_EigyoshoSettingSearch" id="idPopupLayer_btnClear_EigyoshoSettingSearch" alt="クリア" title="クリア">
            </td>
            <td style="width: 50%; text-align: right;">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH) %>" class="img_button" name="imgEigyoshoSettingSearch" id="idPopupLayer_btnSearch_EigyoshoSettingSearch" alt="検索" title="検索">
            </td>
        </tr>
        </tbody></table>
    </div>

    <input type="hidden" id="strEigyoshoSettingWorkCreateDate"      value="<% cwStr(apstrWorkCreateDate) %>" />
    <input type="hidden" id="hidEigyoshoSettingSearchLayer"         value="<% cwStr(aplngResultCode) %>" />
    <input type="hidden" id="hidEigyoshoSettingSelectedKigyoCode"   value="<% cwStr(aplngSelectedKigyoCode) %>" />

    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_MstReferType"      value="<% cwStr(aplngMstReferType) %>" />
    <input type="hidden" id="idSelect_Common_LogonShiiresakiCd" value="<% cwStr(aplngLogonShiiresakiCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonEigyoshoCd"   value="<% cwStr(aplngLogonEigyoshoCd) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmEigyoshoSettingKensaku" />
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
<div id="divEigyoshoSettingMeisai" style="height:auto;">
</div>

<%

End Sub

Sub asCreateHtml_EigyoshoSettingSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_EigyoshoSettingSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidEigyoshoSettingSearchLayer" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
