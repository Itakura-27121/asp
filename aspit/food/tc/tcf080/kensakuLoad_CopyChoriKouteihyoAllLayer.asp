<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf080/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_CopyChoriKouteihyoAllLayer.asp
'*  機能概要    : 調理工程表一括複写レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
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
    Set apRequestDataMap = New RequestDataMap
    agstrLogName        = apRequestDataMap.GetStr("strLogName")
    aplngDisplayCount   = P_CON_MAX_COUNT_DEFAULT
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("調理工程表一括複写レイヤ")
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_Layer()
    Else
        Call asCreateHtml_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    



    
End Sub



Sub asCreateHtml_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Layer()
'*  機能概要    : レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xIdx
%>
<form id="frmCopyChoriKouteihyoAllLayer_Kensaku">
    <table width="620px" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cell_center" colspan="2">
            ■複写元情報
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            複写元対象
        </td>
        <td class="cell_field">
            <label for="idCopyChoriKouteihyoAllLayer_lngTargetKubun_<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>">
                <input type="radio" name="idCopyChoriKouteihyoAllLayer_lngTargetKubun"
                 id="idCopyChoriKouteihyoAllLayer_lngTargetKubun_<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>"
                 value="<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>"
                 checked
                 />業態
            </label>
            <label for="idCopyChoriKouteihyoAllLayer_lngTargetKubun_<% cwStr(P_CON_CHOURI_KBN_TENPO) %>">
                <input type="radio" name="idCopyChoriKouteihyoAllLayer_lngTargetKubun"
                 id="idCopyChoriKouteihyoAllLayer_lngTargetKubun_<% cwStr(P_CON_CHOURI_KBN_TENPO) %>"
                 value="<% cwStr(P_CON_CHOURI_KBN_TENPO) %>"
                 />店舗
            </label>
        </td>
    </tr>
    <tr id="idCopyChoriKouteihyoAllLayer_GyotaiSearch">
        <td class="cell_header_search GyotaiSearchAreaOpenerSecond">
            複写元業態
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TC) %>" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="idCopyChoriKouteihyoAllLayer_lngGyotai" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field">
            <select id="idCopyChoriKouteihyoAllLayer_lngGyotai" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_lngGyotai_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_lngGyotai_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_lngGyotai_ValueType"     value="<% cwStr(G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE) %>">
        </td>
    </tr>
    <tr id="idCopyChoriKouteihyoAllLayer_TenpoSearch" class="nodisp">
        <td class="cell_header_search TenpoSearchAreaOpenerSecond">
            複写元店舗
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TC) %>" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="idCopyChoriKouteihyoAllLayer_lngTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field">
            <select id="idCopyChoriKouteihyoAllLayer_lngTenpo" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_lngTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_lngTenpo_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_lngTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_center" colspan="2">
            ■複写先検索条件
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            表示件数
        </td>
        <td class="cell_field">
            <select id="idCopyChoriKouteihyoAllLayer_lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrLayerMaxCount) %>
                <option value="<% cwStr(aparrLayerMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrLayerMaxCount(xIdx))) %>><% cwStr(aparrLayerMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    <tr>
        <td class="cell_header2" colspan="2">
            <label for="idCopyChoriKouteihyoAllLayer_blnGyotaiMenu">
                <input type="checkbox"  id="idCopyChoriKouteihyoAllLayer_blnGyotaiMenu" value="1" checked />業態メニュー
            </label>
        </td>
    </tr>
    <tr>
        <td id="idCopyChoriKouteihyoAllLayer_GyotaiMenuGyotaiSearchArea" class="cell_header_search GyotaiSearchAreaOpenerSecond">
            業態名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TC) %>" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="idCopyChoriKouteihyoAllLayer_arrGyotaiMenuGyotai" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field">
            <select id="idCopyChoriKouteihyoAllLayer_arrGyotaiMenuGyotai" class="sel_100per" size="4" multiple>
            </select>
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_arrGyotaiMenuGyotai_InitValue"         value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_arrGyotaiMenuGyotai_FlagNoSelect"      value="1">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_arrGyotaiMenuGyotai_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI) %>">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_arrGyotaiMenuGyotai_ValueType"         value="<% cwStr(G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE) %>">
        </td>
    </tr>
    <tr>
        <td class="cell_header2" colspan="2">
            <label for="idCopyChoriKouteihyoAllLayer_blnTenpoMenu">
                <input type="checkbox"  id="idCopyChoriKouteihyoAllLayer_blnTenpoMenu" value="1" />店舗メニュー
            </label>
        </td>
    </tr>
    <tr>
        <td id="idCopyChoriKouteihyoAllLayer_TenpoMenuGyotaiSearchArea" class="cell_header_search">
            業態名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TC) %>" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="idCopyChoriKouteihyoAllLayer_lngTenpoMenuGyotai" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field">
            <select id="idCopyChoriKouteihyoAllLayer_lngTenpoMenuGyotai" class="sel_100per" disabled>
            </select>
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_lngTenpoMenuGyotai_InitValue"    value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_lngTenpoMenuGyotai_FlagNoSelect" value="1">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_lngTenpoMenuGyotai_ValueType"    value="<% cwStr(G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE) %>">
        </td>
    </tr>
    <tr>
        <td id="idCopyChoriKouteihyoAllLayer_TenpoMenuTenpoSearchArea" class="cell_header_search">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TC) %>" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="idCopyChoriKouteihyoAllLayer_arrTenpoMenuTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field">
            <select id="idCopyChoriKouteihyoAllLayer_arrTenpoMenuTenpo" class="sel_100per" size="4" multiple disabled>
            </select>
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_arrTenpoMenuTenpo_InitValue"         value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_arrTenpoMenuTenpo_FlagNoSelect"      value="1">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_arrTenpoMenuTenpo_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_arrTenpoMenuTenpo_ValueType"         value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoAllLayer_arrTenpoMenuTenpo_IdGyotaiSelect"    value="idCopyChoriKouteihyoAllLayer_lngTenpoMenuGyotai">
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            調理工程表作成
        </td>
        <td class="cell_field">
            <label for="idCopyChoriKouteihyoAllLayer_lngExistsType_<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED) %>">
                <input type="radio" name="idCopyChoriKouteihyoAllLayer_lngExistsType"
                 id="idCopyChoriKouteihyoAllLayer_lngExistsType_<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED) %>"
                 value="<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED) %>"
                 />作成済み有り
            </label>
            <label for="idCopyChoriKouteihyoAllLayer_lngExistsType_<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_NOT_CREATED) %>">
                <input type="radio" name="idCopyChoriKouteihyoAllLayer_lngExistsType"
                 id="idCopyChoriKouteihyoAllLayer_lngExistsType_<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_NOT_CREATED) %>"
                 value="<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_NOT_CREATED) %>"
                 />作成済み無し
            </label>
            <label for="idCopyChoriKouteihyoAllLayer_lngExistsType_<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALL) %>">
                <input type="radio" name="idCopyChoriKouteihyoAllLayer_lngExistsType"
                 id="idCopyChoriKouteihyoAllLayer_lngExistsType_<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALL) %>"
                 value="<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALL) %>"
                 checked
                 />全て
            </label>
        </td>
    </tr>
    </table>
</form>
<%'ボタン'%>
<div id="divCopyChoriKouteihyoAllLayer_Buttons" style="width: 620px; margin-top:10px;">
    <%'検索系ボタン部分'%>
    <table width="100%">
    <tr>
        <td>
        </td>
        <td width="90px">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_CLEAR) %>" id="imgCopyChoriKouteihyoAllLayer_Clear" alt="クリア" title="クリア" class="img_right img_button" />
        </td>
        <td width="100px">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH) %>" id="imgCopyChoriKouteihyoAllLayer_Search" alt="検索" title="検索" class="img_right img_button" />
        </td>
    </tr>
    </table>
</div>
<%'明細部%>
<div id="divCopyChoriKouteihyoAllLayer_Meisai">
</div>
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_Result" value="<% cwStr(aplngResultCode) %>" />
<%
    '-----------------------------------------------------------------------------------
    'セレクトボックスの生成JavaScript
    '---------------------------------
    '業態セレクトボックスを使用
    Call csIncludeGyotaiSelectHeader_Param("idCopyChoriKouteihyoAllLayer_lngGyotai", agblnDebugMode)
    Call csIncludeGyotaiSelectHeader_Param("idCopyChoriKouteihyoAllLayer_arrGyotaiMenuGyotai", agblnDebugMode)
    Call csIncludeGyotaiSelectHeader_Param("idCopyChoriKouteihyoAllLayer_lngTenpoMenuGyotai", agblnDebugMode)
    '店舗セレクトボックスを使用
    Call csIncludeTenpoSelectHeader_Param("idCopyChoriKouteihyoAllLayer_lngTenpo", agblnDebugMode)
    Call csIncludeTenpoSelectHeader_Param("idCopyChoriKouteihyoAllLayer_arrTenpoMenuTenpo", agblnDebugMode)
    
End Sub

Sub asCreateHtml_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.7   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidCopyChoriKouteihyoAllLayer_Result" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
