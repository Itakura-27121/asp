<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../sql/bumonSQL.asp"-->
<%
'************************************************************************
'*  ファイル名  : bumonMeisai.asp
'*  機能概要    : 部門検索レイヤの明細部HTMLを返却する(ajax用)
'*  備考        : 
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************
    Dim apRequestDataMap    'パラメータリスト取得用
    
    agstrLogName   = "searchLayer"
    agblnDebugMode = False
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Set apRequestDataMap = New RequestDataMap
        Call csAjaxMain()
        Set apRequestDataMap = Nothing
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        Err.Raise 9999, , "DBConnect Error"
    End If
    
'************************************************************************
'*  関数名      : Sub csAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************
Sub csAjaxMain()
    '・引継パラメータ
    Dim xlngFcMode              'FCMode(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrBaseDate            '基点日
    Dim xlngKigyoCode           '選択企業CD(選択無し時0)
    Dim xstrTenpoIndex          '選択店舗表示順(カンマ区切り)
    Dim xblnDistinct            'コード・名称による重複排除するか否か
    Dim xstrBumonBaseDate       '部門基点日
    Dim xlngPageLimit           '表示件数
    Dim xlngPageHoukou          '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
    Dim xlngRcdNumber           '検索開始レコード位置
    Dim xstrCodeFrom            '検索条件 - コード(From)
    Dim xstrCodeTo              '検索条件 - コード(To)
    Dim xstrName                '検索条件 - 名称
    '・その他の変数
    Dim xSql
    Dim xParameterList
    Dim vDBResult
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xlngFcMode              = apRequestDataMap.GetLng("lngFcMode", G_CON_FC_MODE_NORMAL)
    xlngTenpoKubun          = apRequestDataMap.GetLng("lngTenpoKubun", G_CON_TENPO_KBN_ALL)
    xstrBaseDate            = apRequestDataMap.GetStr("strBaseDate")
    xlngKigyoCode           = apRequestDataMap.GetLng("lngKigyoCode", 0)
    xstrTenpoIndex          = apRequestDataMap.GetStr("strTenpoIndex")
    xblnDistinct            = apRequestDataMap.GetBool("blnDistinct")
    xstrBumonBaseDate       = apRequestDataMap.GetStr("strBumonBaseDate")
    xlngPageLimit           = apRequestDataMap.GetLng("lngPageLimit", 10)
    xstrCodeFrom            = apRequestDataMap.GetStr("strCodeFrom")
    xstrCodeTo              = apRequestDataMap.GetStr("strCodeTo")
    xstrName                = apRequestDataMap.GetStr("strName")
    xlngPageHoukou          = apRequestDataMap.GetLng("lngPageHoukou", 0)
    xlngRcdNumber           = apRequestDataMap.GetLng("lngRcdNumber", 0)
    If xstrTenpoIndex = "" Then
        xstrTenpoIndex = "0"
    End If
    If xstrBumonBaseDate = "" Then
        xstrBumonBaseDate = xstrBaseDate
    End If
    If xstrCodeFrom = "" Then
        xstrCodeFrom = "0"
    End If
    If xstrCodeTo = "" Then
        xstrCodeTo = "9999"
    End If
    
    '--------------------------------------------------------
    ' リスト取得
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    xSql = cfGetListQuery_for_bumon(xlngFcMode, xlngTenpoKubun, xstrBaseDate, xlngKigyoCode, xstrTenpoIndex, xblnDistinct, xstrBumonBaseDate, xstrCodeFrom, xstrCodeTo, xstrName, xParameterList)
    
    'SQL実行
    Set vDBResult = cfSelectPageData(xSql, xParameterList, "csAjaxMain(bumon.asp)", xlngPageHoukou, xlngPageLimit, xlngRcdNumber)
    Set xParameterList = Nothing
    
    '--------------------------------------------------------
    ' HTML作成
    '--------------------------------------------------------
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    
    Select Case vDBResult.Code
    Case SQL_SUCCESS
        '明細HTMLを出力
        Call csCreateHtml_Meisai(vDBResult, xlngPageLimit, xblnDistinct)
    Case SQL_DATA_NONE
        '検索データはありませんでした。
        Call csCreateHtml_Message(MSG_INF007)
    Case SQL_DATA_DEL
        'ユーザによりデータが削除されています。<br>検索をやり直してください。
        Call csCreateHtml_Message(MSG_ERR002)
    Case Else
        '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
        Call csCreateHtml_Message(MSG_ERR001)
    End Select
End Sub


'************************************************************************
'*  関数名      : Sub csCreateHtml_Meisai()
'*  機能概要    : 明細HTML作成処理
'*  引数        : ByVal vDBResult     : 検索結果DBResultオブジェクト
'*              : ByVal vlngPageLimit : 表示件数
'*              : ByVal vblnDistinct  : コード・名称による重複排除するか否か
'*  備考        : 
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************
Sub csCreateHtml_Meisai(ByVal vDBResult, ByVal vlngPageLimit, ByVal vblnDistinct)
    Dim xCurrentSelected
    Dim xCurrentPage
    Dim xMaxPage
    Dim xIdx
    Dim xPkey
    Dim xCode
    Dim xName
    Dim xCodeName
    Dim xValue
    Dim xText
    xCurrentSelected = "," & apRequestDataMap.GetStr("currentSelected") & ","
    xCurrentPage = vDBResult.RecordNumber / vlngPageLimit + 1
    xMaxPage = (vDBResult.RecordCnt + vlngPageLimit - 1) \ vlngPageLimit
%>
<form id="searchBumonMeisaiForm" onsubmit="return false;">
    <table class="tbl_pagenator" id="tblSearchBumonLayerMeisai_pagenator" style="width: 100%; margin: 5px 0px;">
    <tbody>
    <tr>
        <td class="cell_prev cell_center" style="width: 50%">
            <% If vDBResult.EnablePrevButton() Then %>
            <img name="prev" src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button">
            <% End If %>
        </td>
        <td class="cell_next cell_center" style="width: 50%">
            <% If vDBResult.EnableNextButton() Then %>
            <img name="next" src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button">
            <% End If %>
        </td>
    </tr>
    </tbody>
    </table>

    <% If Request("multiple") = "1" Then %>
    <table style="width: 100%; margin: 5px 0px;">
    <tr>
        <td style="text-align: left">
            <img name="checkbox_on" src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>" class="img_button img_meisai_checkbox">
            <img name="checkbox_off" src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" class="img_button img_meisai_checkbox">
        </td>
    </tr>
    </table>
    <% End If %>


    <table class="tbl_border" style="width: 100%">
    <tbody>
    <tr>
        <td class="common_search_cell_header cell_center" colspan="<% = cfIIf(Request("multiple") = "1", 3, 2) %>">
            件数：<strong><% cwStr(vDBResult.RecordCnt) %></strong>件（
            <select name="page" class="sel_page" id="lngSearchBumonLayerMeisai_page">
                <% For xIdx = 1 To xMaxPage %>
                <option value="<% cwStr(xIdx) %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% cwStr(xIdx) %></option>
                <% Next %>
            </select>
            / <% cwStr(xMaxPage) %>ページ
        </td>
    </tr>
    <tr>
        <% If Request("multiple") = "1" Then %>
        <td class="common_search_cell_header" style="width: 20px">
        </td>
        <% End If %>
        <td class="common_search_cell_header" style="width: 60px">
            コード
        </td>
        <td class="common_search_cell_header">
            名称
        </td>
    </tr>
    <%
    For xIdx = 0 To UBound(vDBResult.RecordTbl, 2)
        If vblnDistinct Then
            xCode = vDBResult.RecordTbl(0, xIdx)
            xName = vDBResult.RecordTbl(1, xIdx)
            xCodeName = Right("0000" & vDBResult.RecordTbl(0, xIdx), 4) & vDBResult.RecordTbl(1, xIdx)
        Else
            xPkey = Right("00000000" & vDBResult.RecordTbl(0, xIdx), 8) & Right("0000" & vDBResult.RecordTbl(1, xIdx), 4) & Right("0000" & vDBResult.RecordTbl(2, xIdx), 4)
            xCode = vDBResult.RecordTbl(2, xIdx)
            xName = vDBResult.RecordTbl(3, xIdx)
            xCodeName = Right("0000" & vDBResult.RecordTbl(2, xIdx), 4) & vDBResult.RecordTbl(3, xIdx)
        End If
        
        Select Case Request("valueKey")
        Case "pkey"
            xValue = xPkey
        Case "codename"
            xValue = xCodeName
        Case Else
            xValue = xCode
        End Select
        '現状：Request("textKey") = "name" 固定の為
        xText = xName
    %>
    <tr>
        <% If Request("multiple") = "1" Then %>
        <td class="common_search_cell_field">
            <input type="checkbox" class="checkbox" <% = cfCompareToChecked(InStr(xCurrentSelected, "," & xValue & ",") <> 0, True) %> />
        </td>
        <td class="common_search_cell_field cell_right">
            <span><% cwStr(xCode) %></span>
            <input type="hidden" class="meisaiValue" value="<% cwStr(xValue) %>">
        </td>
        <td class="common_search_cell_field cell_left">
            <span><% cwStr(xText) %></span>
        </td>
        <% Else %>
        <td class="common_search_cell_field cell_right">
            <span class="forLinkText"><% cwStr(xCode) %></span>
            <input type="hidden" class="meisaiValue" value="<% cwStr(xValue) %>">
        </td>
        <td class="common_search_cell_field cell_left">
            <span class="forLinkText"><% cwStr(xText) %></span>
        </td>
        <% End If %>
    </tr>
    <%
    Next
    %>
    </tbody>
    </table>
    
    <%'抽出条件引継用'%>
    <input type="hidden" name="lngFcMode" value="<% cwStr(apRequestDataMap.GetStr("lngFcMode")) %>"/>
    <input type="hidden" name="lngTenpoKubun" value="<% cwStr(apRequestDataMap.GetStr("lngTenpoKubun")) %>"/>
    <input type="hidden" name="strBaseDate" value="<% cwStr(apRequestDataMap.GetStr("strBaseDate")) %>"/>
    <input type="hidden" name="lngKigyoCode" value="<% cwStr(apRequestDataMap.GetStr("lngKigyoCode")) %>"/>
    <input type="hidden" name="strTenpoIndex" value="<% cwStr(apRequestDataMap.GetStr("strTenpoIndex")) %>"/>
    <input type="hidden" name="blnDistinct" value="<% cwStr(apRequestDataMap.GetStr("blnDistinct")) %>"/>
    <input type="hidden" name="strBumonBaseDate" value="<% cwStr(apRequestDataMap.GetStr("strBumonBaseDate")) %>"/>
    <%'指定条件引継用'%>
    <input type="hidden" name="strCodeFrom" value="<% cwStr(apRequestDataMap.GetStr("strCodeFrom")) %>"/>
    <input type="hidden" name="strCodeTo" value="<% cwStr(apRequestDataMap.GetStr("strCodeTo")) %>"/>
    <input type="hidden" name="strName" value="<% cwStr(apRequestDataMap.GetStr("strName")) %>"/>
    <%'セレクトボックス情報'%>
    <input type="hidden" name="selector" value="<% cwStr(apRequestDataMap.GetStr("selector")) %>"/>
    <input type="hidden" name="valueKey" value="<% cwStr(apRequestDataMap.GetStr("valueKey")) %>"/>
    <input type="hidden" name="textKey" value="<% cwStr(apRequestDataMap.GetStr("textKey")) %>"/>
    <input type="hidden" name="layerLevel" value="<% cwStr(apRequestDataMap.GetStr("layerLevel")) %>"/>
    <input type="hidden" name="multiple" value="<% cwStr(apRequestDataMap.GetStr("multiple")) %>"/>
    <%'ページネーション用情報'%>
    <input type="hidden" name="lngPageLimit" value="<% cwStr(vlngPageLimit) %>"/>
    <input type="hidden" name="lngRcdNumber" value="<% cwStr(vDBResult.RecordNumber) %>"/>
    <input type="hidden" name="lngMaxPage" value="<% cwStr(xMaxPage) %>"/>
</form>
<%
End Sub


'************************************************************************
'*  関数名      : Sub csCreateHtml_Message()
'*  機能概要    : メッセージ表示HTML作成処理
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************
Sub csCreateHtml_Message(ByVal vMessage)
%>
<table align="center" width="100%">
<tr>
    <td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub
%>
