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
<!--#INCLUDE FILE="../sql/tenpoSQL.asp"-->
<%
'************************************************************************
'*  ファイル名  : tenpoMeisai.asp
'*  機能概要    : 店舗検索レイヤの明細部HTMLを返却する(ajax用)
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
    Dim xstrChikuPkey           '選択地区主キー(カンマ区切り)
    Dim xstrChikuCode           '選択地区CD(カンマ区切り)
    Dim xstrGyotaiPkey          '選択業態主キー(カンマ区切り)
    Dim xstrGyotaiCode          '選択業態CD(カンマ区切り)
    Dim xstrBunsekiGroup        '分析グループ(選択無し時"0")
    Dim xblnHacchuBunruiDefined '発注分類定義済か否か
    Dim xlngFilterTankaKubun    '絞込用店舗単価適用区分(0:店舗単価適用しない店舗のみ 1:店舗単価適用する店舗のみ 9:全て)
    Dim xlngKigyoDataFilterKubun'企業データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）
    Dim xlngPageLimit           '表示件数
    Dim xlngPageHoukou          '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
    Dim xlngRcdNumber           '検索開始レコード位置
    Dim xstrCodeFrom            '検索条件 - コード(From)
    Dim xstrCodeTo              '検索条件 - コード(To)
    Dim xstrName                '検索条件 - 名称
    '・その他の変数
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xlngFcMode              = apRequestDataMap.GetLng("lngFcMode", G_CON_FC_MODE_NORMAL)
    xlngTenpoKubun          = apRequestDataMap.GetLng("lngTenpoKubun", G_CON_TENPO_KBN_ALL)
    xstrBaseDate            = apRequestDataMap.GetStr("strBaseDate")
    xlngKigyoCode           = apRequestDataMap.GetLng("lngKigyoCode", 0)
    xstrChikuPkey           = apRequestDataMap.GetStr("strChikuPkey")
    xstrChikuCode           = apRequestDataMap.GetStr("strChikuCode")
    xstrGyotaiPkey          = apRequestDataMap.GetStr("strGyotaiPkey")
    xstrGyotaiCode          = apRequestDataMap.GetStr("strGyotaiCode")
    xstrBunsekiGroup        = "0"
    xblnHacchuBunruiDefined = apRequestDataMap.GetBool("blnHacchuBunruiDefined")
    xlngFilterTankaKubun    = apRequestDataMap.GetLng("lngFilterTankaKubun", 9)
    xlngKigyoDataFilterKubun= apRequestDataMap.GetLng("lngKigyoDataFilterKubun", G_CON_KIGYO_DATA_FILTER_NONE)
    xlngPageLimit           = apRequestDataMap.GetLng("lngPageLimit", 10)
    xstrCodeFrom            = apRequestDataMap.GetStr("strCodeFrom")
    xstrCodeTo              = apRequestDataMap.GetStr("strCodeTo")
    xstrName                = apRequestDataMap.GetStr("strName")
    xlngPageHoukou          = apRequestDataMap.GetLng("lngPageHoukou", 0)
    xlngRcdNumber           = apRequestDataMap.GetLng("lngRcdNumber", 0)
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
    xSql = cfGetListQuery_for_tenpo(xlngFcMode, xlngTenpoKubun, xstrBaseDate, xlngKigyoCode, xstrChikuPkey, xstrChikuCode, xstrGyotaiPkey, xstrGyotaiCode, xstrBunsekiGroup, _
                                    xblnHacchuBunruiDefined, xlngFilterTankaKubun, xlngKigyoDataFilterKubun, xstrCodeFrom, xstrCodeTo, xstrName, xParameterList)
    
    'SQL実行
    Set xDBResult = cfSelectPageData(xSql, xParameterList, "csAjaxMain(tenpo.asp)", xlngPageHoukou, xlngPageLimit, xlngRcdNumber)
    Set xParameterList = Nothing
    
    '--------------------------------------------------------
    ' HTML作成
    '--------------------------------------------------------
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '明細HTMLを出力
        Call csCreateHtml_Meisai(xDBResult, xlngPageLimit)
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
'*  備考        : 
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************
Sub csCreateHtml_Meisai(ByVal vDBResult, ByVal vlngPageLimit)
    Dim xCurrentSelected
    Dim xCurrentPage
    Dim xMaxPage
    Dim xIdx
    Dim xPkey
    Dim xCode
    Dim xIndex
    Dim xName
    Dim xValue
    Dim xText
    xCurrentSelected = "," & apRequestDataMap.GetStr("currentSelected") & ","
    xCurrentPage = vDBResult.RecordNumber / vlngPageLimit + 1
    xMaxPage = (vDBResult.RecordCnt + vlngPageLimit - 1) \ vlngPageLimit
%>
<form id="searchTenpoMeisaiForm" onsubmit="return false;">
    <table class="tbl_pagenator" id="tblSearchTenpoLayerMeisai_pagenator" style="width: 100%; margin: 5px 0px;">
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
            <select name="page" class="sel_page" id="lngSearchTenpoLayerMeisai_page">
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
        xPkey = Right("00000000" & vDBResult.RecordTbl(0, xIdx), 8) & Right("0000" & vDBResult.RecordTbl(1, xIdx), 4)
        xCode = vDBResult.RecordTbl(1, xIdx)
        xName = vDBResult.RecordTbl(2, xIdx)
        xIndex = vDBResult.RecordTbl(3, xIdx)
        
        '現状：Request("valueKey") = "index" 固定の為
        xValue = xIndex
        '現状：Request("textKey") = "name" 固定の為
        xText = xName
    %>
    <tr>
        <% If Request("multiple") = "1" Then %>
        <td class="common_search_cell_field">
            <input type="checkbox" class="checkbox" value="1" <% = cfCompareToChecked(InStr(xCurrentSelected, "," & xValue & ",") <> 0, True) %> />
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
    <input type="hidden" name="strChikuPkey" value="<% cwStr(apRequestDataMap.GetStr("strChikuPkey")) %>"/>
    <input type="hidden" name="strChikuCode" value="<% cwStr(apRequestDataMap.GetStr("strChikuCode")) %>"/>
    <input type="hidden" name="strGyotaiPkey" value="<% cwStr(apRequestDataMap.GetStr("strGyotaiPkey")) %>"/>
    <input type="hidden" name="strGyotaiCode" value="<% cwStr(apRequestDataMap.GetStr("strGyotaiCode")) %>"/>
    <input type="hidden" name="blnHacchuBunruiDefined" value="<% cwStr(apRequestDataMap.GetStr("blnHacchuBunruiDefined")) %>"/>
    <input type="hidden" name="lngFilterTankaKubun" value="<% cwStr(apRequestDataMap.GetStr("lngFilterTankaKubun")) %>"/>
    <input type="hidden" name="lngKigyoDataFilterKubun" value="<% cwStr(apRequestDataMap.GetStr("lngKigyoDataFilterKubun")) %>"/>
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
