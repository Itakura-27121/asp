<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/hacchu_bunrui_tg/HacchuBunrui_tg_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : HacchuBunrui_tg_Search_ajax.asp
'*  機能概要        : 発注分類検索レイヤーの検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 15.1.30  新規作成 by 吉村
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xintMode                'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd        'ログオン企業CD
    Dim xstrLogonUserId         'ログオンユーザID
    Dim xintTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay            '基点日
    Dim xlngSelKigyoCd          '選択企業CD(選択無し時0)
    Dim xstrSelTenpo            '選択店舗(選択無し時0)
    Dim xstrSelBumon            '選択部門(選択無し時0)
    Dim xstrUseDateFrom         '使用期間(From)
    Dim xstrUseDateTo           '使用期間(To)
    Dim xintFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する 2:連動の親(店舗)が選択無しの場合選択無しのみ)
    Dim xintEnableNotIncluded   '1:"いずれの発注分類にも含まれない食材"(値=888888888)を追加する、0:追加しない
    Dim xintEnableIncludedAny   '1:"いずれかの発注分類に含まれる食材"(値=999999999)を追加する、0:追加しない
    Dim xintDispMaxCnt      '1ページ最大表示件数
    Dim xstrCodeFrom        '検索条件 - コード(From)
    Dim xstrCodeTo          '検索条件 - コード(To)
    Dim xstrName            '検索条件 - 名称
    Dim xintPageHoukou      '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
    Dim xlngRcdNumber       '検索開始レコード位置
    Dim xblnMultipleFlg     'マルチ選択フラグ
    Dim xstrSelectedVal     '選択店舗の表示順番号
    Dim xstrSecond          '二番目のレイヤの場合"Second"
    Dim xblnDebugMode       'デバッグモードフラグ
    '・その他
    Dim objBASP
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xResult
    Dim xSql
    Dim xParameterList
    
    Call asMain()
    
Sub asMain()
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t_Select_Param()) Then
        Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(HacchuBunrui_tg_Search_ajax.asp):" & err.Description, "Error", "selectbox_param")
        Response.End()
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    Set objBASP = Server.CreateObject("BASP21")
    xstrSelectId                = cfRequestToCStr("strSelectId")
    xintMode                    = cfRequestToCInt("intMode", 0)
    xlngLogonKigyoCd            = cfRequestToCLng("lngLogonKigyoCd", 0)
    xstrLogonUserId             = cfRequestToCStr("strLogonUserId")
    xintTenpoKubun              = cfRequestToCInt("intTenpoKubun", 9)
    xstrKitenDay                = cfRequestToCStr("strKitenDay")
    xlngSelKigyoCd              = cfRequestToCLng("lngSelKigyoCd", 0)
    xstrSelTenpo                = cfRequestToCStr("strSelTenpo")
    xstrSelBumon                = cfRequestToCStr("strSelBumon")
    xstrUseDateFrom             = cfRequestToCStr("strUseDateFrom")
    xstrUseDateTo               = cfRequestToCStr("strUseDateTo")
    xintDispMaxCnt              = cfRequestToCInt("intDispMaxCnt", 10)
    xintFlgNoSelect             = cfRequestToCInt("intFlgNoSelect", 0)
    xintEnableNotIncluded       = cfRequestToCInt("intEnableNotIncluded", 0)
    xintEnableIncludedAny       = cfRequestToCInt("intEnableIncludedAny", 0)
    xstrCodeFrom                = cfRequestToCStr("strCodeFrom")
    xstrCodeTo                  = cfRequestToCStr("strCodeTo")
    xstrName                    = cfRequestToCStrWithBASP("strName", objBASP)
    xintPageHoukou              = cfRequestToCInt("intPageHoukou", 0)
    xlngRcdNumber               = cfRequestToCLng("lngRcdNumber", 0)
    xblnMultipleFlg             = (cfRequestToCStr("blnMultipleFlg") = "true")
    xstrSelectedVal             = "," & cfRequestToCStrWithBASP("strSelectedVal", objBASP) & ","
    xstrSecond                  = cfRequestToCStr("strSecond")
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    If xstrUseDateFrom = "" Then
        xstrUseDateFrom = ""
    End If
    If xstrUseDateTo = "" Then
        xstrUseDateTo = "9999/99/99"
    End If
    If xstrCodeFrom = "" Then
        xstrCodeFrom = "0"
    End If
    If xstrCodeTo = "" Then
        xstrCodeTo = "9999"
    End If
    Set objBASP = Nothing
    
    '--------------------------------------------------------
    ' 表示発注分類リスト取得
    '--------------------------------------------------------
    If xintFlgNoSelect = 2 And xstrSelTenpo = "0" Then
        '選択無しのみ
        xResult = SQL_DATA_NONE
        xlngRcdNumber = 0
        xDataListCnt = 0
        Erase xDataListTbl
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(HacchuBunrui_tg_Search_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetHacchuBunrui_tg_ListQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, _
                                                    xlngSelKigyoCd, xstrSelTenpo, xstrSelBumon, xstrUseDateFrom, xstrUseDateTo, _
                                                    xintEnableNotIncluded, xintEnableIncludedAny, xstrCodeFrom, xstrCodeTo, xstrName, xParameterList)
        
        'SQL実行
        xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(HacchuBunrui_tg_Search_ajax.asp)", "selectbox_param", xblnDebugMode)
        Set xParameterList = Nothing
        'DB接続解除
        Call cfCloseDatabase
    End If
    
    '--------------------------------------------------------
    ' HTML作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Select Case xResult
    Case SQL_DATA_NONE
        '検索データはありませんでした。
        Call csHacchuBunrui_tg_Search_CreateMessageHtml(MSG_INF007)
    Case SQL_DATA_DEL
        'ユーザによりデータが削除されています。<br>検索をやり直してください。
        Call csHacchuBunrui_tg_Search_CreateMessageHtml(MSG_ERR002)
    Case SQL_NG
        '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
        Call csHacchuBunrui_tg_Search_CreateMessageHtml(MSG_ERR001)
    Case Else
        '明細HTMLを出力
        Call csHacchuBunrui_tg_Search_CreateMeisaiHtml(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSelectId, xstrSecond)
    End Select
    
End Sub

Sub csHacchuBunrui_tg_Search_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csHacchuBunrui_tg_Search_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 15.1.30  新規作成 by 吉村
'************************************************************************
%>
<table align="center" width="100%">
<tr>
    <td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csHacchuBunrui_tg_Search_CreateMeisaiHtml(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSelectId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csHacchuBunrui_tg_Search_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev 15.1.30  新規作成 by 吉村
'************************************************************************
    Dim xCurrentPage    '現在ページ
    Dim xMaxPage        '総ページ数
    Dim xCode
    Dim xText
    Dim xValue
    Dim xIdx
    xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
    xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
    <td align="center" width="50%">
        <% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteHacchuBunrui_tg_Search<% = vSecond %>(2, <% = vlngRcdNumber %>);">
        <% End If%>
    </td>
    <td align="center" width="50%">
        <% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteHacchuBunrui_tg_Search<% = vSecond %>(1, <% = vlngRcdNumber %>);">
        <% End If %>
    </td>
</tr>
</table>

<% If vblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
    <td align="left">
        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL        %>" class="img_button" onclick="cfChangeAllCheckbox_HacchuBunrui_tg_SearchMultiSelect<% = vSecond %>('<% = vSelectId %>', true);">
        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="cfChangeAllCheckbox_HacchuBunrui_tg_SearchMultiSelect<% = vSecond %>('<% = vSelectId %>', false);">
    </td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idHacchuBunrui_tg_SearchArea<% = vSecond %>_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
    <td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
        件数：<strong><% = vDataListCnt %></strong>件（
        <select onchange="cfExecuteHacchuBunrui_tg_Search<% = vSecond %>(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
            <% For xIdx = 1 To xMaxPage %>
            <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% = xIdx %></option>
            <% Next %>
        </select>
         / <% = xMaxPage %>ページ）
    </td>
</tr>
<tr>
    <% If vblnMultipleFlg Then %>
    <td class="common_search_cell_header" width="5%"></td>
    <td class="common_search_cell_header" width="15%">コード</td>
    <td class="common_search_cell_header" width="*">名称</td>
    <% Else %>
    <td class="common_search_cell_header" width="20%">コード</td>
    <td class="common_search_cell_header" width="*">名称</td>
    <% End If %>
</tr>
<%
For xIdx = 0 To UBound(vDataListTbl, 2)
    xCode  = vDataListTbl(0, xIdx)
    xText  = vDataListTbl(1, xIdx)
    xValue = vDataListTbl(2, xIdx)
    Select Case CStr(xCode)
    Case "888888888", "999999999"
        xCode = "----"
    End Select
%>
<tr>
    <% If vblnMultipleFlg Then %>
    <td class="common_search_cell_field">
        <input type="checkbox" id="idCheck_<% = vSelectId & "_" & xCode %>" class="chk_<% = vSelectId %>" value="<% cwStr(xValue) %>"
         onclick="cfOnChangeCheckBox_HacchuBunrui_tg_SearchMultiSelect<% = vSecond %>('<% = vSelectId %>', this.checked, this.value);"
         <% = cfCompareToChecked(InStr(xstrSelectedVal, "," & xValue & ",") <> 0, True) %> />
    </td>
    <td class="common_search_cell_field cell_right">
        <% cwStr(xCode) %>
    </td>
    <td class="common_search_cell_field cell_left">
        <% cwStr(xText) %>
    </td>
    <% Else %>
    <td class="common_search_cell_field cell_right">
        <span class="forLinkText" onclick="cfOnClickLink_HacchuBunrui_tg_Search<% = vSecond %>('<% = vSelectId %>', '<% cwStr(xValue) %>');">
            <% cwStr(xCode) %>
        </span>
    </td>
    <td class="common_search_cell_field cell_left">
        <span class="forLinkText" onclick="cfOnClickLink_HacchuBunrui_tg_Search<% = vSecond %>('<% = vSelectId %>', '<% cwStr(xValue) %>');">
            <% cwStr(xText) %>
        </span>
    </td>
    <% End If %>
</tr>
<% Next %>
<%
End Sub
%>
