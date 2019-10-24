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
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : ChuBunruiSearch_ajax.asp
'*  機能概要        : 中分類検索レイヤーの検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 14.12.8   新規作成 by 末永
'*                  : Rev 15.2.9   「(ID名)_FlagNoSelect」＝2の処理を追加 by 吉村
'*                  : Rev 15.4.14  「IdTenpoSelect」オプションを追加 by 吉村
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId        'セレクトボックスのID
    Dim xintMode            'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd    'ログオン企業CD
    Dim xstrLogonUserId     'ログオンユーザID
    Dim xintTenpoKubun      '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay        '基点日
    Dim xlngSelKigyoCd      '選択企業CD(選択無し時0)
    Dim xstrSelTenpo        '選択店舗(SVR以外、及び選択無し時0)
    Dim xstrDaiBunrui       '選択大分類(選択無し時"0")
    Dim xintFlgNoSelect     '選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(大分類)が選択無しの場合選択無しのみ)
    Dim xintDispMaxCnt      '1ページ最大表示件数
    Dim xintValueType       '値の持ち方（0:中分類CD、1:企業CD8桁+中分類CD4桁、その他:エラー）
    Dim xstrCodeFrom        '検索条件 - 中分類CD From
    Dim xstrCodeTo          '検索条件 - 中分類CD To
    Dim xstrName            '検索条件 - 中分類名称      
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
    Dim xArray
    
    Call asMain()
    
Sub asMain()
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t_Select_Param()) Then
        Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(ChuBunruiSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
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
    xstrDaiBunrui               = cfRequestToCStr("strDaiBunrui")
    xintDispMaxCnt              = cfRequestToCInt("intDispMaxCnt", 10)
    xintFlgNoSelect             = cfRequestToCInt("intFlgNoSelect", 0)
    xintValueType               = cfRequestToCInt("intValueType", G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE)
    xstrCodeFrom                = cfRequestToCStr("strCodeFrom")
    xstrCodeTo                  = cfRequestToCStr("strCodeTo")
    xstrName                    = cfRequestToCStrWithBASP("strName", objBASP)
    xintPageHoukou              = cfRequestToCInt("intPageHoukou", 0)
    xlngRcdNumber               = cfRequestToCLng("lngRcdNumber", 0)
    xblnMultipleFlg             = (cfRequestToCStr("blnMultipleFlg") = "true")
    xstrSelectedVal             = "," & cfRequestToCStr("strSelectedVal") & ","
    xstrSecond                  = cfRequestToCStr("strSecond")
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    If xstrCodeFrom = "" Then
        xstrCodeFrom = "0"
    End If
    If xstrCodeTo = "" Then
        xstrCodeTo = "9999"
    End If
    Set objBASP = Nothing
    
    '--------------------------------------------------------
    ' 表示中分類リスト取得
    '--------------------------------------------------------
    If xintFlgNoSelect = 2 And xstrDaiBunrui = "0" Then
        '選択無しのみ
        xResult = SQL_DATA_NONE
        xlngRcdNumber = 0
        xDataListCnt = 0
        Erase xDataListTbl
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(ChuBunruiSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Response.End()
            Exit Sub
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetShokuzaiChuBunruiListQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, xstrDaiBunrui, _
                                                     xintValueType, xstrCodeFrom, xstrCodeTo, xstrName, xParameterList)
        'SQL実行
        xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(ChuBunruiSearch_ajax.asp)", "selectbox_param", xblnDebugMode)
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
        Call csChuBunruiSearch_CreateMessageHtml(MSG_INF007)
    Case SQL_DATA_DEL
        'ユーザによりデータが削除されています。<br>検索をやり直してください。
        Call csChuBunruiSearch_CreateMessageHtml(MSG_ERR002)
    Case SQL_NG
        '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
        Call csChuBunruiSearch_CreateMessageHtml(MSG_ERR001)
    Case Else
        '明細HTMLを出力
        Call csChuBunruiSearch_CreateMeisaiHtml(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSelectId, xstrSecond)
    End Select
    
End Sub

Sub csChuBunruiSearch_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csChuBunruiSearch_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
%>
<table align="center" width="100%">
<tr>
    <td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csChuBunruiSearch_CreateMeisaiHtml(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSelectId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csChuBunruiSearch_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
    Dim xCurrentPage    '現在ページ
    Dim xMaxPage        '総ページ数
    Dim xIdx
    Dim xPreData
    xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
    xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
    <td align="center" width="50%">
        <% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteChuBunruiSearch<% = vSecond %>(2, <% = vlngRcdNumber %>);">
        <% End If%>
    </td>
    <td align="center" width="50%">
        <% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteChuBunruiSearch<% = vSecond %>(1, <% = vlngRcdNumber %>);">
        <% End If %>
    </td>
</tr>
</table>

<% If vblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
    <td align="left">
        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL        %>" class="img_button" onclick="cfChangeAllCheckbox_ChuBunruiSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', true);">
        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="cfChangeAllCheckbox_ChuBunruiSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', false);">
    </td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idChuBunruiSearchArea<% = vSecond %>_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
    <td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
        件数：<strong><% = vDataListCnt %></strong>件（
        <select onchange="cfExecuteChuBunruiSearch<% = vSecond %>(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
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
<%  For xIdx = 0 To UBound(vDataListTbl, 2)
        If xIdx = 0 Then
            xPredata = ""
        End If
        If xPreData <> vDataListTbl(2, xIdx) Then
            xPreData = vDataListTbl(2, xIdx)
%>
        <tr>
            <td class="common_search_cell_group cell_left" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
                <% = vDataListTbl(2, xIdx) %>
            </td>
        </tr>

        <% End If %>
<tr>    
    <% If vblnMultipleFlg Then %>
    <td class="common_search_cell_field">
        <input type="checkbox" id="idCheck_<% = vSelectId & "_" & vDataListTbl(0, xIdx) %>" class="chk_<% = vSelectId %>" value="<%=vDataListTbl(3, xIdx)%>"
         onclick="cfOnChangeCheckBox_ChuBunruiSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', this.checked, this.value);"
         <% = cfCompareToChecked(InStr(xstrSelectedVal, "," & vDataListTbl(3, xIdx) & ",") <> 0, True) %> />
    </td>
    <td class="common_search_cell_field cell_right">
        <%= vDataListTbl(0, xIdx)%>
    </td>
    <td class="common_search_cell_field cell_left">
        <%= vDataListTbl(1, xIdx)%>
    </td>
    <% Else %>
    <td class="common_search_cell_field cell_right">
        <span class="forLinkText" onclick="cfOnClickLink_ChuBunruiSearch<% = vSecond %>('<% = vSelectId %>', '<%= vDataListTbl(3, xIdx)%>');">
            <%= vDataListTbl(0, xIdx)%>
        </span>
    </td>
    <td class="common_search_cell_field cell_left">
        <span class="forLinkText" onclick="cfOnClickLink_ChuBunruiSearch<% = vSecond %>('<% = vSelectId %>', '<%= vDataListTbl(3, xIdx)%>');">
            <%= vDataListTbl(1, xIdx)%>
        </span>
    </td>
    <% End If %>
</tr>
<% Next %>
<%
End Sub
%>
