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

<!--#INCLUDE FILE="../tenpo/TenpoSelect.asp"-->
<%
Response.Clear()
'************************************************************************
'*  モジュール名    : TenpoSearch_ajax.asp
'*  機能概要        : 店舗検索レイヤーの検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.12.18 SVR時の動作を既存に合わせるため名称を修正 by 吉村
'*                  : Rev 14.4.9   「(ID名)_IdGyotaiSelect」追加に対応 by 吉村
'*                  : Rev 15.3.12  企業セレクトの「DataFilterKubun」オプションに対応 by 吉村
'*                  : Rev 15.4.16  「FlagNoSelect」オプションに値2の動作を追加 by 吉村
'*                  : Rev 16.3.2   No.15_068 配送部門の振替伝票制御 プログラム特有処理のため個別フォルダに移動 by 江崎
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId                'セレクトボックスのID
    Dim xintMode                    'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd            'ログオン企業CD
    Dim xstrLogonUserId             'ログオンユーザID
    Dim xintTenpoKubun              '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay                '基点日
    Dim xlngSelKigyoCd              '選択企業CD(選択無し時0)
    Dim xstrSelGyotai               '選択業態(選択無し時0)
    Dim xintKigyoDataFilterKubun    'データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）
    Dim xstrInitSelected            '初期選択リスト(カンマ区切り)
    Dim xintFlgNoSelect             '選択無し表示フラグ(0:表示しない、1:表示する、2:連動の直近の親(企業)が選択無しの場合選択無しのみ)
    Dim xintValueType               '値の持ち方（0:店舗INDEX、その他:エラー）
    Dim xintDispMaxCnt              '1ページ最大表示件数
    Dim xstrCodeFrom                '検索条件 - 店舗CD From
    Dim xstrCodeTo                  '検索条件 - 店舗CD To
    Dim xstrName                    '検索条件 - 店舗名称
    Dim xstrBunsekiGroup            '分析グループ(選択無し時"0")
    Dim xintFilterTankaKubun        '絞込用店舗単価適用区分(0:店舗単価適用しない店舗のみ 1:店舗単価適用する店舗のみ 9:全て)
    Dim xintRequireHacchuBunrui     '発注分類必須フラグ(0:なし 1:発注分類必須)
    Dim xintPageHoukou              '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
    Dim xlngRcdNumber               '検索開始レコード位置
    Dim xblnMultipleFlg             'マルチ選択フラグ
    Dim xstrSelectedVal             '選択店舗の表示順番号
    Dim xstrSecond                  '二番目のレイヤの場合"Second"
    Dim xintHaisouFurikaeTenpoFlg   '配送部門振替店舗制御フラグ
    Dim xlngLogonTenpoCd            'ログオン店舗CD
    Dim xblnDebugMode               'デバッグモードフラグ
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
    If Not cfValidateSessionConnection() Then
        Call csOutputLogTxt(err.number, "cfValidateSessionConnection(TenpoSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
        Err.Raise 9999, , "Session Timeout"
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    Set objBASP = Server.CreateObject("BASP21")
    xstrSelectId                = cfRequestToCStr("strSelectId")
    xintMode                    = cfRequestToCLng("intMode", 0)
    xlngLogonKigyoCd            = cfRequestToCLng("lngLogonKigyoCd", 0)
    xstrLogonUserId             = cfRequestToCStr("strLogonUserId")
    xintTenpoKubun              = cfRequestToCLng("intTenpoKubun", 9)
    xstrKitenDay                = cfRequestToCStr("strKitenDay")
    xlngSelKigyoCd              = cfRequestToCLng("lngSelKigyoCd", 0)
    xstrSelGyotai               = cfRequestToCStr("strSelGyotai")
    xintValueType               = cfRequestToCLng("intValueType", G_CON_TENPO_SELECT_VALUE_TYPE_INDEX)
    xintKigyoDataFilterKubun    = cfRequestToCLng("intKigyoDataFilterKubun", G_CON_KIGYO_DATA_FILTER_NONE)
    xintDispMaxCnt              = cfRequestToCLng("intDispMaxCnt", 10)
    xintFlgNoSelect             = cfRequestToCLng("intFlgNoSelect", 0)
    xstrCodeFrom                = cfRequestToCStr("strCodeFrom")
    xstrCodeTo                  = cfRequestToCStr("strCodeTo")
    xstrName                    = cfRequestToCStrWithBASP("strName", objBASP)
    xstrBunsekiGroup            = cfRequestToCLng("strBunsekiGroup", 0)
    xintFilterTankaKubun        = cfRequestToCLng("intFilterTankaKubun", 9)
    xintRequireHacchuBunrui     = cfRequestToCLng("intRequireHacchuBunrui", 0)
    xintPageHoukou              = cfRequestToCLng("intPageHoukou", 0)
    xlngRcdNumber               = cfRequestToCLng("lngRcdNumber", 0)
    xblnMultipleFlg             = (cfRequestToCStr("blnMultipleFlg") = "true")
    xstrSelectedVal             = "," & cfRequestToCStr("strSelectedVal") & ","
    xstrSecond                  = cfRequestToCStr("strSecond")
    xintHaisouFurikaeTenpoFlg   = cfRequestToCLng("intHaisouFurikaeTenpoFlg", 0)
    xlngLogonTenpoCd            = cfRequestToCLng("lngLogonTenpoCd", 0)
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    If xstrCodeFrom = "" Then
        xstrCodeFrom = "0"
    End If
    If xstrCodeTo = "" Then
        xstrCodeTo = "9999"
    End If
    If xstrBunsekiGroup = "" Or xstrBunsekiGroup = "NOSELECT" Then
        xstrBunsekiGroup = "0"
    End If
    Set objBASP = Nothing
    
    '--------------------------------------------------------
    ' 表示店舗リスト取得
    '--------------------------------------------------------
    If xintFlgNoSelect = 2 And xlngSelKigyoCd = 0 Then
        '選択無しのみ
        xResult = SQL_DATA_NONE
        xlngRcdNumber = 0
        xDataListCnt = 0
        Erase xDataListTbl
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(TenpoSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Err.Raise 9999, , "Session Timeout"
            Exit Sub
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetTenpoListQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, _
                                         xlngSelKigyoCd, xstrSelGyotai, xstrBunsekiGroup, xintFilterTankaKubun, xintRequireHacchuBunrui, xintKigyoDataFilterKubun, _
                                         xintValueType, xstrCodeFrom, xstrCodeTo, xstrName, xintHaisouFurikaeTenpoFlg, xlngLogonTenpoCd, xParameterList)
        
        'SQL実行
        xResult = cfSelectPageData_CPT(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(TenpoSearch_ajax.asp)", "selectbox_param", xblnDebugMode)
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
        Call csTenpoSearch_CreateMessageHtml(MSG_INF007)
    Case SQL_DATA_DEL
        'ユーザによりデータが削除されています。<br>検索をやり直してください。
        Call csTenpoSearch_CreateMessageHtml(MSG_ERR002)
    Case SQL_NG
        '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
        Call csTenpoSearch_CreateMessageHtml(MSG_ERR001)
    Case Else
        '明細HTMLを出力
        Call csTenpoSearch_CreateMeisaiHtml(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSelectId, xstrSecond)
    End Select
    
End Sub

Sub csTenpoSearch_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csTenpoSearch_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
<table align="center" width="100%">
<tr>
    <td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csTenpoSearch_CreateMeisaiHtml(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSelectId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csTenpoSearch_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
    Dim xCurrentPage    '現在ページ
    Dim xMaxPage        '総ページ数
    Dim xIdx
    xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
    xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
    <td align="center" width="50%">
        <% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteTenpoSearch<% = vSecond %>(2, <% = vlngRcdNumber %>);">
        <% End If%>
    </td>
    <td align="center" width="50%">
        <% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteTenpoSearch<% = vSecond %>(1, <% = vlngRcdNumber %>);">
        <% End If %>
    </td>
</tr>
</table>

<% If vblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
    <td align="left">
        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL        %>" class="img_button" onclick="cfChangeAllCheckbox_TenpoSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', true);">
        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="cfChangeAllCheckbox_TenpoSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', false);">
    </td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idTenpoSearchArea<% = vSecond %>_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
    <td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
        件数：<strong><% = vDataListCnt %></strong>件（
        <select onchange="cfExecuteTenpoSearch<% = vSecond %>(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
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
<% For xIdx = 0 To UBound(vDataListTbl, 2) %>
<tr>
    <% If vblnMultipleFlg Then %>
    <td class="common_search_cell_field">
        <input type="checkbox" id="idCheck_<% = vSelectId & "_" & vDataListTbl(0, xIdx) %>" class="chk_<% = vSelectId %>" value="<% = vDataListTbl(2, xIdx) %>"
         onclick="cfOnChangeCheckBox_TenpoSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', this.checked, this.value);"
         <% = cfCompareToChecked(InStr(xstrSelectedVal, "," & vDataListTbl(2, xIdx) & ",") <> 0, True) %> />
    </td>
    <td class="common_search_cell_field cell_right">
        <% cwStr(vDataListTbl(0, xIdx)) %>
    </td>
    <td class="common_search_cell_field cell_left">
        <% cwStr(vDataListTbl(1, xIdx)) %>
    </td>
    <% Else %>
    <td class="common_search_cell_field cell_right">
        <span class="forLinkText" onclick="cfOnClickLink_TenpoSearch<% = vSecond %>('<% = vSelectId %>', <%= vDataListTbl(2, xIdx)%>);">
            <% cwStr(vDataListTbl(0, xIdx)) %>
        </span>
    </td>
    <td class="common_search_cell_field cell_left">
        <span class="forLinkText" onclick="cfOnClickLink_TenpoSearch<% = vSecond %>('<% = vSelectId %>', <%= vDataListTbl(2, xIdx)%>);">
            <% cwStr(vDataListTbl(1, xIdx)) %>
        </span>
    </td>
    <% End If %>
</tr>
<% Next %>
<%
End Sub
%>
