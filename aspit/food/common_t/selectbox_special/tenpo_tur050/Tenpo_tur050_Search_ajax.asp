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
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/tenpo_tur050/Tenpo_tur050_Select.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  モジュール名    : Tenpo_tur050_Search_ajax.asp
'*  機能概要        : 店舗検索レイヤー(仕入先ログイン用)の検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 16.8.31  No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'*                  : Rev 16.12.7  オプション削減などに対応 by 吉村
'*                  : Rev 19.11.1  No.19_035  ios12,android9対応(s-978) by 川浪
'*                  : Rev 23.1.23  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xintMstReferType        'マスタ参照区分（0:M_企業選択を参照、1:M_企業仕入先を参照、2:M_仕入先営業所設定）
    Dim xblnFlagMaintenanceOnly 'メンテナンス企業限定フラグ
    Dim xlngLogonShiiresakiCd   'ログオン仕入先CD
    Dim xintLogonEigyoshoCd     'ログオン営業所CD
    Dim xintTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay            '基点日
    Dim xlngEigyoshoCd          '選択営業所CD(『全ての営業所』時：0、営業所設定なし：-1)
    Dim xstrKigyoCd             '選択企業CD(『全ての企業』時0) ※複数企業にも対応しているが、JavaScript側で封印
    Dim xstrInitSelected        '初期選択リスト(カンマ区切り)
    Dim xintDispMaxCnt          '1ページ最大表示件数
    Dim xstrCodeFrom            '検索条件 - 店舗CD From
    Dim xstrCodeTo              '検索条件 - 店舗CD To
    Dim xstrName                '検索条件 - 店舗名称
    Dim xintPageHoukou          '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
    Dim xlngRcdNumber           '検索開始レコード位置
    Dim xblnMultipleFlg         'マルチ選択フラグ
    Dim xstrSelectedVal         '選択店舗の値
    Dim xstrSecond              '二番目のレイヤの場合"Second"
    Dim xblnDebugMode           'デバッグモードフラグ
    Dim xintIsChoai             '帳合先フラグ（帳合先モジュールの場合1）
    '・その他
    Dim xRequestDataMap
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xSql
    Dim xParameterList
    Dim xResult
    
    Call asMain()
    
Sub asMain()
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t_Select_Param()) Then
        Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(Tenpo_tur050_Search_ajax.asp):" & err.Description, "Error", "selectbox_param")
        Response.End()
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    Set xRequestDataMap = New RequestDataMap
    xstrSelectId                = xRequestDataMap.GetStr("strSelectId")
    xintMstReferType            = xRequestDataMap.GetLng("intMstReferType", 0)
    xblnFlagMaintenanceOnly     = (xRequestDataMap.GetLng("intFlagMaintenanceOnly", 0) = 1)
    xlngLogonShiiresakiCd       = xRequestDataMap.GetLng("lngLogonShiiresakiCd", 0)
    xintLogonEigyoshoCd         = xRequestDataMap.GetLng("intLogonEigyoshoCd", 0)
    xintTenpoKubun              = xRequestDataMap.GetLng("intTenpoKubun", 9)
    xstrKitenDay                = xRequestDataMap.GetStr("strKitenDay")
    xlngEigyoshoCd              = xRequestDataMap.GetLng("lngEigyoshoCd", 0)
    xstrKigyoCd                 = xRequestDataMap.GetStr("strKigyoCd")
    xintDispMaxCnt              = xRequestDataMap.GetLng("intDispMaxCnt", 10)
    xstrCodeFrom                = xRequestDataMap.GetStr("strCodeFrom")
    xstrCodeTo                  = xRequestDataMap.GetStr("strCodeTo")
    xstrName                    = xRequestDataMap.GetStr("strName")
    xintPageHoukou              = xRequestDataMap.GetLng("intPageHoukou", 0)
    xlngRcdNumber               = xRequestDataMap.GetLng("lngRcdNumber", 0)
    xblnMultipleFlg             = (xRequestDataMap.GetStr("blnMultipleFlg") = "true")
    xstrSelectedVal             = "," & xRequestDataMap.GetStr("strSelectedVal") & ","
    xstrSecond                  = xRequestDataMap.GetStr("strSecond")
    xblnDebugMode               = (xRequestDataMap.GetStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = xRequestDataMap.GetLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    xintIsChoai                 = xRequestDataMap.GetLng("intIsChoai", 0)
    Set xRequestDataMap = Nothing
    
    '--------------------------------------------------------
    ' 表示店舗リスト取得
    '--------------------------------------------------------
    xDataListCnt = 0
    If InStr("," & xstrKigyoCd & ",", ",0,") > 0 Then
        '『全ての企業』が選択されている場合、「全ての店舗」だけを表示する。
        xResult = SQL_DATA_NONE
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(Tenpo_tur050_Search_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Response.End()
            Exit Sub
        End If
        
        Set xParameterList = New ParameterList
        If xintIsChoai = 1 Then
            Call csCreateSql_Tenpo_tur050_choai(xSql, xParameterList, xlngLogonShiiresakiCd, xstrKigyoCd, xstrCodeFrom, xstrCodeTo, xstrName)
        Else
            Call csCreateSql_Tenpo_tur050(xSql, xParameterList, xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintLogonEigyoshoCd, xintTenpoKubun, xstrKitenDay, _
                                          xlngEigyoshoCd, xstrKigyoCd, xstrCodeFrom, xstrCodeTo, xstrName)
        End If
        'SQL実行
        xResult = cfSelectPageData_CPT(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(Tenpo_tur050_Search_ajax.asp)", "selectbox_param", xblnDebugMode)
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
        Call csTenpo_tur050_Search_CreateMessageHtml(MSG_INF007)
    Case SQL_DATA_DEL
        'ユーザによりデータが削除されています。<br>検索をやり直してください。
        Call csTenpo_tur050_Search_CreateMessageHtml(MSG_ERR002)
    Case SQL_NG
        '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
        Call csTenpo_tur050_Search_CreateMessageHtml(MSG_ERR001)
    Case Else
        '明細HTMLを出力
        Call csTenpo_tur050_Search_CreateMeisaiHtml(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSelectId, xstrSecond)
    End Select
    
End Sub

Sub csTenpo_tur050_Search_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csTenpo_tur050_Search_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'************************************************************************
%>
<table align="center" width="100%">
<tr>
    <td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csTenpo_tur050_Search_CreateMeisaiHtml(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSelectId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csTenpo_tur050_Search_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*              : ByVal vSelectId       : セレクトボックスのID(IN)
'*              : ByVal vSecond         : 二番目のレイヤの場合"Second"(IN)
'*  備考        : 
'*  更新履歴    : Rev 16.8.31  No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'*              : Rev 16.12.7  ＳＱＬ共通化に対応 by 吉村
'************************************************************************
    Dim xCurrentPage    '現在ページ
    Dim xMaxPage        '総ページ数
    Dim xValue
    Dim xCode
    Dim xText
    Dim xIdx
    xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
    xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
    <td align="center" width="50%">
        <% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteTenpo_tur050_Search<% = vSecond %>_Shiiresaki(2, <% = vlngRcdNumber %>);">
        <% End If%>
    </td>
    <td align="center" width="50%">
        <% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteTenpo_tur050_Search<% = vSecond %>_Shiiresaki(1, <% = vlngRcdNumber %>);">
        <% End If %>
    </td>
</tr>
</table>

<% If vblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
    <td align="left">
        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL        %>" class="img_button" onclick="cfChangeAllCheckbox_Tenpo_tur050_SearchMultiSelect<% = vSecond %>_Shiiresaki('<% = vSelectId %>', true);">
        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="cfChangeAllCheckbox_Tenpo_tur050_SearchMultiSelect<% = vSecond %>_Shiiresaki('<% = vSelectId %>', false);">
    </td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idTenpo_tur050_SearchArea<% = vSecond %>_Shiiresaki_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
    <td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
        件数：<strong><% = vDataListCnt %></strong>件（
        <select onchange="cfExecuteTenpo_tur050_Search<% = vSecond %>_Shiiresaki(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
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
<% For xIdx = 0 To UBound(vDataListTbl, 2)
    xValue = vDataListTbl(0, xIdx)
    xCode  = vDataListTbl(4, xIdx)
    xText  = vDataListTbl(1, xIdx)
%>
<tr>
    <% If vblnMultipleFlg Then %>
    <td class="common_search_cell_field">
        <input type="checkbox" class="chk_<% = vSelectId %>" value="<%= xValue %>"
         onclick="cfOnChangeCheckBox_Tenpo_tur050_SearchMultiSelect<% = vSecond %>_Shiiresaki('<% = vSelectId %>', this.checked, this.value);"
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
        <span class="forLinkText" onclick="cfOnClickLink_Tenpo_tur050_Search<% = vSecond %>_Shiiresaki('<% = vSelectId %>', '<%= xValue%>');">
            <% cwStr(xCode) %>
        </span>
    </td>
    <td class="common_search_cell_field cell_left">
        <span class="forLinkText" onclick="cfOnClickLink_Tenpo_tur050_Search<% = vSecond %>_Shiiresaki('<% = vSelectId %>', '<%= xValue%>');">
            <% cwStr(xText) %>
        </span>
    </td>
    <% End If %>
</tr>
<% Next %>
<%
End Sub
%>
