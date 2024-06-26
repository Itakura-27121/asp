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
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<%
'************************************************************************
'*  モジュール名    : BumonSearch_ajax.asp
'*  機能概要        : 部門検索レイヤーの検索処理を行う
'*  備考            : tmfd90専用機能
'*  更新履歴        : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xintMstReferType		'マスタ参照区分（0:M_企業選択を参照、1:M_企業仕入先を参照、2:M_仕入先営業所設定、3:[M_店舗仕入先選択]を参照、4:[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
    Dim xstrKitenDay            '基点日
    Dim xlngLogonShiiresakiCd   'ログオン仕入先CD
    Dim xlngSelectedKigyoCd     '選択企業CD(選択無し時0)
    Dim xstrSelTenpo            '選択店舗(選択無し時0)
    Dim xintFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
    DIm xintTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xintNoDataToNoConfig    'データ無し時未設定フラグ(0:設定OFF 1:データ無し時「未設定」のみを表示する)
    Dim xintDispMaxCnt          '1ページ最大表示件数
    Dim xstrCodeFrom            '検索条件 - 部門CD From
    Dim xstrCodeTo              '検索条件 - 部門CD To
    Dim xstrName                '検索条件 - 部門名称
    Dim xintPageHoukou          '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
    Dim xlngRcdNumber           '検索開始レコード位置
    Dim xblnDebugMode           'デバッグモードフラグ
    Dim xstrLogName             'ログファイル名
    '・その他
    Dim xRequestDataMap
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
        Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(BumonSearch_ajax.asp):" & err.Description, "Error", "tmfd90")
        Response.End()
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    Set xRequestDataMap = New RequestDataMap
    xstrSelectId                = xRequestDataMap.GetStr("strSelectId")
    xintMstReferType			= cfRequestToCInt("intMstReferType", 0)
    xlngLogonShiiresakiCd       = xRequestDataMap.GetLng("lngLogonShiiresakiCd", 0)
    xstrKitenDay                = xRequestDataMap.GetStr("strKitenDay")
    xlngSelectedKigyoCd         = xRequestDataMap.GetLng("lngSelKigyoCd", 0)
    xstrSelTenpo                = xRequestDataMap.GetStr("strSelTenpo")
    xintDispMaxCnt              = xRequestDataMap.GetLng("intDispMaxCnt", 10)
    xintFlgNoSelect             = xRequestDataMap.GetLng("intFlgNoSelect", 0)
    xintTenpoKubun              = xRequestDataMap.GetLng("intTenpoKubun", G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI)
    xintNoDataToNoConfig        = xRequestDataMap.GetLng("intNoDataToNoConfig", 0)
    xstrCodeFrom                = xRequestDataMap.GetStr("strCodeFrom")
    xstrCodeTo                  = xRequestDataMap.GetStr("strCodeTo")
    xstrName                    = xRequestDataMap.GetStr("strName")
    xintPageHoukou              = xRequestDataMap.GetLng("intPageHoukou", 0)
    xlngRcdNumber               = xRequestDataMap.GetLng("lngRcdNumber", 0)
    xblnDebugMode               = (xRequestDataMap.GetStr("blnDebugMode") = "True")
    xstrLogName                 = xRequestDataMap.GetStr("strLogName")
    agintDefaultDBConnection    = xRequestDataMap.GetLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    If xstrCodeFrom = "" Then
        xstrCodeFrom = "0"
    End If
    If xstrCodeTo = "" Then
        xstrCodeTo = "9999"
    End If
    Set xRequestDataMap = Nothing
    
    '--------------------------------------------------------
    ' 表示部門リスト取得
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
            Call csOutputLogTxt(err.number, "cfConnectDatabase(BumonSearch_ajax.asp):" & err.Description, "Error", "tmfd90")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetBumonListQuery_Param(xParameterList)
        
        'SQL実行
        xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, "(BumonSearch_ajax.asp)", xstrLogName, xblnDebugMode)
        Set xParameterList = Nothing
        'DB接続解除
        Call cfCloseDatabase
       
    End If
    
    If xintNoDataToNoConfig = 1 And xResult = SQL_DATA_NONE And xDataListCnt = 0 And xintFlgNoSelect <> 2 Then
        '"未設定"を追加
        xResult = BUTTON_NONE
        xlngRcdNumber = 0
        xDataListCnt = 1
        Redim Preserve xDataListTbl(2, 0)
        xDataListTbl(0, 0) = -1
        xDataListTbl(1, 0) = "未設定"
        xDataListTbl(2, 0) = -1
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
        Call csBumonSearch_CreateMessageHtml(MSG_INF007)
    Case SQL_DATA_DEL
        'ユーザによりデータが削除されています。<br>検索をやり直してください。
        Call csBumonSearch_CreateMessageHtml(MSG_ERR002)
    Case SQL_NG
        '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
        Call csBumonSearch_CreateMessageHtml(MSG_ERR001)
    Case Else
        '明細HTMLを出力
        Call csBumonSearch_CreateMeisaiHtml(xResult, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSelectId)
    End Select
    
End Sub

Function cfGetBumonListQuery_Param(rParameterList)
'************************************************************************
'*  関数名      : Function cfGetBumonListQuery_Param
'*  機能概要    : 部門セレクト・検索レイヤでのSQL取得処理
'*  引数        : rParameterList
'*  戻り値      : SQL
'*  備考        : 無し
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    
    xSql = "SELECT DISTINCT "
    xSql = xSql & "[部門CD] "
    xSql = xSql & ",[部門名称] "
    xSql = xSql & ",[部門CD] AS SELECT_VALUE "
    xSql = xSql & "FROM [M_部門] WITH (NOLOCK) "
    xSql = xSql & "WHERE [企業CD] = ? "
    xSql = xSql & "  AND [店舗CD] = ? "
    xSql = xSql & "  AND [M_部門].[部門CD] BETWEEN ? AND ? "
    Call rParameterList.AddNumeric(xlngSelectedKigyoCd, 8, 0)  '企業CD…numeric(8, 0)
    Call rParameterList.AddNumeric(xstrSelTenpo, 8, 0)         '店舗CD…numeric(8, 0)
    Call xParameterList.AddNumeric(xstrCodeFrom, 4, 0)	       '部門CDFrom…numeric(4, 0)
	Call xParameterList.AddNumeric(xstrCodeTo, 4, 0)	       '部門CDTo…numeric(4, 0)
    If xstrName <> "" Then
		xSql = xSql & " AND [M_部門].[部門名称] LIKE ? "
		Call xParameterList.AddVarchar("%" & xstrName & "%", 32) '部門名称…Varchar(30)
	End If
    xSql = xSql & "  AND [M_部門].[終了日付] >= ? "
    Call xParameterList.AddVarchar(xstrKitenDay, 10)             '基点日…Varchar(30)

    xSql = xSql & "  AND EXISTS "
    xSql = xSql & "(SELECT * FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE2(xintMstReferType, "0", xlngLogonShiiresakiCd, 0, xintTenpoKubun, xstrKitenDay, xlngSelectedKigyoCd, xstrSelTenpo, rParameterList, "0")
    xSql = xSql & ") AS [WK_店舗]"
    xSql = xSql & " WHERE [WK_店舗].[企業CD] = [M_部門].[企業CD]"
    xSql = xSql & " AND [WK_店舗].[店舗CD] = [M_部門].[店舗CD]"
    xSql = xSql & ")"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [部門CD]"
    xSql = xSql & ",[部門名称]"
    
    cfGetBumonListQuery_Param = xSql
    
End Function

Sub csBumonSearch_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csBumonSearch_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
<table style="width:100%; text-align:center;">
    <tr>
        <td class="forMessage" style="text-align:center"><%= vMessage %></td>
    </tr>
</table>
<%
End Sub

Sub csBumonSearch_CreateMeisaiHtml(ByVal vResult, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSelectId)
'************************************************************************
'*  関数名      : Sub csBumonSearch_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*              : ByVal vSelectId       : セレクトボックスのID
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xCurrentPage    '現在ページ
    Dim xMaxPage        '総ページ数
    Dim xIdx
    xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
    xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table style="width:100%; text-align:center;">
<tr>
    <td style="width:50%; text-align:center;">
        <% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteBumonSearchSecond(2, <% = vlngRcdNumber %>);">
        <% End If%>
    </td>
    <td style="width:50%; text-align:center;">
        <% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteBumonSearchSecond(1, <% = vlngRcdNumber %>);">
        <% End If %>
    </td>
</tr>
</table>

<%'明細部%>
<table id="idBumonSearchAreaSecond_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
    <td class="common_search_cell_header" style="text-align:center;" colspan="2">
        件数：<strong><% = vDataListCnt %></strong>件（
        <select onchange="cfExecuteBumonSearchSecond(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
            <% For xIdx = 1 To xMaxPage %>
            <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% = xIdx %></option>
            <% Next %>
        </select>
         / <% = xMaxPage %>ページ）
    </td>
</tr>
<tr>
    <td class="common_search_cell_header" style="width:20%;">コード</td>
    <td class="common_search_cell_header" style="width:80%;">名称</td>
</tr>
<% For xIdx = 0 To UBound(vDataListTbl, 2) %>
<tr>
    <td class="common_search_cell_field cell_right">
        <span class="forLinkText" onclick="cfOnClickLink_BumonSearchSecond('<% = vSelectId %>', '<%= vDataListTbl(2, xIdx)%>');">
            <%= cfIIf(vDataListTbl(0, xIdx) = "-1" ,"",vDataListTbl(0, xIdx))%>
        </span>
    </td>
    <td class="common_search_cell_field cell_left">
        <span class="forLinkText" onclick="cfOnClickLink_BumonSearchSecond('<% = vSelectId %>', '<%= vDataListTbl(2, xIdx)%>');">
            <%= vDataListTbl(1, xIdx)%>
        </span>
    </td>
</tr>
<% Next %>
</table>
<%
End Sub
%>
