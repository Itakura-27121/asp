<%@ Language=VBScript %>
<% Option Explicit %>
<!-- shiwakeConfig_loadLayer2Copy.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../tsf230/common_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : shiwakeConfig_loadLayer2Copy.asp
'*  機能概要    : 売上・小口現金仕訳設定 設定複写レイヤ
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Const P_CON_METHOD_SHOW   = 1
Const P_CON_METHOD_INSERT = 2
Dim apintMethod
Dim aplngKigyoCode      '企業CD
Dim aplngTenpoCode      '店舗CD
Dim apstrTenpoName
Dim apstrKitenDay       '閉店起点日
Dim aplngCopyToCode     '複写先店舗CD
Dim apRequestDataMap
Dim apCopyToDBResult
Dim aplngResultCode
Dim apstrResultMessage
    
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
    apintMethod     = apRequestDataMap.GetInt("intMethod", P_CON_METHOD_SHOW)
    aplngKigyoCode  = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    aplngTenpoCode  = apRequestDataMap.GetLng("lngTenpoCode", 0)
    apstrKitenDay   = apRequestDataMap.GetStr("strKitenDay")
    If apintMethod = P_CON_METHOD_INSERT Then
        aplngCopyToCode = apRequestDataMap.GetLng("lngCopyToCode", 0)
    End If
    agstrLogName    = SESSION("PROCID")
    'agblnDebugMode  = True
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    apstrResultMessage = ""
    If agblnDebugMode Then
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer2Copy.asp):apintMethod=" & apintMethod, "Debug", agstrLogName)
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer2Copy.asp):aplngKigyoCode=" & aplngKigyoCode, "Debug", agstrLogName)
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer2Copy.asp):aplngTenpoCode=" & aplngTenpoCode, "Debug", agstrLogName)
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        If apintMethod = P_CON_METHOD_INSERT Then
            '複写登録処理
            objConn.BeginTrans
            If afInsert() Then
                objConn.CommitTrans
            Else
                objConn.RollbackTrans
            End If
        End If
        
        If apintMethod = P_CON_METHOD_SHOW Then
            '設定編集データ取得
            Call asLoadCopy()
        End If
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------
    ' HTML作成
    '--------------------------------------------------
    Call asCreateHtml()
    Set apRequestDataMap = Nothing

Function afInsert()
'************************************************************************
'*  関数名      : Function afInsert()
'*  機能概要    : 複写登録処理
'*  引数        : 無し
'*  戻り値      : 処理成否
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xUpdateDate
Dim xSql
Dim xParameterList
Dim xDBResult
    
    afInsert = False
    
    Set xParameterList = New ParameterList
    'SQL文(明細レコード事前削除)
    xSql = ""
    xSql = xSql & "DELETE FROM [M_会計連携売上小口現金仕訳設定明細]"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    Call xParameterList.AddNumeric(aplngCopyToCode, 4, 0)
    'SQL実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert(shiwakeConfig_loadLayer2Copy.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '成功
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        apstrResultMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(ヘッダレコード事前削除)
    xSql = ""
    xSql = xSql & "DELETE FROM [M_会計連携売上小口現金仕訳設定]"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    Call xParameterList.AddNumeric(aplngCopyToCode, 4, 0)
    'SQL実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert(shiwakeConfig_loadLayer2Copy.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '成功
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        apstrResultMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(ヘッダレコード複写登録)
    xSql = ""
    xSql = xSql & "INSERT INTO [M_会計連携売上小口現金仕訳設定] "
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[売上データ出力時仕訳区分]"
    xSql = xSql & ",[諸口CD]"
    xSql = xSql & ",[ユーザID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ")"
    xSql = xSql & " SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",? AS [店舗CD]"
    Call xParameterList.AddNumeric(aplngCopyToCode, 4, 0)
    xSql = xSql & ",[売上データ出力時仕訳区分]"
    xSql = xSql & ",[諸口CD]"
    xSql = xSql & ",[ユーザID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & " FROM [M_会計連携売上小口現金仕訳設定]"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
    'SQL実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert(shiwakeConfig_loadLayer2Copy.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '成功
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        apstrResultMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(明細レコード複写登録)
    xSql = ""
    xSql = xSql & "INSERT INTO [M_会計連携売上小口現金仕訳設定明細] "
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[明細区分]"
    xSql = xSql & ",[金券クーポン釣有無の取得先]"
    xSql = xSql & ",[設定項目CD]"
    xSql = xSql & ",[借方_科目CD]"
    xSql = xSql & ",[借方_補助科目]"
    xSql = xSql & ",[借方_補助科目自由入力]"
    xSql = xSql & ",[借方_部門]"
    xSql = xSql & ",[借方_課区]"
    xSql = xSql & ",[借方_税区分]"
    xSql = xSql & ",[借方_税区分名称]"
    xSql = xSql & ",[貸方_科目CD]"
    xSql = xSql & ",[貸方_補助科目]"
    xSql = xSql & ",[貸方_補助科目自由入力]"
    xSql = xSql & ",[貸方_部門]"
    xSql = xSql & ",[貸方_課区]"
    xSql = xSql & ",[貸方_税区分]"
    xSql = xSql & ",[貸方_税区分名称]"
    xSql = xSql & ",[ユーザID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ")"
    xSql = xSql & " SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",? AS [店舗CD]"
    Call xParameterList.AddNumeric(aplngCopyToCode, 4, 0)
    xSql = xSql & ",[明細区分]"
    xSql = xSql & ",[金券クーポン釣有無の取得先]"
    xSql = xSql & ",[設定項目CD]"
    xSql = xSql & ",[借方_科目CD]"
    xSql = xSql & ",[借方_補助科目]"
    xSql = xSql & ",[借方_補助科目自由入力]"
    xSql = xSql & ",[借方_部門]"
    xSql = xSql & ",[借方_課区]"
    xSql = xSql & ",[借方_税区分]"
    xSql = xSql & ",[借方_税区分名称]"
    xSql = xSql & ",[貸方_科目CD]"
    xSql = xSql & ",[貸方_補助科目]"
    xSql = xSql & ",[貸方_補助科目自由入力]"
    xSql = xSql & ",[貸方_部門]"
    xSql = xSql & ",[貸方_課区]"
    xSql = xSql & ",[貸方_税区分]"
    xSql = xSql & ",[貸方_税区分名称]"
    xSql = xSql & ",[ユーザID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & " FROM [M_会計連携売上小口現金仕訳設定明細] AS 明細"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
    xSql = xSql & " AND ("
    xSql = xSql & "(([明細区分] IN (1, 2, 6, 7) OR ([明細区分] IN (3, 4, 5) AND [金券クーポン釣有無の取得先] = 0))"
    xSql = xSql & " AND "
    xSql = xSql & "(EXISTS (SELECT * FROM [M_売上区分] WITH(NOLOCK) WHERE [M_売上区分].[企業CD] = 明細.[企業CD] AND [M_売上区分].[店舗CD] IN (0, ?) AND [M_売上区分].[売上区分CD] = 明細.[設定項目CD])"
    Call xParameterList.AddNumeric(aplngCopyToCode, 4, 0)
    xSql = xSql & " OR EXISTS (SELECT * FROM [M_売上区分2] WITH(NOLOCK) WHERE [M_売上区分2].[企業CD] = 明細.[企業CD] AND [M_売上区分2].[店舗CD] IN (0, ?) AND [M_売上区分2].[売上区分CD] = 明細.[設定項目CD])"
    Call xParameterList.AddNumeric(aplngCopyToCode, 4, 0)
    xSql = xSql & ")"
    xSql = xSql & ")"
    xSql = xSql & " OR "
    xSql = xSql & "([明細区分] IN (3, 4, 5) AND [金券クーポン釣有無の取得先] = 1"
    xSql = xSql & " AND EXISTS (SELECT * FROM [M_売上ﾁｹｯﾄ] WITH(NOLOCK) WHERE [M_売上ﾁｹｯﾄ].[企業CD] = 明細.[企業CD] AND [M_売上ﾁｹｯﾄ].[ﾁｹｯﾄCD] = 明細.[設定項目CD])"
    xSql = xSql & ")"
    xSql = xSql & " OR "
    xSql = xSql & "([明細区分] = 8 AND EXISTS (SELECT * FROM [M_小口現金科目] WITH(NOLOCK) WHERE [M_小口現金科目].[企業CD] = 明細.[企業CD] AND [M_小口現金科目].[科目CD] = 明細.[設定項目CD]))"
    xSql = xSql & " OR "
    xSql = xSql & "[明細区分] = 9"
    xSql = xSql & ")"
    'SQL実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert(shiwakeConfig_loadLayer2Copy.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '成功
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        apstrResultMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsert = True
    apstrResultMessage = MSG_INF001
    
End Function

Sub asLoadCopy()
'************************************************************************
'*  関数名      : Sub asLoadCopy()
'*  機能概要    : 設定複写データ取得処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
Dim xIdx
    
    Set xParameterList = New ParameterList
    If aplngTenpoCode = 0 Then
        apstrTenpoName = "企業基本設定"
    Else
        'SQL文(店舗名取得)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " [店舗名称]"
        xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
        
        'SQL実行
        Set xDBResult = cfSelectFirstData(xSql, xParameterList, "asLoadCopy(shiwakeConfig_loadLayer2Copy.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            '成功（データあり）
            apstrTenpoName = CStr(xDBResult.FirstData)
        Case Else
            'DBエラー
            aplngResultCode = G_CON_RESULT_CODE_NG
            apstrResultMessage = MSG_ERR001
            Set xParameterList = Nothing
            Exit Sub
        End Select
        xParameterList.Clear()
    End If
    
    'SQL文(複写先リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " TMP.店舗CD"
    xSql = xSql & ",TMP.店舗名称"
    xSql = xSql & " FROM ("
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS 企業CD"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    xSql = xSql & ",0 AS 店舗CD"
    xSql = xSql & ",'企業基本設定' AS 店舗名称"
    xSql = xSql & " "
    xSql = xSql & "UNION ALL"
    xSql = xSql & " "
    xSql = xSql & "SELECT"
    xSql = xSql & " TMP_店舗.企業CD"
    xSql = xSql & ",TMP_店舗.店舗CD"
    xSql = xSql & ",TMP_店舗.店舗名称"
    xSql = xSql & " FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(0, Session("wk_ComCd"), Session("LogonId"), G_CON_TENPO_KBN_TENPO_HAISOU, apstrKitenDay, "0", "0", xParameterList)
    xSql = xSql & ") AS TMP_店舗"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [M_会計連携売上小口現金仕訳設定] AS 仕訳設定 WITH(NOLOCK)"
    xSql = xSql & " WHERE 仕訳設定.[企業CD] = TMP.企業CD"
    xSql = xSql & " AND 仕訳設定.[店舗CD] = TMP.店舗CD"
    xSql = xSql & ")"
    xSql = xSql & " ORDER BY TMP.店舗CD"
    
    Set apCopyToDBResult = cfSelectArrayData(xSql, xParameterList, "asLoadCopy(shiwakeConfig_loadLayer2Copy.asp)")
    Select Case apCopyToDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        apstrResultMessage = "複写先がありません。"
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        apstrResultMessage = MSG_ERR001
    End Select
    Set xParameterList = Nothing

End Sub

Sub asCreateHtml()
'************************************************************************
'*  関数名      : Function asCreateHtml()
'*  機能概要    : HTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xIdx
    'HTML作成
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div class="common_search_div_title">
    <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
    <div style="float: left;">売上・小口現金仕訳設定（複写）</div>
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopupAtLevel(2);" />
    <div style="clear:both;"></div>
</div>
<div id="divShiwakeConfigLayer2CopyMessageBlock" style="margin-top:20px; margin-bottom:20px;<%= cfIIf(apstrResultMessage = "", "display:none;", "") %>">
    <div class="forMessage" id="divShiwakeConfigLayer2CopyMessage"><%= apstrResultMessage %></div>
</div>
<input type="hidden" id="hidShiwakeConfigLayer2Copy_Method" value="<%= apintMethod %>">
<input type="hidden" id="hidShiwakeConfigLayer2Copy_ResultCode" value="<%= aplngResultCode %>">
<% If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL And apintMethod = P_CON_METHOD_SHOW Then %>
<div id="divShiwakeConfigLayer2CopyContainer">
    <div>
        <table class="tbl_shadow tbl_border">
        <tr>
            <td class="cell_header cell_left">複写元</td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                <% cwStr(apstrTenpoName) %>
            </td>
        </tr>
        </table>
    </div>
    <div>
        →
    </div>
    <div>
        <table class="tbl_shadow tbl_border">
        <tr>
            <td class="cell_header cell_left">複写先</td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                <select id="selShiwakeConfigLayer2Copy_CopyTo" class="sel_100per">
                    <% For xIdx = 0 To UBound(apCopyToDBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apCopyToDBResult.RecordTbl(0, xIdx)) %>"><% cwStr(apCopyToDBResult.RecordTbl(1, xIdx)) %></option>
                    <% Next %>
                </select>
            </td>
        </tr>
        </table>
    </div>
</div>
<div id="divShiwakeConfigLayer2CopyButton">
    <img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" alt="保存" class="img_button" onclick="onClickShiwakeConfig_CopySave();" />
</div>
<% End If %>
<%
End Sub
%>
