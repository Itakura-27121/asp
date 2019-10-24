<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf430/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_detailLayer.asp
'*  機能概要    : 詳細入力レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.7.7 【保守対応】発注数量が0.5以下の場合に空白で表示されてしまう不具合修正(help-1249) by 末永
'*              : Rev 17.7.26  No.17_042  ソフメリ発注データ取込時のキー項目 by 力久
'*              : Rev 18.1.26【保守対応】表示順選択時内部エラー対応 by 末永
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
    apstrWorkCreateDate = apRequestDataMap.GetStr("strWorkCreateDate")
    apdateNouhinDate    = apRequestDataMap.GetStr("strNouhinDate")
    apstrShokuzaiCd     = apRequestDataMap.GetStr("strShokuzaiCd")
    aplngShiiresaki     = apRequestDataMap.GetStr("lngShiiresakiCd")
    apstrSourceId       = apRequestDataMap.GetStr("strSourceId")
    aplngSortOrder      = apRequestDataMap.GetLng("lngSortOrder", 0)
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    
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
    If apstrSourceId = "asDetailLayer_Insert" And aplngResultCode <> G_CON_RESULT_CODE_DUPLICATE Then
        Call asCreateResultHtml_detailLayer()
    Else
        Call asCreateHtml_detailLayer()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    
    If apstrSourceId = "asDetailLayer_Insert" Then
        '--------------------------------------------------------
        ' 登録ボタン押下時の処理
        '--------------------------------------------------------
        If Not afUpdateWorkByDetailWork_detailLayer() Then
            If aplngResultCode = G_CON_RESULT_CODE_DUPLICATE Then
                Call afGetDetailWorkDataList_detailLayer()
            End If
            Exit Sub
        End If
        
    Else
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_Input() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' レイヤ表示用ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteDetailWork_detailLayer() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' レイヤ表示用ワークテーブルの作成
        '--------------------------------------------------------
        If Not afInsertDetailWork_detailLayer() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 明細表示用データを取得
        '--------------------------------------------------------
        If Not afGetDetailWorkDataList_detailLayer() Then
            Exit Sub
        End If
    End If
    
End Sub

Function afDeleteDetailWork_detailLayer()
'************************************************************************
'*  関数名      : Function afDeleteDetailWork_detailLayer
'*  機能概要    : レイヤ表示用ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteDetailWork_detailLayer = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WH_発注入力更新ソフメリ対応_詳細入力] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteDetailWork_detailLayer(kensakuLoad_detailLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteDetailWork_detailLayer = True
    Case Else
        'SQL_NG
        afDeleteDetailWork_detailLayer = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertDetailWork_detailLayer()
'************************************************************************
'*  関数名      : Function afInsertDetailWork_detailLayer
'*  機能概要    : レイヤ表示用ワークテーブルの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.7.26  No.17_042  ソフメリ発注データ取込時のキー項目 by 力久
'*              : Rev 18.1.26【保守対応】表示順選択時内部エラー対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xSortSQL
    
    afInsertDetailWork_detailLayer = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示順SQLを取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [表示順SQL]"
    xSql = xSql & " FROM [MNT_発注入力表示順] WITH(NOLOCK)"
    xSql = xSql & " WHERE [表示順CD] = ?"
    Call xParameterList.AddNumeric(aplngSortOrder, 2, 0)    '表示順CD, numeric(2, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertDetailWork_detailLayer(kensakuLoad_detailLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xSortSQL = xDBResult.FirstData
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afInsertDetailWork_detailLayer(kensakuLoad_detailLayer.asp)", "DATA_NONE:" & xSql)
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()

    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WH_発注入力更新ソフメリ対応_詳細入力] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[食材CD]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[表示時_実施日]"
    xSql = xSql & ",[表示時_食種名]"
    xSql = xSql & ",[表示時_提供時間CD]"
    xSql = xSql & ",[表示時_料理名]"
    xSql = xSql & ",[ID]"
    xSql = xSql & ",[発注量]"
    xSql = xSql & ",[実施日]"
    xSql = xSql & ",[食種名]"
    xSql = xSql & ",[提供時間CD]"
    xSql = xSql & ",[料理名]"
    xSql = xSql & ",[業者指示]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ワーク.[SESSIONID]"
    xSql = xSql & ",ワーク.[作成日時]"
    xSql = xSql & ",ワーク.[サーバー名]"
    xSql = xSql & ",ワーク.[納品日]"
    xSql = xSql & ",ワーク.[食材CD]"
    xSql = xSql & ",ワーク.[仕入先CD]"
    xSql = xSql & ",RANK() OVER (ORDER BY " & xSortSQL & ",ワーク.[提供時間CD],ワーク.[食種名],ワーク.[料理名],ワーク.[実施日]) - 1 AS [行番号]" 'kensakuLoad_meisai.aspのafGetWorkDataList()のxSortSQL以降と同じ並び順
    xSql = xSql & ",ワーク.[実施日] AS [表示時_実施日]"
    xSql = xSql & ",ワーク.[食種名] AS [表示時_食種名]"
    xSql = xSql & ",ワーク.[提供時間CD] AS [表示時_提供時間CD]"
    xSql = xSql & ",ワーク.[料理名] AS [表示時_料理名]"
    xSql = xSql & ",ワーク.[ID]"
    xSql = xSql & ",ワーク.[発注量]"
    xSql = xSql & ",ワーク.[実施日]"
    xSql = xSql & ",ワーク.[食種名]"
    xSql = xSql & ",ワーク.[提供時間CD]"
    xSql = xSql & ",ワーク.[料理名]"
    xSql = xSql & ",ワーク.[摘要文言] AS [業者指示]"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[食材CD]"
    xSql = xSql & ",[食材ｶﾅ名]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[ID]"
    xSql = xSql & ",[発注量]"
    xSql = xSql & ",[実施日]"
    xSql = xSql & ",[食種名]"
    xSql = xSql & ",[提供時間CD]"
    xSql = xSql & ",[料理名]"
    xSql = xSql & ",[摘要文言]"
    xSql = xSql & ",[大分類CD]"
    xSql = xSql & ",[中分類CD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[発注分類CD]"
    xSql = xSql & ",[優先順位]"
    xSql = xSql & " FROM [WH_発注入力更新ソフメリ対応] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [納品日] = ?"
    xSql = xSql & " AND [食材CD] = ?"
    xSql = xSql & " AND [仕入先CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apdateNouhinDate, 10)    '納品日, varchar(10)
    Call xParameterList.AddVarchar(apstrShokuzaiCd, 13)     '食材CD, varchar(13)
    Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)   '仕入先CD, numeric(8, 0)
    xSql = xSql & ") AS ワーク"
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertDetailWork_detailLayer(kensakuLoad_detailLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertDetailWork_detailLayer = True
    Case Else
        'SQL_NG
        afInsertDetailWork_detailLayer = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
    afInsertDetailWork_detailLayer = True
    
End Function


Function afUpdateWorkByDetailWork_detailLayer()
'************************************************************************
'*  関数名      : Function afUpdateWorkByDetailWork_detailLayer
'*  機能概要    : 登録ボタン押下時の処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.7.26  No.17_042  ソフメリ発注データ取込時のキー項目 by 力久
'*              : Rev 18.1.26【保守対応】表示順選択時内部エラー対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xlngRecordCnt
    Dim xcurHacchuAmount
    Dim xdateJisshiDate
    Dim xlngTeikyoTime
    Dim xstrEatingKind
    Dim xstrMenuName
    Dim xstrInstruction
    Dim xIdx
    
    afUpdateWorkByDetailWork_detailLayer = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    
    Set xParameterList = New ParameterList
    For xIdx = 0 To xlngRecordCnt - 1
        xcurHacchuAmount = apRequestDataMap.GetCur("detailLayer_curHacchuAmount_" & xIdx, 0)
        xdateJisshiDate  = apRequestDataMap.GetStr("detailLayer_JisshiDate_" & xIdx)
        xlngTeikyoTime   = apRequestDataMap.GetLng("detailLayer_lngTeikyoTime_" & xIdx, 0)
        xstrEatingKind   = apRequestDataMap.GetStr("detailLayer_strEatingKind_" & xIdx)
        xstrMenuName     = apRequestDataMap.GetStr("detailLayer_strMenuName_" & xIdx)
        xstrInstruction  = apRequestDataMap.GetStr("detailLayer_strInstruction_" & xIdx)
        
        'SQL文(画面の内容を反映)
        xSql = ""
        xSql = xSql & "MERGE [WH_発注入力更新ソフメリ対応_詳細入力] USING "
        xSql = xSql & "(SELECT"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[食材CD]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",? AS 行番号"
        Call xParameterList.AddNumeric(xIdx, 3, 0)           '行番号, numeric(3, 0)
        xSql = xSql & ",? AS 発注量"
        Call xParameterList.AddMoney(xcurHacchuAmount)       '発注量, money
        xSql = xSql & ",? AS 実施日"
        Call xParameterList.AddVarchar(xdateJisshiDate, 10)  '実施日, varchar(10)
        xSql = xSql & ",? AS 食種名"
        Call xParameterList.AddVarchar(xstrEatingKind, 30)   '食種名, varchar(30)
        xSql = xSql & ",? AS 提供時間CD"
        Call xParameterList.AddNumeric(xlngTeikyoTime, 8, 0) '提供時間CD, numeric(8, 0)
        xSql = xSql & ",? AS 料理名"
        Call xParameterList.AddVarchar(xstrMenuName, 60)     '料理名, varchar(60)
        xSql = xSql & ",? AS 業者指示"
        Call xParameterList.AddVarchar(xstrInstruction, 60)  '業者指示, varchar(60)
        xSql = xSql & " FROM [WH_発注入力更新ソフメリ対応_詳細入力]"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND [行番号] = 0"
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
        xSql = xSql & ") AS WORK"
        xSql = xSql & " ON [WH_発注入力更新ソフメリ対応_詳細入力].[SESSIONID] = WORK.SESSIONID"
        xSql = xSql & " AND [WH_発注入力更新ソフメリ対応_詳細入力].[作成日時] = WORK.作成日時"
        xSql = xSql & " AND [WH_発注入力更新ソフメリ対応_詳細入力].[サーバー名] = WORK.サーバー名"
        xSql = xSql & " AND [WH_発注入力更新ソフメリ対応_詳細入力].[行番号] = WORK.行番号"
        xSql = xSql & " WHEN MATCHED"
        xSql = xSql & " THEN"
        xSql = xSql & " UPDATE SET"
        xSql = xSql & " [発注量] = ISNULL(WORK.発注量, 0)"
        xSql = xSql & ",[実施日] = ISNULL(WORK.実施日, WORK.納品日)"
        xSql = xSql & ",[食種名] = ISNULL(WORK.食種名, '')"
        xSql = xSql & ",[提供時間CD] = ISNULL(WORK.提供時間CD, 0)"
        xSql = xSql & ",[料理名] = ISNULL(WORK.料理名, '')"
        xSql = xSql & ",[業者指示] = ISNULL(WORK.業者指示, '')"
        xSql = xSql & " WHEN NOT MATCHED AND (ISNULL(WORK.[発注量], 0) > 0)"
        xSql = xSql & " THEN"
        xSql = xSql & " INSERT "
        xSql = xSql & "([SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[食材CD]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[行番号]"
        xSql = xSql & ",[表示時_実施日]"
        xSql = xSql & ",[表示時_食種名]"
        xSql = xSql & ",[表示時_提供時間CD]"
        xSql = xSql & ",[表示時_料理名]"
        xSql = xSql & ",[ID]"
        xSql = xSql & ",[発注量]"
        xSql = xSql & ",[実施日]"
        xSql = xSql & ",[食種名]"
        xSql = xSql & ",[提供時間CD]"
        xSql = xSql & ",[料理名]"
        xSql = xSql & ",[業者指示]"
        xSql = xSql & ") VALUES "
        xSql = xSql & "(WORK.SESSIONID"
        xSql = xSql & ",WORK.作成日時"
        xSql = xSql & ",WORK.サーバー名"
        xSql = xSql & ",WORK.納品日"
        xSql = xSql & ",WORK.食材CD"
        xSql = xSql & ",WORK.仕入先CD"
        xSql = xSql & ",WORK.行番号"
        xSql = xSql & ",''"
        xSql = xSql & ",''"
        xSql = xSql & ",-1"
        xSql = xSql & ",''"
        xSql = xSql & ",'NEW'"
        xSql = xSql & ",WORK.発注量"
        xSql = xSql & ",WORK.実施日"
        xSql = xSql & ",WORK.食種名"
        xSql = xSql & ",WORK.提供時間CD"
        xSql = xSql & ",WORK.料理名"
        xSql = xSql & ",WORK.業者指示"
        xSql = xSql & ");"
        
        'MERGE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkByDetailWork_detailLayer(kensakuLoad_detailLayer.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
    Next
    
    'SQL文(重複チェック)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [食種名]"
    xSql = xSql & ",[提供時間CD]"
    xSql = xSql & ",[料理名]"
    xSql = xSql & ",[実施日]"
    xSql = xSql & ",COUNT(*) AS 件数"
    xSql = xSql & " FROM [WH_発注入力更新ソフメリ対応_詳細入力]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [食種名]"
    xSql = xSql & ",[提供時間CD]"
    xSql = xSql & ",[料理名]"
    xSql = xSql & ",[実施日]"
    xSql = xSql & " HAVING COUNT(*) > 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afUpdateWorkByDetailWork_detailLayer(kensakuLoad_detailLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'NG
        aplngResultCode = G_CON_RESULT_CODE_DUPLICATE
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        'OK
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文([WH_発注入力更新ソフメリ対応]に反映)
    xSql = ""
    xSql = xSql & "MERGE [WH_発注入力更新ソフメリ対応] USING "
    xSql = xSql & "(SELECT"
    xSql = xSql & " 詳細入力.[SESSIONID]"
    xSql = xSql & ",詳細入力.[作成日時]"
    xSql = xSql & ",詳細入力.[サーバー名]"
    xSql = xSql & ",WORKMAIN.[企業CD]"
    xSql = xSql & ",WORKMAIN.[店舗CD]"
    xSql = xSql & ",詳細入力.[納品日]"
    xSql = xSql & ",詳細入力.[食材CD]"
    xSql = xSql & ",WORKMAIN.[食材名]"
    xSql = xSql & ",WORKMAIN.[食材ｶﾅ名]"
    xSql = xSql & ",WORKMAIN.[規格]"
    xSql = xSql & ",WORKMAIN.[入数]"
    xSql = xSql & ",WORKMAIN.[発注締済量]"
    xSql = xSql & ",詳細入力.[ID]"
    xSql = xSql & ",0 AS [検索時発注量]"
    xSql = xSql & ",詳細入力.[発注量]"
    xSql = xSql & ",WORKMAIN.[発注量制限数]"
    xSql = xSql & ",WORKMAIN.[小数発注]"
    xSql = xSql & ",WORKMAIN.[発注単位]"
    xSql = xSql & ",WORKMAIN.[単価単位]"
    xSql = xSql & ",WORKMAIN.[発注単価]"
    xSql = xSql & ",WORKMAIN.[単価]"
    xSql = xSql & ",ROUND(ISNULL(詳細入力.[発注量], 0) * WORKMAIN.[入数] * WORKMAIN.[単価] + 0.49, 0) AS [金額]"
    xSql = xSql & ",詳細入力.[仕入先CD]"
    xSql = xSql & ",WORKMAIN.[仕入先名]"
    xSql = xSql & ",WORKMAIN.[営業所CD]"
    xSql = xSql & ",WORKMAIN.[大分類CD]"
    xSql = xSql & ",WORKMAIN.[大分類名]"
    xSql = xSql & ",WORKMAIN.[中分類CD]"
    xSql = xSql & ",WORKMAIN.[中分類名]"
    xSql = xSql & ",WORKMAIN.[発注分類CD]"
    xSql = xSql & ",WORKMAIN.[優先順位]"
    xSql = xSql & ",WORKMAIN.[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",WORKMAIN.[発注日]"
    xSql = xSql & ",詳細入力.[業者指示] AS [摘要文言]"
    xSql = xSql & ",WORKMAIN.[ﾕｰｻﾞID]"
    xSql = xSql & ",詳細入力.[実施日]"
    xSql = xSql & ",詳細入力.[食種名]"
    xSql = xSql & ",詳細入力.[提供時間CD]"
    xSql = xSql & ",ISNULL([MNT_提供時間].[提供時間名称], '') AS [提供時間名称]"
    xSql = xSql & ",詳細入力.[料理名]"
    xSql = xSql & ",WORKMAIN.[自社管理項目]"
    xSql = xSql & ",詳細入力.[行番号]"
    xSql = xSql & ",詳細入力.[表示時_実施日]"
    xSql = xSql & ",詳細入力.[表示時_食種名]"
    xSql = xSql & ",詳細入力.[表示時_提供時間CD]"
    xSql = xSql & ",詳細入力.[表示時_料理名]"
    xSql = xSql & " FROM [WH_発注入力更新ソフメリ対応_詳細入力] AS 詳細入力"
    xSql = xSql & " INNER JOIN [WH_発注入力更新ソフメリ対応_詳細入力] AS 結合用"
    xSql = xSql & " ON 結合用.[SESSIONID] = 詳細入力.[SESSIONID]"
    xSql = xSql & " AND 結合用.[作成日時] = 詳細入力.[作成日時]"
    xSql = xSql & " AND 結合用.[サーバー名] = 詳細入力.[サーバー名]"
    xSql = xSql & " AND 結合用.[行番号] = 0"
    xSql = xSql & " INNER JOIN [WH_発注入力更新ソフメリ対応] AS WORKMAIN"
    xSql = xSql & " ON WORKMAIN.[SESSIONID] = 結合用.[SESSIONID]"
    xSql = xSql & " AND WORKMAIN.[作成日時] = 結合用.[作成日時]"
    xSql = xSql & " AND WORKMAIN.[サーバー名] = 結合用.[サーバー名]"
    xSql = xSql & " AND WORKMAIN.[納品日] = 結合用.[納品日]"
    xSql = xSql & " AND WORKMAIN.[食材CD] = 結合用.[食材CD]"
    xSql = xSql & " AND WORKMAIN.[仕入先CD] = 結合用.[仕入先CD]"
    xSql = xSql & " AND WORKMAIN.[実施日] = 結合用.[表示時_実施日]"
    xSql = xSql & " AND WORKMAIN.[食種名] = 結合用.[表示時_食種名]"
    xSql = xSql & " AND WORKMAIN.[提供時間CD] = 結合用.[表示時_提供時間CD]"
    xSql = xSql & " AND WORKMAIN.[料理名] = 結合用.[表示時_料理名]"
    xSql = xSql & " LEFT JOIN [MNT_提供時間]"
    xSql = xSql & " ON [MNT_提供時間].[企業CD] = WORKMAIN.[企業CD]"
    xSql = xSql & " AND [MNT_提供時間].[提供時間CD] = 詳細入力.[提供時間CD]"
    xSql = xSql & " WHERE 詳細入力.[SESSIONID] = ?"
    xSql = xSql & " AND 詳細入力.[作成日時] = ?"
    xSql = xSql & " AND 詳細入力.[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & ") AS WORK"
    xSql = xSql & " ON [WH_発注入力更新ソフメリ対応].[SESSIONID] = WORK.[SESSIONID]"
    xSql = xSql & " AND [WH_発注入力更新ソフメリ対応].[作成日時] = WORK.[作成日時]"
    xSql = xSql & " AND [WH_発注入力更新ソフメリ対応].[サーバー名] = WORK.[サーバー名]"
    xSql = xSql & " AND [WH_発注入力更新ソフメリ対応].[納品日] = WORK.[納品日]"
    xSql = xSql & " AND [WH_発注入力更新ソフメリ対応].[食材CD] = WORK.[食材CD]"
    xSql = xSql & " AND [WH_発注入力更新ソフメリ対応].[仕入先CD] = WORK.[仕入先CD]"
    xSql = xSql & " AND [WH_発注入力更新ソフメリ対応].[実施日] = WORK.[表示時_実施日]"
    xSql = xSql & " AND [WH_発注入力更新ソフメリ対応].[食種名] = WORK.[表示時_食種名]"
    xSql = xSql & " AND [WH_発注入力更新ソフメリ対応].[提供時間CD] = WORK.[表示時_提供時間CD]"
    xSql = xSql & " AND [WH_発注入力更新ソフメリ対応].[料理名] = WORK.[表示時_料理名]"
    xSql = xSql & " WHEN MATCHED"
    xSql = xSql & " THEN"
    xSql = xSql & " UPDATE SET"
    xSql = xSql & " [発注量] = ISNULL(WORK.[発注量], 0)"
    xSql = xSql & ",[金額] = ISNULL(WORK.[金額], 0)"
    xSql = xSql & ",[実施日] = ISNULL(WORK.[実施日], '')"
    xSql = xSql & ",[食種名] = ISNULL(WORK.[食種名], '')"
    xSql = xSql & ",[提供時間CD] = ISNULL(WORK.[提供時間CD], 0)"
    xSql = xSql & ",[提供時間名称] = ISNULL(WORK.[提供時間名称], '')"
    xSql = xSql & ",[料理名] = ISNULL(WORK.[料理名], '')"
    xSql = xSql & ",[摘要文言] = ISNULL(WORK.[摘要文言], '')"
    xSql = xSql & ",[更新ﾌﾗｸﾞ] = CASE"
    xSql = xSql & " WHEN ISNULL(WORK.[発注量], 0) = [WH_発注入力更新ソフメリ対応].[検索時発注量]"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 1"
    xSql = xSql & " END"
    xSql = xSql & ",[摘要更新ﾌﾗｸﾞ] = CASE"
    xSql = xSql & " WHEN ISNULL(WORK.[実施日], '') = [WH_発注入力更新ソフメリ対応].[検索時実施日]"
    xSql = xSql & " AND ISNULL(WORK.[食種名], '') = [WH_発注入力更新ソフメリ対応].[検索時食種名]"
    xSql = xSql & " AND ISNULL(WORK.[提供時間CD], 0) = [WH_発注入力更新ソフメリ対応].[検索時提供時間CD]"
    xSql = xSql & " AND ISNULL(WORK.[料理名], '') = [WH_発注入力更新ソフメリ対応].[検索時料理名]"
    xSql = xSql & " AND ISNULL(WORK.[摘要文言], '') = [WH_発注入力更新ソフメリ対応].[検索時摘要文言]"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 1"
    xSql = xSql & " END"
    xSql = xSql & " WHEN NOT MATCHED AND (ISNULL(WORK.[発注量], 0) > 0)"
    xSql = xSql & " THEN"
    xSql = xSql & " INSERT "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[食材CD]"
    xSql = xSql & ",[食材名]"
    xSql = xSql & ",[食材ｶﾅ名]"
    xSql = xSql & ",[規格]"
    xSql = xSql & ",[入数]"
    xSql = xSql & ",[発注締済量]"
    xSql = xSql & ",[ID]"
    xSql = xSql & ",[検索時発注量]"
    xSql = xSql & ",[発注量]"
    xSql = xSql & ",[発注量制限数]"
    xSql = xSql & ",[小数発注]"
    xSql = xSql & ",[発注単位]"
    xSql = xSql & ",[単価単位]"
    xSql = xSql & ",[発注単価]"
    xSql = xSql & ",[単価]"
    xSql = xSql & ",[金額]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[大分類CD]"
    xSql = xSql & ",[大分類名]"
    xSql = xSql & ",[中分類CD]"
    xSql = xSql & ",[中分類名]"
    xSql = xSql & ",[発注分類CD]"
    xSql = xSql & ",[優先順位]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[摘要文言]"
    xSql = xSql & ",[更新ﾌﾗｸﾞ]"
    xSql = xSql & ",[摘要更新ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[実施日]"
    xSql = xSql & ",[食種名]"
    xSql = xSql & ",[提供時間CD]"
    xSql = xSql & ",[提供時間名称]"
    xSql = xSql & ",[料理名]"
    xSql = xSql & ",[自社管理項目]"
    xSql = xSql & ") VALUES "
    xSql = xSql & "(WORK.[SESSIONID]"
    xSql = xSql & ",WORK.[作成日時]"
    xSql = xSql & ",WORK.[サーバー名]"
    xSql = xSql & ",WORK.[企業CD]"
    xSql = xSql & ",WORK.[店舗CD]"
    xSql = xSql & ",WORK.[納品日]"
    xSql = xSql & ",WORK.[食材CD]"
    xSql = xSql & ",WORK.[食材名]"
    xSql = xSql & ",WORK.[食材ｶﾅ名]"
    xSql = xSql & ",WORK.[規格]"
    xSql = xSql & ",WORK.[入数]"
    xSql = xSql & ",WORK.[発注締済量]"
    xSql = xSql & ",WORK.[ID]"
    xSql = xSql & ",WORK.[検索時発注量]"
    xSql = xSql & ",WORK.[発注量]"
    xSql = xSql & ",WORK.[発注量制限数]"
    xSql = xSql & ",WORK.[小数発注]"
    xSql = xSql & ",WORK.[発注単位]"
    xSql = xSql & ",WORK.[単価単位]"
    xSql = xSql & ",WORK.[発注単価]"
    xSql = xSql & ",WORK.[単価]"
    xSql = xSql & ",WORK.[金額]"
    xSql = xSql & ",WORK.[仕入先CD]"
    xSql = xSql & ",WORK.[仕入先名]"
    xSql = xSql & ",WORK.[営業所CD]"
    xSql = xSql & ",WORK.[大分類CD]"
    xSql = xSql & ",WORK.[大分類名]"
    xSql = xSql & ",WORK.[中分類CD]"
    xSql = xSql & ",WORK.[中分類名]"
    xSql = xSql & ",WORK.[発注分類CD]"
    xSql = xSql & ",WORK.[優先順位]"
    xSql = xSql & ",WORK.[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",WORK.[発注日]"
    xSql = xSql & ",WORK.[摘要文言]"
    xSql = xSql & ",CASE"
    xSql = xSql & " WHEN ISNULL(WORK.[発注量], 0) = 0"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 1"
    xSql = xSql & " END"
    xSql = xSql & ",CASE"
    xSql = xSql & " WHEN ISNULL(WORK.[実施日], '') = ''"
    xSql = xSql & " AND ISNULL(WORK.[食種名], '') = ''"
    xSql = xSql & " AND ISNULL(WORK.[提供時間CD], 0) = 0"
    xSql = xSql & " AND ISNULL(WORK.[料理名], '') = ''"
    xSql = xSql & " AND ISNULL(WORK.[摘要文言], '') = ''"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 1"
    xSql = xSql & " END"
    xSql = xSql & ",WORK.[ﾕｰｻﾞID]"
    xSql = xSql & ",WORK.[実施日]"
    xSql = xSql & ",WORK.[食種名]"
    xSql = xSql & ",WORK.[提供時間CD]"
    xSql = xSql & ",WORK.[提供時間名称]"
    xSql = xSql & ",WORK.[料理名]"
    xSql = xSql & ",WORK.[自社管理項目]"
    xSql = xSql & ");"
    
    'MERGE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkByDetailWork_detailLayer(kensakuLoad_detailLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateWorkByDetailWork_detailLayer = True
    
End Function


Function afGetDetailWorkDataList_detailLayer()
'************************************************************************
'*  関数名      : Function afGetDetailWorkDataList_detailLayer
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetDetailWorkDataList_detailLayer = False
    
    Set xParameterList = New ParameterList
    'SQL文(食材情報を取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1"
    xSql = xSql & " [食材CD]"
    xSql = xSql & ",[食材名]"
    xSql = xSql & ",[発注単価]"
    xSql = xSql & ",[発注量制限数]"
    xSql = xSql & ",[小数発注]"
    xSql = xSql & " FROM [WH_発注入力更新ソフメリ対応] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [食材CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apstrShokuzaiCd, 13)     '食材CD, varchar(13)
    
    Set apShokuzaiInfoDBResult = cfSelectArrayData(xSql, xParameterList, "afGetDetailWorkDataList_detailLayer(kensakuLoad_detailLayer.asp)")
    Select Case apShokuzaiInfoDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If apShokuzaiInfoDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文(提供時間リストの取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [提供時間CD]"
    xSql = xSql & ",[提供時間名称]"
    xSql = xSql & " FROM [MNT_提供時間] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] IN (0, ?)"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [企業CD] DESC"
    xSql = xSql & ",[提供時間CD]"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
    
    Set apTeikyoTimeDBResult = cfSelectArrayData(xSql, xParameterList, "afGetDetailWorkDataList_detailLayer(kensakuLoad_detailLayer.asp)")
    Select Case apTeikyoTimeDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apTeikyoTimeDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文(画面表示用データを取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [行番号]"       '0
    xSql = xSql & ",[ID]"           '1
    xSql = xSql & ",[発注量]"       '2
    xSql = xSql & ",[実施日]"       '3
    xSql = xSql & ",[提供時間CD]"   '4
    xSql = xSql & ",[食種名]"       '5
    xSql = xSql & ",[料理名]"       '6
    xSql = xSql & ",[業者指示]"     '7
    xSql = xSql & " FROM [WH_発注入力更新ソフメリ対応_詳細入力] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [行番号]"
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_detailLayer.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetWorkDataList(kensakuLoad_detailLayer.asp)", "NO_DATA:" & xSql)
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetDetailWorkDataList_detailLayer = True
    
End Function


Sub asCreateHtml_detailLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_detailLayer()
'*  機能概要    : 詳細入力レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.7.7 【保守対応】発注数量が0.5以下の場合に空白で表示されてしまう不具合修正(help-1249) by 末永
'************************************************************************
    'apShokuzaiInfoDBResult
    Const X_IDX_SHOKUZAI_CD         = 0 '食材CD
    Const X_IDX_SHOKUZAI_NAME       = 1 '食材名
    Const X_IDX_HACCHU_TANKA        = 2 '発注単価
    Const X_IDX_HACCHU_LIMIT_AMOUNT = 3 '発注量制限数
    Const X_IDX_DECIMAL_HACCHU      = 4 '小数発注
    'apMeisaiDBResult
    Const X_IDX_ROW_NUMBER          = 0 '行番号
    Const X_IDX_ID                  = 1 'ID
    Const X_IDX_HACCHU_AMOUNT       = 2 '発注量
    Const X_IDX_JISSHI_DATE         = 3 '実施日
    Const X_IDX_TEIKYO_TIME_CD      = 4 '提供時間CD
    Const X_IDX_EATING_KIND         = 5 '食種名
    Const X_IDX_MENU_NAME           = 6 '料理名
    Const X_IDX_INSTRUCTION         = 7 '業者指示
    Dim xTotalAmount
    Dim xIdx
    
    xTotalAmount = 0
    For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl, 2)
        xTotalAmount = xTotalAmount + cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_AMOUNT, xIdx), 0)
    Next
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div class="divKensakuFrame" style="height:auto; width:930px">
    <div class="clearfix" style="margin: 5px">
        <div class="left">食材：<% cwStr(apShokuzaiInfoDBResult.RecordTbl(X_IDX_SHOKUZAI_NAME, 0)) %></div>
        <div class="left" style="margin-left:20px;">合計数量：<span id="detailLayer_lngTotalAmount"><% cwStr(xTotalAmount) %></span></div>
    </div>
    <table class="tbl_radius tbl_shadow tbl_border">
    <tbody id="tbodyMeisai_detailLayer">
    <tr>
        <td class="cell_header cell_center meisai_HacchuAmount">
            発注量
        </td>
        <td class="cell_header cell_center meisai_JisshiDate">
            実施日
        </td>
        <td class="cell_header cell_center meisai_TeikyoTime">
            提供時間
        </td>
        <td class="cell_header cell_center meisai_EatingKind">
            食種
        </td>
        <td class="cell_header cell_center meisai_MenuName">
            料理名
        </td>
        <td class="cell_header cell_center meisai_Instruction">
            業者指示
        </td>
    </tr>
    <%
    '明細表の明細行（スクロール）
    For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl, 2)
        Call asCreateHtml_detailLayer_TableField(xIdx, _
                                                 cfIIf(cfTryCCur(apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_AMOUNT, xIdx), 0) = 0, "", apMeisaiDBResult.RecordTbl(X_IDX_HACCHU_AMOUNT, xIdx)), _
                                                 apMeisaiDBResult.RecordTbl(X_IDX_JISSHI_DATE, xIdx), _
                                                 apMeisaiDBResult.RecordTbl(X_IDX_TEIKYO_TIME_CD, xIdx), _
                                                 apMeisaiDBResult.RecordTbl(X_IDX_EATING_KIND, xIdx), _
                                                 apMeisaiDBResult.RecordTbl(X_IDX_MENU_NAME, xIdx), _
                                                 apMeisaiDBResult.RecordTbl(X_IDX_INSTRUCTION, xIdx))
    Next
    %>
    </tbody>
    </table>
    <div class="clearfix" style="margin: 10px; padding: 0px 150px;">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_ADD_ROW) %>" name="imgDetailLayer_AddRow" class="img_button img_left" alt="行追加" title="行追加" style="margin: 15px 0px;" id="imgDetailLayer_AddRow" />
        <span id="idDetailLayer_AddRowLimit" class="forMessage nodisp left">一度に追加できる行は10行までです</span>
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_INSERT) %>" name="imgDetailLayer_Insert" class="img_button img_right" alt="登録" title="登録" />
    </div>
</div>
<input type="hidden" id="detailLayer_RecordCnt"     value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="detailLayer_ShokuzaiCd"    value="<% cwStr(apShokuzaiInfoDBResult.RecordTbl(X_IDX_SHOKUZAI_CD, 0)) %>" />
<input type="hidden" id="detailLayer_HacchuTanka"   value="<% cwStr(apShokuzaiInfoDBResult.RecordTbl(X_IDX_HACCHU_TANKA, 0)) %>" />
<input type="hidden" id="detailLayer_LimitAmount"   value="<% cwStr(apShokuzaiInfoDBResult.RecordTbl(X_IDX_HACCHU_LIMIT_AMOUNT, 0)) %>" />
<input type="hidden" id="detailLayer_DecimalHacchu" value="<% cwStr(apShokuzaiInfoDBResult.RecordTbl(X_IDX_DECIMAL_HACCHU, 0)) %>" />
<input type="hidden" id="detailLayer_Result"        value="<% cwStr(aplngResultCode) %>" />
<% '行追加用のベース記載' %>
<table class="nodisp">
<tbody id="tbodyBase_AddRow">
<tr>
    <td class="cell_field cell_center meisai_HacchuAmount">
        <input type="text" class="id_detailLayer_curHacchuAmount txtNum8 txt_100per detailLayer_curHacchuAmount"
         maxlength="<% cwStr(cfIIf(CLng(apShokuzaiInfoDBResult.RecordTbl(X_IDX_DECIMAL_HACCHU, 0)) = 1, 9, 7)) %>"
         value="" />
    </td>
    <td class="cell_field cell_right meisai_JisshiDate">
        <span class="id_detailLayer_idJisshiDate"></span>
        <input type="hidden" class="id_detailLayer_JisshiDate_Y" aspitdate="true" value="" />
        <input type="hidden" class="id_detailLayer_JisshiDate_M" aspitdate="true" value="" />
        <input type="hidden" class="id_detailLayer_JisshiDate_D" aspitdate="true" value="" />
        <img name="imgDetailLayer_JisshiDate_Calender" class="id_imgDetailLayer_JisshiDate_Calender point imgCalender img_button"
         src="<% cwStr(G_CON_IMG_CALENDER) %>" alt="カレンダー" title="カレンダーを表示します" />
    </td>
    <td class="cell_field cell_center meisai_TeikyoTime">
        <select class="id_detailLayer_lngTeikyoTime sel_100per">
        <% Call csMakeTblList3(apTeikyoTimeDBResult.RecordTbl, apTeikyoTimeDBResult.RecordCnt, 0, 1, "0", "0", "無し") %>
        </select>
    </td>
    <td class="cell_field cell_center meisai_EatingKind">
        <input type="text" class="id_detailLayer_strEatingKind txt_100per"
         maxlength="30"
         value="" />
    </td>
    <td class="cell_field cell_center meisai_MenuName">
        <input type="text" class="id_detailLayer_strMenuName txt_100per"
         maxlength="60"
         value="" />
    </td>
    <td class="cell_field cell_center meisai_Instruction">
        <input type="text" class="id_detailLayer_strInstruction txt_100per"
         maxlength="40"
         value="" />
    </td>
</tr>
</tbody>
</table>
<%
End Sub


Sub asCreateHtml_detailLayer_TableField(ByVal vIdx, ByVal vHacchuAmount, ByVal vJisshiDate, ByVal vTeikyoTimeCd, ByVal vEatingKind, ByVal vMenuName, ByVal vInstruction)
'************************************************************************
'*  関数名      : Sub asCreateHtml_detailLayer_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx            : インデックス
'*              : ByVal vHacchuAmount   : 発注量
'*              : ByVal vJisshiDate     : 実施日
'*              : ByVal vTeikyoTimeCd   : 提供時間CD
'*              : ByVal vEatingKind     : 食種名
'*              : ByVal vMenuName       : 料理名
'*              : ByVal vInstruction    : 業者指示
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Const X_IDX_DECIMAL_HACCHU      = 3  '小数発注
%>
<tr>
    <td class="cell_field cell_center meisai_HacchuAmount">
        <input type="text" id="detailLayer_curHacchuAmount_<% cwStr(vIdx) %>" class="txtNum8 txt_100per detailLayer_curHacchuAmount"
         maxlength="<% cwStr(cfIIf(CLng(apShokuzaiInfoDBResult.RecordTbl(X_IDX_DECIMAL_HACCHU, 0)) = 1, 9, 7)) %>"
         value="<% cwStr(vHacchuAmount) %>" />
    </td>
    <td class="cell_field cell_right meisai_JisshiDate">
        <span id="detailLayer_idJisshiDate_<% cwStr(vIdx) %>"><% cwStr(Right(vJisshiDate, 5)) %></span>
        <input type="hidden" id="detailLayer_JisshiDate_<% cwStr(vIdx) %>_Y" aspitdate="true" value="<% cwStr(cfYear(vJisshiDate)) %>" />
        <input type="hidden" id="detailLayer_JisshiDate_<% cwStr(vIdx) %>_M" aspitdate="true" value="<% cwStr(cfMonth(vJisshiDate)) %>" />
        <input type="hidden" id="detailLayer_JisshiDate_<% cwStr(vIdx) %>_D" aspitdate="true" value="<% cwStr(cfDay(vJisshiDate)) %>" />
        <img name="imgDetailLayer_JisshiDate_Calender" id="imgDetailLayer_JisshiDate_Calender_<% cwStr(vIdx) %>"
         src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
    </td>
    <td class="cell_field cell_center meisai_TeikyoTime">
        <select id="detailLayer_lngTeikyoTime_<% cwStr(vIdx) %>" class="sel_100per">
        <% Call csMakeTblList3(apTeikyoTimeDBResult.RecordTbl, apTeikyoTimeDBResult.RecordCnt, 0, 1, vTeikyoTimeCd, "0", "無し") %>
        </select>
    </td>
    <td class="cell_field cell_center meisai_EatingKind">
        <input type="text" id="detailLayer_strEatingKind_<% cwStr(vIdx) %>" class="txt_100per"
         maxlength="30"
         value="<% cwStr(vEatingKind) %>" />
    </td>
    <td class="cell_field cell_center meisai_MenuName">
        <input type="text" id="detailLayer_strMenuName_<% cwStr(vIdx) %>" class="txt_100per"
         maxlength="70"
         value="<% cwStr(vMenuName) %>" />
    </td>
    <td class="cell_field cell_center meisai_Instruction">
        <input type="text" id="detailLayer_strInstruction_<% cwStr(vIdx) %>" class="txt_100per"
         maxlength="40"
         value="<% cwStr(vInstruction) %>" />
    </td>
</tr>
<%
End Sub


Sub asCreateResultHtml_detailLayer()
'************************************************************************
'*  関数名      : Sub asCreateResultHtml_detailLayer()
'*  機能概要    : 登録処理結果のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
%>
<input type="hidden" id="detailLayer_Result" value="<% cwStr(aplngResultCode) %>" />
<%
    If aplngResultCode <> G_CON_RESULT_CODE_SUCCESSFUL Then
%>
<div class="messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" style="width:800px; text-align:center;">
        <% Response.Write afGetMessage(aplngResultCode) %>
    </div>
</div>
<%
    End If
End Sub
%>
