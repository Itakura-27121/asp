<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tjr350/include_ajax.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensakuAjax_SearchExecuteFromLayer.asp
'*  機能概要    : プレビュー/ダウンロード実行処理
'*  備考        : 検索実行履歴レイヤ・履歴確認/条件変更レイヤからの実行処理
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
Dim apintKoumokuSelectCnt       '全出力項目リスト件数
Dim apstrShoriId                '処理ID
Dim apstrRirekiId               '履歴ID
Dim apstrMessage
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.Status = "error"
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrSessionId          = Session.SessionID
    apstrWorkCreateDate     = cfSetDatetime()
    apstrServerName         = cfGetServerName()
    apstrRirekiId           = apRequestDataMap.GetLng("strRirekiId",0)

    aplngFormatPage       = apRequestDataMap.GetLng("hidFormatPage",P_CON_FORMAT_PAGE_PAGENUM_AND_ALLPAGENUM)
    aplngFormatDate       = apRequestDataMap.GetLng("hidFormatDate",P_CON_FORMAT_DATE_NENGAPPI)
    aplngFormatTime       = apRequestDataMap.GetLng("hidFormatTime",P_CON_FORMAT_TIME_HH24MM)

    aplngOutputExtensionKubun = apRequestDataMap.GetLng("lngOutputExtensionKubun",P_CON_OUTPUT_EXTENSION_KUBUN_PDF)
    aplngShoriKubun           = apRequestDataMap.GetLng("lngShoriKubun",P_CON_SHORI_KUBUN_ZENKEN)

    aplngHistoryCreateFlg = apRequestDataMap.GetLng("lngHistoryCreateFlg",P_CON_CREATE_HISTORY_OFF)
    aplngNextWeekFlg      = apRequestDataMap.GetLng("lngNextWeekFlg",P_CON_CREATE_HISTORY_NEXT_WEEK_OFF)

    aplngSabunOutput          = apRequestDataMap.GetLng("lngSabunOutput",P_CON_SABUN_OUTPUT_ALL)
    apstrSabunRirekiId = 0

    apstrMessage = ""    
    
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
        apstrMessage = MSG_ERR001
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{""strMessage"" : """ & apstrMessage & """"
    Response.Write ",""strShoriId"" : """ & apstrShoriId & """"
    Response.Write "}"
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xIsFirst
    Dim xIdx
 
    If aplngHistoryCreateFlg = P_CON_CREATE_HISTORY_ON Then
        '--------------------------------------------------
        ' 検索条件等を履歴ログテーブルに登録
        '     ・[L_受注予定検索実行履歴]
        '     ・[L_受注予定検索実行履歴_検索条件]
        '     ・[L_受注予定検索実行履歴_入力コード]
        '--------------------------------------------------
        If Not afInsertHistoryDataFromDB(apstrRirekiId) Then
            apstrMessage = MSG_ERR001
            Exit Sub
        End If
    End If

    '--------------------------------------------------
    ' 検索の実行状況について実行ログテーブルへ登録
    '     ・[L_受注予定出力ログ]
    '--------------------------------------------------
    If Not afInsertLogTable(apstrSessionId,apstrWorkCreateDate,apstrServerName,aplngShoriKubun,aplngOutputExtensionKubun,apstrRirekiId,apstrShoriId) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    '--------------------------------------------------
    ' バッチ処理EXEを実行
    '--------------------------------------------------
    If Not afExecuteBatch(apstrShoriId) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    
End Sub


Function afInsertHistoryDataFromDB(ByRef rstrRegistRirekiId)
'************************************************************************
'*  関数名      : Function afInsertHistoryDataFromDB
'*  機能概要    : 入力された検索条件のワークテーブル登録処理(DB-->DB:複写)
'*  引数        : rstrRegistRirekiId : 発行履歴ID(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xParameterList
    Dim xSql
    Dim xResultCode
    Dim xRcdCount
    Dim xIdx
    Dim xSelChiku
	Dim xTemp
	    	
	afInsertHistoryDataFromDB = False

    '差分履歴IDへ対象の履歴IDをセットする
    apstrSabunRirekiId = rstrRegistRirekiId
    
    '[L_受注予定検索実行履歴]の登録
    If Not afInsertHistoryDataFromDB_Main(rstrRegistRirekiId) Then
        Exit Function
    End If
    
    '[L_受注予定検索実行履歴_検索条件]の登録
    If Not afInsertHistoryDataFromDB_KensakuJoken(rstrRegistRirekiId) Then
        Exit Function
    End If
    
    '[L_受注予定検索実行履歴_入力コード]の登録
    If Not afInsertHistoryDataFromDB_InputCode(rstrRegistRirekiId) Then
        Exit Function
    End If

	afInsertHistoryDataFromDB = True
	
End Function


Function afInsertHistoryDataFromDB_Main(ByRef rstrRirekiId)
'************************************************************************
'*  関数名      : Function afInsertHistoryDataFromDB_Main
'*  機能概要    : L_受注予定検索実行履歴への登録処理（差分履歴IDの履歴から複写）
'*  引数        : rstrRirekiId : 発行履歴ID(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xRcdCount

    afInsertHistoryDataFromDB_Main = False

	'L_受注予定検索実行履歴 登録処理
	Set xParameterList = New ParameterList
	xSql = ""
    
    xSql = xSql & "INSERT INTO [L_受注予定検索実行履歴] ( "
    xSql = xSql & "    [検索実行ﾕｰｻﾞ仕入先CD] "
    xSql = xSql & "  , [検索実行ﾕｰｻﾞ営業所CD] "
    xSql = xSql & "  , [検索実行ﾕｰｻﾞID] "
    xSql = xSql & "  , [作成日時] "
    xSql = xSql & "  , [納品日From] "
    xSql = xSql & "  , [企業CD] "
    xSql = xSql & "  , [企業名称] "
    xSql = xSql & "  , [表示条件] "
    xSql = xSql & "  , [出力区分] "
    xSql = xSql & "  , [表示単位] "
    xSql = xSql & "  , [差分出力] "
    xSql = xSql & "  , [食材コード区分] "
    xSql = xSql & "  , [食材コードFrom] "
    xSql = xSql & "  , [食材コードTo] "
    xSql = xSql & "  , [食材名称] "
    xSql = xSql & "  , [配送ルートグループ] "
    xSql = xSql & "  , [配送ルート] "
    xSql = xSql & "  , [仕分グループ] "
    xSql = xSql & "  , [配送パターン] "
    xSql = xSql & "  , [改ページ区分] "
    xSql = xSql & "  , [差分履歴ID] "
    xSql = xSql & "  , [削除ﾌﾗｸﾞ] "
    xSql = xSql & ") "   
    xSql = xSql & "SELECT "
    xSql = xSql & "    [検索実行ﾕｰｻﾞ仕入先CD] "
    xSql = xSql & "  , [検索実行ﾕｰｻﾞ営業所CD] "
    xSql = xSql & "  , [検索実行ﾕｰｻﾞID] "
    xSql = xSql & "  , ? AS [作成日時] "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '<作成日時, varchar(19)>
    If aplngNextWeekFlg = P_CON_CREATE_HISTORY_NEXT_WEEK_OFF Then
        xSql = xSql & "  , [納品日From] "
    Else
        '翌週をﾌﾟﾚﾋﾞｭｰ/ﾀﾞｳﾝﾛｰﾄﾞをクリックされている場合は納品日Fromを1週間後にシフトさせ登録
        xSql = xSql & "  , CONVERT(varchar,DATEADD(WEEK,1,[納品日From]),111) "
    End If
    xSql = xSql & "  , [企業CD] "
    xSql = xSql & "  , [企業名称] "
    xSql = xSql & "  , [表示条件] "
    xSql = xSql & "  , [出力区分] "
    xSql = xSql & "  , [表示単位] "
    '差分出力に関しては差分履歴IDから引き継がず、画面からの引継値をセットする（「PDFで出力する(縦型出力)」クリック時の場合に値が変わるため）
    xSql = xSql & "  , ? AS [差分出力] "
    Call xParameterList.AddNumeric(aplngSabunOutput, 1, 0)	                        '<差分出力, numeric(1,0)>"
    xSql = xSql & "  , [食材コード区分] "
    xSql = xSql & "  , [食材コードFrom] "
    xSql = xSql & "  , [食材コードTo] "
    xSql = xSql & "  , [食材名称] "
    xSql = xSql & "  , [配送ルートグループ] "
    xSql = xSql & "  , [配送ルート] "
    xSql = xSql & "  , [仕分グループ] "
    xSql = xSql & "  , [配送パターン] "
    xSql = xSql & "  , [改ページ区分] "
    xSql = xSql & "  , ? AS [差分履歴ID] "
    Call xParameterList.AddNumeric(apstrSabunRirekiId, 32, 0)	                    '<差分履歴ID, numeric(32,0)>"
    xSql = xSql & "  , [削除ﾌﾗｸﾞ] "
    xSql = xSql & " FROM [L_受注予定検索実行履歴] "
    xSql = xSql & " WHERE [履歴ID] = ? "
    Call xParameterList.AddNumeric(apstrSabunRirekiId, 32, 0)	                    '<差分履歴ID, numeric(32,0)>"
    
    'INSERT実行
    xDBResult = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertHistoryDataFromDB_Main(kensakuAjax_SearchExecuteFromLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xDBResult
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xDBResult) Then
        Else
        End If
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End Select
    xParameterList.Clear()


    'SQL文(IDの取得)
    xSql = "SELECT"
    xSql = xSql & " @@IDENTITY"
    xSql = xSql & " FROM [L_受注予定検索実行履歴]"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertHistoryDataFromDB_Main(kensakuAjax_SearchExecuteFromLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrRirekiId = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing  

    afInsertHistoryDataFromDB_Main = True

End Function


Function afInsertHistoryDataFromDB_KensakuJoken(ByVal vstrRirekiId)
'************************************************************************
'*  関数名      : Function afInsertHistoryDataFromDB_KensakuJoken
'*  機能概要    : L_受注予定検索実行履歴_検索条件への登録処理（差分履歴IDの履歴から複写）
'*  引数        : vstrRirekiId : 履歴ID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xRcdCount
    Dim xSabunOutputText

    afInsertHistoryDataFromDB_KensakuJoken = False

    '「PDFで出力する(縦型出力)」クリック時の場合は、差分出力が「差分のある食材のみを出力」に変わるため、差分出力は差分履歴IDから引き継がず、ajaxの引継値から判断する
    Select Case aplngSabunOutput
    Case P_CON_SABUN_OUTPUT_ALL
        xSabunOutputText = "'全件を出力し差分を合計欄に出力'"
    Case ELSE
        xSabunOutputText = "'差分のある食材のみを出力'"
    End Select

	'L_受注予定検索実行履歴_検索条件 登録処理
	Set xParameterList = New ParameterList
	xSql = ""
    
    xSql = xSql & "INSERT INTO [L_受注予定検索実行履歴_検索条件] "
    xSql = xSql & " (  [履歴ID] "
    xSql = xSql & "  , [表示ID] "
    xSql = xSql & "  , [検索条件名] "
    xSql = xSql & "  , [検索条件値] "
    xSql = xSql & "  , [作成日時] "
    xSql = xSql & " ) "
    xSql = xSql & " SELECT "
    xSql = xSql & "    ? AS [履歴ID] "
    Call xParameterList.AddNumeric(vstrRirekiId, 32, 0)	                    '<発行履歴ID, numeric(32,0)>"
    xSql = xSql & "  , [表示ID] "
    xSql = xSql & "  , [検索条件名] "
    xSql = xSql & "  , CASE WHEN [表示ID] <> " & P_CON_HYOJI_ID_SABUN_OUTPUT
    xSql = xSql & "         THEN [検索条件値] "
    xSql = xSql & "         ELSE ? END AS [検索条件値]"
    Call xParameterList.AddVarchar(xSabunOutputText, 100)	                '<検索条件値, varchar(100)>"
    xSql = xSql & "  , ? AS [作成日時] "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '<作成日時, varchar(19)>
    xSql = xSql & "FROM [L_受注予定検索実行履歴_検索条件] "
    xSql = xSql & "WHERE [履歴ID] = ? "
    Call xParameterList.AddNumeric(apstrSabunRirekiId, 32, 0)	            '<差分履歴ID, numeric(32,0)>"

    'INSERT実行
    xDBResult = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertHistoryDataFromDB_KensakuJoken(kensakuAjax_SearchExecuteFromLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xDBResult
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xDBResult) Then
        Else
        End If
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End Select
    xParameterList.Clear()

    Set xParameterList = Nothing  

    afInsertHistoryDataFromDB_KensakuJoken = True

End Function


Function afInsertHistoryDataFromDB_InputCode(ByVal vstrRirekiId)
'************************************************************************
'*  関数名      : Function afInsertHistoryDataFromDB_InputCode
'*  機能概要    : L_受注予定検索実行履歴_入力コードへの登録処理（差分履歴IDの履歴から複写）
'*  引数        : vstrRirekiId : 履歴ID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xarrInputCode
    Dim xDBResult
    Dim xParameterList

    afInsertHistoryDataFromDB_InputCode = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "INSERT INTO [L_受注予定検索実行履歴_検索条件_入力コード] "
    xSql = xSql & " ( [履歴ID]"
    xSql = xSql & "  ,[入力コード]"
    xSql = xSql & " )  "
    xSql = xSql & " SELECT "
    xSql = xSql & "  ? AS [履歴ID]"
    Call xParameterList.AddNumeric(vstrRirekiId, 32, 0)	                    '<発行履歴ID, numeric(32,0)>"
    xSql = xSql & " ,[入力コード]"
    xSql = xSql & " FROM [L_受注予定検索実行履歴_検索条件_入力コード]  "
    xSql = xSql & " WHERE 履歴ID = ? "
    Call xParameterList.AddNumeric(apstrSabunRirekiId, 32, 0)	            '<差分履歴ID, numeric(32,0)>"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertHistoryDataFromDB_InputCode(kensakuAjax_SearchExecuteFromLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afInsertHistoryDataFromDB_InputCode = True

End Function

%>
