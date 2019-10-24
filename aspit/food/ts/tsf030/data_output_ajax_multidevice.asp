<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf030/const.asp"-->


<%
'************************************************************************
'*  ファイル名  : data_output_ajax_multidevice.asp
'*  機能概要    : データ出力レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng
'*              :              "Response.Status"は問題あったので排除 by 吉村
'*              : Rev.16.5.19  No.16_007 ホンダ開発 仕入実績ＤＬの部分を改修 by 吉村
'*              : Rev.17.4.27 No.17_013 タイムアウト・内部エラー改善  by 西野
'************************************************************************
	'■変数宣言
	Dim xShoriRate
	Dim objBASP
	Dim xstrCreateDate
	Dim xPatternCd
	Dim aplngResultCode             '結果コード
	Dim apstrShoriId                '処理ID
	aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfValidateSessionConnection()) Then
		Response.End
	End If
	
	'POSTされた値を取得
	apstrLogName = cfRequestToCStr("strLogName")
	xPatternCd = cfRequestToCLng("intPatternCd", 0)
	agstrLogName = apstrLogName
	agblnDebugMode = apblnConst_DebugMode
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
		
    'ダウンロード処理中確認チェック
    If afChkDownloadNow() Then
        '--------------------------------------------------
        ' [L_ダウンロードログF]へ登録
        '--------------------------------------------------
        If Not afInsertLogTable(apstrShoriId) Then
            'エラー
        End If
    End If
        
    '--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	'--------------------------------------------------
	' EXE処理
	'--------------------------------------------------
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        If afExecute_TSP180(apstrShoriId) Then
            'aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
        End If
    End If

    '--------------------------------------------------
    ' 完了待ち合わせ
    '--------------------------------------------------
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        If cfConnectDatabase = False Then
            Response.End
        End If
        Set objBASP = Server.CreateObject("BASP21")
        xShoriRate = afGetShoriRate()
        Do Until xShoriRate >= 100
            objBASP.sleep 5
            xShoriRate = afGetShoriRate()
        Loop
        Call cfCloseDatabase
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        xShoriRate = 996
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        xShoriRate = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
    Case Else
        xShoriRate = 999
    End Select
    
    '--------------------------------------------------
    ' 処理率出力
    '--------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="download_Check_Status" value="<% = xShoriRate %>">
<%

Function afChkDownloadNow()
'************************************************************************
'*  関数名      : Function afChkDownloadNow
'*  機能概要    : ダウンロード処理中確認チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
	Dim xParameterList
    Dim xResultCode
	Dim xTemp
	
	afChkDownloadNow = False
	
	xstrCreateDate = cfSetDateTime()
		
	Set xParameterList = New ParameterList
	xStr = " SELECT ﾊﾟﾀｰﾝCD"
	xStr = xStr & " FROM L_仕入実績DL定期出力結果"
	xStr = xStr & " WHERE ﾊﾟﾀｰﾝCD = ?"
	xStr = xStr & " AND 店舗CD = ?"
	xStr = xStr & " AND 処理終了日時 = ''"
	xStr = xStr & " AND 処理結果区分 = 0"
	Call xParameterList.AddNumeric(xPatternCd, 5, 0)		'ﾊﾟﾀｰﾝCD:Numeric(5, 0)
	Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		'店舗CD:Numeric(4, 0)
	
    xResultCode = cfSelectFirstData_CPT(xStr, xParameterList, xTemp, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If apblnConst_DebugMode Then
            Call csOutputLogTxt(err.number, "asInitialize_Meisai(data_output_ajax_multidevice.asp):同店舗でデータ出力処理実行中", "Debug", apstrLogName)
        End If
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
    Case SQL_DATA_NONE
        afChkDownloadNow = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function
	
Function afInsertWTShoriJyokyo2()
'************************************************************************
'*  関数名      : Function afInsertWTShoriJyokyo2
'*  機能概要    : 処理状況ワークを作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev.16.5.19  No.16_007 ホンダ開発 廃止 by 吉村
'************************************************************************
End Function


Function afInsertLogTable(ByRef rstrShoriId)
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : [L_ダウンロードログF]へ登録
'*  引数        : ByRef rstrShoriId  : 処理ID(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev.16.5.19   No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertLogTable = False
    
    Set xParameterList = New ParameterList
    '--------------------------------------------------
    ' [L_ダウンロードログF]へ登録
    '--------------------------------------------------
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [L_ダウンロードログF] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[ProgramId]"
    xSql = xSql & ",[実行ﾕｰｻﾞID]"
    xSql = xSql & ",[ComType]"
    xSql = xSql & ",[ComCD]"
    xSql = xSql & ",[BrcCD]"
    xSql = xSql & ")"
    xSql = xSql & " VALUES"
    xSql = xSql & "(?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   '<SESSIONID, varchar(20),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(xstrCreateDate, 19)      '<作成日時, varchar(19),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   '<サーバー名, varchar(20),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar("tsf030", 20)            '<ProgramId, varchar(8),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Session("LogonId"), 8)   '<実行ﾕｰｻﾞID, varchar(8),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("wk_ComType"), 1, 0) '<ComType, numeric(1,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '<ComCD, numeric(8,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("wk_BrcCd"), 4, 0)   '<BrcCD, numeric(4,0),>
    xSql = xSql & ")"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogTable(data_output_ajax_multidevice.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文(IDの取得)
    xSql = "SELECT"
    xSql = xSql & " @@IDENTITY"
    xSql = xSql & " FROM [L_ダウンロードログF]"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertLogTable(data_output_ajax_multidevice.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrShoriId = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    afInsertLogTable = True
    
End Function

Function afExecute_TSP180(ByVal vstrShoriId)
'************************************************************************
'*  関数名      : Function afExecute_TSP180()
'*  機能概要    : TSP180.exeを実行する
'*  引数        : ByVal vstrShoriId  : 処理ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
	Dim xWshShell
	Dim xExe
	
	afExecute_TSP180 = False
	
On Error Resume Next 'For Execute TSP180.exe で許容
	
	' バッチ処理EXEを実行
    'TSP180.exe (起動タイプ) (処理ID)
	xExe = ""
	xExe = xExe & SERVER_EXEPATH & "BATCH\TSP180\TSP180.exe"
    xExe = xExe & " """ & 4 & """"
    xExe = xExe & " """ & vstrShoriId & """"
    
	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afExecute_TSP180(data_output_ajax_multidevice.asp):TSP180.exe実行失敗:" & err.Description, "Error", apstrLogName)
		aplngResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If
	
	afExecute_TSP180 = True
	
End Function

Function afGetShoriRate()
'************************************************************************
'*	関数名      : Function afGetShoriRate
'*	機能概要    : 処理率情報取得
'*	引数        : 無し
'*	戻り値      : True:正常時、False:異常時
'*	備考        :
'*	更新履歴    : Rev ??.?.?   新規作成 by ？？
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
'*              : Rev.16.5.19  No.16_007 ホンダ開発 仕入実績ＤＬの部分を改修 by 吉村
'*              : Rev.17.4.27 No.17_013 タイムアウト・内部エラー改善  by 西野
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xResultCode
    Dim xTempCnt
    Dim xTempTbl()
    
    Set xParameterList = New ParameterList
    'SQL文(処理率情報取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ログ.[処理ｽﾃｰﾀｽ]"
    xSql = xSql & " FROM [L_ダウンロードログF] AS ログ WITH(NOLOCK)"
    xSql = xSql & " WHERE ログ.[ProgramId] = ?"
    xSql = xSql & " AND ログ.[SESSIONID] = ?"
    xSql = xSql & " AND ログ.[作成日時] = ?"
    xSql = xSql & " AND ログ.[サーバー名] = ?"
    Call xParameterList.AddVarchar("tsf030", 20)            '<ProgramId, varchar(8),>
    Call xParameterList.AddVarchar(Session.SessionID, 20)   '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(xstrCreateDate, 19)      '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   '<サーバー名, varchar(20),>
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetShoriRate(data_output_ajax_multidevice.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetShoriRate = CLng(xTempTbl(0, 0))
    Case SQL_DATA_NONE
        afGetShoriRate = 999
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            afGetShoriRate = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE    '8888
        Else
            afGetShoriRate = 999
        End If
    End Select
    
End Function
%>

