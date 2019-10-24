<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="common_vbs.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*  ファイル名	: ajax_kick_download_exe.asp
'*  機能概要	: ダウンロード処理実行(外部EXE起動)のajax処理
'*  備考		: 以下の値を返却する
'*				:     0 : バッチ正常終了
'*				:   -10 : バッチ処理中
'*				:   -99 : バッチがエラー終了
'*  更新履歴	: Rev 11.7.24 新規作成 by 鈴木
'*              : Rev 13.9.24 項目選択ダウンロード対応 by 成尾
'*              : Rev 16.11.16 No.16_037 国分商品検索画面改修(バッチの起動場所についてプログラムIDフォルダ配下へ変更) by 藤本 
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
	Dim xSql
	Dim xExe
	Dim xIdx
	Dim xCount
	Dim xWshShell
    Dim objBASP
	'POST値保持用変数
	Dim xstrSessionId
	Dim xstrWorkDateTime
	Dim xstrPatterId
	Dim xstrShiiresakiCd
	Dim xstrKaikeiTanni
	Dim xstrKijyunDate
	Dim xintPhase
	Dim xstrKoumokuSentaku
	Dim xstrSSOLogonId
	Dim xstrShuturyokuKubun
	Dim xstrJICode
    Dim xstrGamenmei
    Dim xstrPatternName
	
	Dim xTempCnt
	Dim xTempTbl()
	
	Dim xintKoumokuSentakuCount
	
	Dim xstrSentakuKoumoku
	Dim xstrSentakuKoumokus
	

	
On Error Resume Next
				
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	xstrSessionId       = Trim(CStr(Request("hidSessionId")))
	xstrWorkDateTime    = Trim(CStr(Request("hidWorkDateTime")))
	xstrPatterId        = Trim(CStr(Request("hidPatternId")))
	xstrShiiresakiCd    = Trim(CStr(Request("hidShiiresakiCd")))
	xstrKaikeiTanni     = Trim(CStr(Request("hidKaikeiTanni")))
	xstrKijyunDate      = Trim(CStr(Request("hidKijyunDate")))
	xintPhase           = CInt(Trim(CStr(Request("hidPhase"))))
	xstrKoumokuSentaku  = Trim(CStr(Request("hidKoumokuSentaku")))
	xstrSSOLogonId      = Trim(CStr(Request("hidSSOLogonId")))
	xstrShuturyokuKubun = Trim(CStr(Request("hidShuturyokuKubun")))
	xstrJICode       = Trim(CStr(Request("hidJICode")))
	xstrGamenmei     = objBASP.Base64(Trim(CStr(Request("hidGamenmei"))), 5)

    Set objBASP = Nothing

    If xstrKoumokuSentaku = "1" Then '項目選択ダウンロード時
	    xstrSentakuKoumoku = Trim(CStr(Request("hidSentakuKoumoku")))
	    xstrSentakuKoumokus = Split(xstrSentakuKoumoku,",")
	End If
				
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_sf) Then
		Response.End
	End If

    If xintPhase = 1 Then
    '◇EXE起動時のみ登録
	    '--------------------------------------------------------
	    ' DB接続
	    '--------------------------------------------------------
	    If cfConnectDatabaseSecond = False Then
	    	Response.End
	    End If

	    '--------------------------------------------------------
	    ' L_アクセスログ登録項目のパターン名取得
	    '--------------------------------------------------------
        If Not afGetCsvPatternName(xstrPatterId,xstrPatternName) Then
            Call cfCloseDatabase
            Response.End
        End If

	    '--------------------------------------------------------
	    ' L_アクセスログへ登録
	    '--------------------------------------------------------
        If Not afInsert_AccessLog(xstrGamenmei,"ダウンロード",xstrPatternName)Then
            Call cfCloseDatabase
            Response.End
        End If
	    Call cfCloseDatabase
    End If
	
	'--------------------------------------------------
	' アクセスランキングの登録
	'--------------------------------------------------
	If xintPhase = 1 Then
		If cfConnectDatabaseSecond = False Then
			Response.End
		End If
		If afRegistAccessShohin(xstrSessionId, xstrWorkDateTime) = False Then
			'エラーになっても何もしない
		End If
		Call cfCloseDatabase
	End If
	
	
	'------------------------------------------------------------
	' 出力項目の設定を登録する（Delete　Insert）
	'   ※項目選択ダウンロードから呼ばれた場合のみ登録処理を行う
	'------------------------------------------------------------
	If xstrKoumokuSentaku = "1" Then
	    '--------------------------------------------------
	    ' DB接続
	    '--------------------------------------------------
	    If cfConnectDatabaseSecond = False Then
	    	Response.End
	    End If
	    
	    xSql = ""
	    '《　出力設定-削除　》
		xSql = xSql & "DELETE "
		xSql = xSql & "  FROM MNT_DFSCSV出力選択項目ﾕｰｻﾞ管理"
		xSql = xSql & " WHERE SSOﾛｸﾞｵﾝID = '" & xstrSSOLogonId & "'"
		xSql = xSql & "   AND 仕入先CD = '" & xstrShiiresakiCd & "'"
		'SQL実行
	    objConn.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
	    objConn.execute xSql, xCount
	    If err <> 0 Then
		    Call csOutputLogTxt(err.number, "(ajax_execute_search_download.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		    Call asReturn(-99)
	    End If
	    
	    '《　出力項目-追加　》
	    xSql = ""
		xSql = xSql & "INSERT INTO MNT_DFSCSV出力選択項目ﾕｰｻﾞ管理"
		xSql = xSql & "     ( 仕入先CD"
		xSql = xSql & "     , SSOﾛｸﾞｵﾝID"
		xSql = xSql & "     , ﾕｰｻﾞID"
		xSql = xSql & "     , 項目番号"
		xSql = xSql & "     ) "
		xSql = xSql & " VALUES"
	
		For xIdx = 0 To UBound(xstrSentakuKoumokus)
		    If xIdx = 0 Then
		        xSql = xSql & " ("
		    Else
		        xSql = xSql & " ,("
	        End If
	        xSql = xSql & "'" & xstrShiiresakiCd & "',"
	        xSql = xSql & "'" & xstrSSOLogonId & "',"
	        xSql = xSql & "'" & Session("LogonID") & "',"
	        xSql = xSql & xstrSentakuKoumokus(xIdx) 
	        xSql = xSql & " )"
        NEXT
        
        'SQL実行
	    objConn.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
	    objConn.execute xSql, xCount
	    If err <> 0 Then
		    Call csOutputLogTxt(err.number, "(ajax_execute_search_download.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		    Call asReturn(-99)
	    End If
        Call cfCloseDatabase
	End If
	
	'----------------------------------------------------------
	' 出力区分が3の場合、出力する項目の選択情報があるか確認する
	'----------------------------------------------------------
	If xstrShuturyokuKubun = "3" Then
	
	    '--------------------------------------------------------
	    ' DB接続
	    '--------------------------------------------------------
	    If cfConnectDatabaseSecond = False Then
	        Response.End
	    End If
	    
	    '--------------------------------------------------
		' 出力項目の設定レコード取得
		'--------------------------------------------------
        xSql = ""
        xSql = xSql & "SELECT COUNT(*)"
	    xSql = xSql & "  FROM MNT_DFSCSV出力選択項目ﾕｰｻﾞ管理 WITH(NOLOCK)"
	    xSql = xSql & " WHERE 仕入先CD = " & xstrShiiresakiCd
	    xSql = xSql & "   AND SSOﾛｸﾞｵﾝID = '" & xstrSSOLogonId & "'"
	    '--------------------------------------------------
	    'SQL実行
	    '--------------------------------------------------
	    Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(ajax_kick_download_exe.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		    Call asReturn(-99)
	    End Select
	    
	    '-----------------------------------------------------------------------
	    'レコードが存在した場合、設定された項目を出力するアクションに切り替える
	    '-----------------------------------------------------------------------
	    xintKoumokuSentakuCount = CLng(xTempTbl(0, 0))
	    If xintKoumokuSentakuCount > 0 Then
	        xstrKoumokuSentaku = "1"
	    End If
    	
	    '--------------------------------------------------------
	    ' DB接続解除
	    '--------------------------------------------------------
	    Call cfCloseDatabase
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' フェーズ別処理
	'--------------------------------------------------
	Select Case xintPhase
		
		'★ Exeを起動 ★
		Case 1
			
			'--------------------------------------------------
			' 処理状況ワークの準備
			'--------------------------------------------------
			'DELETE
			xSql = ""
			xSql = xSql & "DELETE "
			xSql = xSql & "  FROM WT_処理状況2"
			xSql = xSql & " WHERE SESSIONID = '" & xstrSessionId & "'"
			xSql = xSql & "   AND 作成日時 = '" & xstrWorkDateTime & "'"
			objconn.execute xSql
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "(ajax_kick_download_exe.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Call asReturn(-99)
			End If
				
			'INSERT
			xSql = ""
			xSql = xSql & "INSERT INTO WT_処理状況2"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , 処理率"
			xSql = xSql & "     , ﾌｧｲﾙ名"
			xSql = xSql & "     , 保存先ﾊﾟｽ"
			xSql = xSql & "     ) "
			xSql = xSql & "VALUES "
			xSql = xSql & "     ( '" & xstrSessionId & "'"
			xSql = xSql & "     , '" & xstrWorkDateTime & "'"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , NULL"
			xSql = xSql & "     , '" & RPT_OUTPUT_PATH & "'"
			xSql = xSql & "     ) "
			objconn.execute xSql
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "(ajax_kick_download_exe.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Call asReturn(-99)
			End If
			
			'--------------------------------------------------
			' バッチ処理EXEを実行
			'--------------------------------------------------
			xExe = ""
			xExe = xExe & SERVER_EXEPATH & "\BATCH\SFP050\SFP050.exe"
			xExe = xExe & " """ & xstrSessionId & """"
			xExe = xExe & " """ & xstrWorkDateTime & """"
			xExe = xExe & " """ & xstrPatterId & """"
			xExe = xExe & " """ & xstrShiiresakiCd & """"
			xExe = xExe & " """ & Replace(xstrKijyunDate, "/", "") & """"
			xExe = xExe & " """ & xstrKaikeiTanni & """"
			xExe = xExe & " """ & xstrKoumokuSentaku & """"
			xExe = xExe & " """ & xstrSSOLogonId & """"
			xExe = xExe & " """ & xstrJICode & """"
			
			Call csOutputLogTxt(err.number, "(ajax_kick_download_exe.asp):" & err.Description & "【xExe】" & xExe, "Debug", SESSION("PROCID"))
			'EXE実行
			Set xWshShell = Server.CreateObject("WScript.Shell")
			xWshShell.Run xExe
			Set xWshShell = Nothing
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "(ajax_kick_download_exe.asp):" & err.Description & "【xExe】" & xExe, "Error", SESSION("PROCID"))
				Call asReturn(-99)
			End If
			
			
		'★ 処理率確認 ★
		Case Else
			
			'--------------------------------------------------
			' 処理状況ワークのから処理率取得
			'--------------------------------------------------
			xSql = ""
			xSql = xSql & "SELECT 処理率"
			xSql = xSql & "     , 保存先ﾊﾟｽ"
			xSql = xSql & "     , ﾌｧｲﾙ名"
			xSql = xSql & "  FROM WT_処理状況2"
			xSql = xSql & " WHERE SESSIONID = '" & xstrSessionId & "'"
			xSql = xSql & "   AND 作成日時 = '" & xstrWorkDateTime & "'"
			Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
				Case SQL_NG, SQL_DATA_NONE
					Call csOutputLogTxt(err.number, "(ajax_kick_download_exe.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					Call asReturn(-99)
			End Select
			
			Select Case xTempTbl(0, 0)
				
				'正常終了(エラーファイルの生成も含む)
				Case "100"
					Call asReturn(0)
					
				'エラー
				Case "999"
					Call asReturn(-99)
					
			End Select
			
	End Select
	
	
	'--------------------------------------------------
	' バッチ処理中として値を返却
	'--------------------------------------------------
	Call asReturn(-10)

Function afGetCsvPatternName(vPatterId,vPatternName)
'************************************************************************
'*  関数名		: Function afGetPatternName() 
'*  機能概要	: パターン名をパターンIDから取得する
'*  引数		: vPatternId ：パターンID vPatternName ：パターン名
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴    : Rev 17.11.13 新規作成 by 矢俣
'************************************************************************
Dim xSql
Dim xDBResult
Dim xParameterList

    afGetCsvPatternName = False

   Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " ﾊﾟﾀｰﾝ名 "
    xSql = xSql & " FROM "
    xSql = xSql & " MNT_DFSCSV出力ﾊﾟﾀｰﾝ "
    xSql = xSql & " WHERE "
    xSql = xSql & " ﾊﾟﾀｰﾝID = ? "
	Call xParameterList.AddNumeric(vPatterId, 5,0)	'ﾊﾟﾀｰﾝID:Numeric(5,0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetCsvPatternName(ajax_kick_download_exe.asp)")
    Select Case xDBResult.Code
        Case SQL_SUCCESS
             vPatternName = xDBResult.FirstData
             vPatternName = "[CSV]" & vPatternName
		Case SQL_NG
			agintDefault_ErrCd = 99
			Exit Function
    End Select
	Set xParameterList = Nothing 
          
    afGetCsvPatternName = True

End Function
	
Sub asReturn(xReturnCode)
'************************************************************************
'*  関数名　　: Sub asReturn() 
'*  機能概要　: 呼び出し元にコードを返却する
'*  引数　　　: xReturnCode：返却コード
'*  備考　　　: 
'*  更新履歴　: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
	'DB接続解除
	Call cfCloseDatabase
	'HTMLレスポンスの生成
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Response.Write(xReturnCode)
	Response.End()
End Sub
%>

