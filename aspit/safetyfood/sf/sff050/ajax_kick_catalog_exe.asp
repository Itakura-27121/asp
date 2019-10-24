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
'*  ファイル名	: ajax_kick_catalog_exe.asp
'*  機能概要	: カタログ出力処理実行(外部EXE起動)のajax処理
'*  備考		: 以下の値を返却する
'*				:     0 : バッチ正常終了
'*				:   -10 : バッチ処理中
'*				:   -99 : バッチがエラー終了
'*  更新履歴	: Rev 11.7.24 新規作成 by 鈴木
'*          : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*  			: Rev 17.11.13 No.17_065 商品情報検索システム改修_2次 by 矢俣
'************************************************************************
	Dim xExe
	Dim xOptionParams()
	Dim xFso
	Dim xWshShell
	Dim xFilePath
	Dim xErrorFilePath
    Dim objBASP
	'POST値保持用変数
	Dim xstrSessionId
	Dim xstrWorkDateTime
	Dim xstrKickDateTime
	Dim xstrPatterId
	Dim xstrKaikeiTanni
	Dim xstrKijyunDate
	Dim xstrJICode
	Dim xintPhase
    Dim xstrGamenmei
    Dim xstrPatternName	
On Error Resume Next
				
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	xstrSessionId    = Trim(CStr(Request("hidSessionId")))
	xstrWorkDateTime = Trim(CStr(Request("hidWorkDateTime")))
	xstrKickDateTime = Trim(CStr(Request("hidKickDateTime")))
	xstrPatterId     = Trim(CStr(Request("hidPatternId")))
	xstrKaikeiTanni  = Trim(CStr(Request("hidKaikeiTanni")))
	xstrKijyunDate   = Trim(CStr(Request("hidKijyunDate")))
	xstrJICode       = Trim(CStr(Request("hidJICode")))
	xintPhase        = CInt(Trim(CStr(Request("hidPhase"))))
	xstrGamenmei     = objBASP.Base64(Trim(CStr(Request("hidGamenmei"))), 5)

    Set objBASP = Nothing
				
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
	    ' L_アクセスログ登録項目のテンプレート名取得
	    '--------------------------------------------------------
        If Not afGetExcelPatternName(xstrPatterId,xstrPatternName) Then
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
				
	'--------------------------------------------------------
	' ファイルパスを設定
	'--------------------------------------------------------
	xFilePath      = RPT_OUTPUT_PATH & "\" & xstrPatterId & "_" & xstrKickDateTime & "_" & Session("LogonID") & ".xls"
	xErrorFilePath = RPT_OUTPUT_PATH & "\" & xstrPatterId & "_" & xstrKickDateTime & "_" & Session("LogonID") & ".err"
	
	'--------------------------------------------------
	' フェーズ別処理
	'--------------------------------------------------
	Select Case xintPhase
		
		'★ Exeを起動 ★
		Case 1
			
			'--------------------------------------------------
			' バッチ処理EXEを実行
			'--------------------------------------------------
			If IsNull(xstrJICode) Or xstrJICode = "" Then
				ReDim xOptionParams(2)
				xOptionParams(0) = "SHIIRESAKI_CD=" & Session("wk_ComCd")
				xOptionParams(1) = "KIJUNBI=" & Replace(xstrKijyunDate, "/", "")
				xOptionParams(2) = "KAIKEI_TANI=" & xstrKaikeiTanni
			Else
				ReDim xOptionParams(3)
				xOptionParams(0) = "SHIIRESAKI_CD=" & Session("wk_ComCd")
				xOptionParams(1) = "KIJUNBI=" & Replace(xstrKijyunDate, "/", "")
				xOptionParams(2) = "KAIKEI_TANI=" & xstrKaikeiTanni
				xOptionParams(3) = "JI_CD=" & xstrJICode
			End If
			xExe = cfMakeJavaReportCommand("jp.co.toho.batchrep.sff070.Catalog" _
			                             , "sff070Catalog" _
			                             , "0" _
			                             , xstrSessionId _
			                             , xstrWorkDateTime _
			                             , xstrPatterId _
			                             , xFilePath _
			                             , xOptionParams)
			'EXE実行
			Set xWshShell = Server.CreateObject("WScript.Shell")
			xWshShell.Run xExe
			Set xWshShell = Nothing
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "(ajax_kick_catalog_exe.asp):" & err.Description & "【EXE】" & xExe, "Error", SESSION("PROCID"))
				Call asReturn(-99)
			End If
			
		'★ 処理終了確認 ★
		Case Else
			
			Set xFso = CreateObject("Scripting.FileSystemObject")
			If (xFso.FileExists(xFilePath)) Then
				'正常終了
				Call asReturn(0)
			ElseIf (xFso.FileExists(xErrorFilePath)) Then
				'エラー終了
				Call csOutputLogTxt(err.number, "(ajax_kick_catalog_exe.asp):カタログ生成バッチでエラー発生(詳細はバッチログを参照)", "Error", SESSION("PROCID"))
				Call asReturn(-99)
			End If
			
	End Select
	
	
	'--------------------------------------------------
	' バッチ処理中として値を返却
	'--------------------------------------------------
	Call asReturn(-10)
	

Function afGetExcelPatternName(vPatterId,vPatternName)
'************************************************************************
'*  関数名		: Function afGetExcelPatternName() 
'*  機能概要	: パターンIDからパターン名を取得する(テンプレート名の取得)
'*  引数		: vPatternId   ：パターンID
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴    : Rev 17.11.13 新規作成 by 矢俣
'************************************************************************
Dim xSql
Dim xDBResult
Dim xParameterList

    afGetExcelPatternName = False

   Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " テンプレート名"
    xSql = xSql & " FROM "
    xSql = xSql & " MNT_DFSカタログ出力テンプレート"
    xSql = xSql & " WHERE "
    xSql = xSql & " テンプレートID = ?"
	Call xParameterList.AddNumeric(vPatterId, 8,0)	'テンプレートID:Numeric (8,0)
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetExcelPatternName(ajax_kick_catalog_exe.asp)")
    Select Case xDBResult.Code
        Case SQL_SUCCESS
             vPatternName = xDBResult.FirstData
             vPatternName = "[EXCEL]" & vPatternName
		Case SQL_NG
			agintDefault_ErrCd = 99
			Exit Function
    End Select
	Set xParameterList = Nothing 
          
    afGetExcelPatternName = True

End Function

Sub asReturn(xReturnCode)
'************************************************************************
'*  関数名　　: Sub asReturn() 
'*  機能概要　: 呼び出し元にコードを返却する
'*  引数　　　: xReturnCode：返却コード
'*  備考　　　: 
'*  更新履歴　: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
	Set xFso = Nothing
	'HTMLレスポンスの生成
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Response.Write(xReturnCode)
	Response.End()
End Sub
%>

