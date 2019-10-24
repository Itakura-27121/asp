<%

Class SvfAccessor
'************************************************************************
'*  ファイル名	: SvfAccessor.asp
'*  版数		: 002
'*  機能概要	: SVF処理用クラス
'*  備考		:
'*  更新履歴	: 2010/01/13 Ver 001 版数を001とする  by 鈴木
'*				: 2011/03/02 Ver 002 出力日付の指定機能追加 by 鈴木
'*				: Rev 12.10.26 No.12_008 国分(見積作成支援) Execute2nd()追加 by 吉村
'************************************************************************
	
	
	'プロパティ
	Public  pLayoutFileName	'ﾚｲｱｳﾄﾌｧｲﾙ名
	Public  pSql			'SQL文
	Private pFormatPage		'出力形式(ページ番号)
	Private pFormatDate		'出力形式(出力日付)
	Private pFormatTime		'出力形式(出力時間)
	Private pItemBreak		'改行項目(項目名1:項目名2:項目名3･･･)
	Private pItemAssign		'設定項目(項目名1;設定値1:項目名2;設定値2･･･)
	Private pOutputDateTime	'指定出力日時
	
	
	Private Sub Class_Initialize
	'******************************************************************************
	'*  関数名　　: Private Sub Class_Initialize
	'*  版数　　　: 001
	'*  機能概要　: オブジェクト生成時処理
	'*  引数　　　: 
	'*  備考　　　:
	'*  更新履歴　: 2010/01/13 Ver 001 版数を001とする by 鈴木
	'******************************************************************************
		'プロパティの初期化
		pLayoutFileName = ""
		pSql            = ""
		pFormatPage     = 0
		pFormatDate     = 0
		pFormatTime     = 0
		pItemBreak      = ""
		pItemAssign     = ""
		pOutputDateTime = ""
	End Sub
	
	
	
	Public Sub SetFormat(rPage, rData, rTime)
	'******************************************************************************
	'*  関数名　　: Public Sub SetFormat()
	'*  版数　　　: 001
	'*  機能概要　: 出力形式の設定
	'*  引数　　　: rPage : ページ数
	'*        　　: rData : 日付
	'*        　　: rTime : 時間
	'*  備考　　　: 
	'*  更新履歴　: 2010/01/13 Ver 001 版数を001とする by 鈴木
	'******************************************************************************
		pFormatPage = Trim(CStr(rPage))
		pFormatDate = Trim(CStr(rData))
		pFormatTime = Trim(CStr(rTime))
		
		If (pFormatPage = "") Or (IsNumeric(pFormatPage) = False) Then
			pFormatPage = "2"
		End If
		If (pFormatDate = "") Or (IsNumeric(pFormatDate) = False) Then
			pFormatDate = "3"
		End If
		If (pFormatTime = "") Or (IsNumeric(pFormatTime) = False) Then
			pFormatTime = "1"
		End If
	End Sub
	
	
	
	Public Sub AddItemBreak(rItemName)
	'******************************************************************************
	'*  関数名　　: Public Sub AddItemBreak()
	'*  版数　　　: 001
	'*  機能概要　: 改ページ項目の設定
	'*  引数　　　: rItemName : 改行項目名称
	'*  備考　　　: 
	'*  更新履歴　: 2010/01/13 Ver 001 版数を001とする by 鈴木
	'******************************************************************************
		If (pItemBreak <> "") Then
			pItemBreak = pItemBreak & ":"
		End If
		pItemBreak = pItemBreak & rItemName
	End Sub
	
	
	
	Public Sub AddItemAssign(rItemName, rValue)
	'******************************************************************************
	'*  関数名　　: Public Sub AddItemAssign()
	'*  版数　　　: 001
	'*  機能概要　: 値の直接代入
	'*  引数　　　: rItemName : 項目名称
	'*      　　　: rValue    : 代入値
	'*  備考　　　: 
	'*  更新履歴　: 2010/01/13 Ver 001 版数を001とする by 鈴木
	'******************************************************************************
		If (pItemAssign <> "") Then
			pItemAssign = pItemAssign & ":"
		End If
		pItemAssign = pItemAssign & rItemName & ";" & CStr(rValue)
	End Sub
	
	
	
	Public Sub SetOutputDateTime(rDateTimeString)
	'******************************************************************************
	'*  関数名　　: Public Sub SetOutputDateTime()
	'*  版数　　　: 001
	'*  機能概要　: 出力日付の指定
	'*  引数　　　: rDateTimeString : 出力日付の文字列(yyyy/mm/dd hh:nn:ss)
	'*  備考　　　: 
	'*  更新履歴　: 2011/03/02 Ver 001 版数を001とする by 鈴木
	'******************************************************************************
		pOutputDateTime = rDateTimeString
	End Sub
	
	
	
	Public Function Execute()
	'******************************************************************************
	'*  関数名　　: Public Function Execute()
	'*  版数　　　: 001
	'*  機能概要　: 帳票作成処理の実行
	'*  引数　　　: 
	'*  戻り値　　: 成功時:PDFファイル名、失敗時:空文字
	'*  備考　　　: 
	'*  更新履歴　: 2010/01/13 Ver 001 版数を001とする by 鈴木
	'******************************************************************************
		Dim xFileName
		Dim xResult
		Dim xWshShell
		Dim xStrCmdLine
		
		Execute = ""
		
		On Error Resume Next
		
		'ファイル名生成
		xFileName = cfGetPDFFileName()
		
		'コマンド作成
		xStrCmdLine = ""
		xStrCmdLine = xStrCmdLine & """" & P_CON_CMD_JAVA_HOME & """"
		xStrCmdLine = xStrCmdLine & " -classpath "
		xStrCmdLine = xStrCmdLine & """" & P_CON_CMD_ENGINE_PATH & ";" & P_CON_CMD_SVF_JAR_PATH & ";" & P_CON_CMD_JAVA_CLASS_PATH & """"
		xStrCmdLine = xStrCmdLine & " " & P_CON_EXEC_FUNCTION_NAME
		xStrCmdLine = xStrCmdLine & " """ & Session("LogonID") & """"
		xStrCmdLine = xStrCmdLine & " """ & SESSION("PROCID") & """"
		xStrCmdLine = xStrCmdLine & " """ & xFileName & """"
		xStrCmdLine = xStrCmdLine & " """ & pLayoutFileName & """"
		xStrCmdLine = xStrCmdLine & " """ & pSql & """"
		xStrCmdLine = xStrCmdLine & " """ & pFormatPage & """"
		xStrCmdLine = xStrCmdLine & " """ & pFormatDate & """"
		xStrCmdLine = xStrCmdLine & " """ & pFormatTime & """"
		xStrCmdLine = xStrCmdLine & " """ & pItemBreak & """"
		xStrCmdLine = xStrCmdLine & " """ & pItemAssign & """"
		xStrCmdLine = xStrCmdLine & " """ & pOutputDateTime & """"
		
		'コマンド実行
		Set xWshShell = Server.CreateObject("WScript.Shell")
		xResult = xWshShell.run(xStrCmdLine,,True)
		Set xWshShell = Nothing
		
		'エラー判別
		If (err.number <> 0) Or (xResult <> 0) Then
			Exit Function
		End If
		
		'正常終了
		Execute = xFileName
		
	End Function
	
	
	
	Public Function Execute2nd()
	'******************************************************************************
	'*  関数名　　: Public Function Execute2nd()
	'*  版数　　　: 001
	'*  機能概要　: 帳票作成処理の実行(追加接続用)
	'*  引数　　　: 
	'*  戻り値　　: 成功時:PDFファイル名、失敗時:空文字
	'*  備考　　　: 
	'*  更新履歴　: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
	'******************************************************************************
		Dim xFileName
		Dim xResult
		Dim xWshShell
		Dim xStrCmdLine
		
		Execute2nd = ""
		
		On Error Resume Next
		
		'ファイル名生成
		xFileName = cfGetPDFFileName()
		
		'コマンド作成
		xStrCmdLine = ""
		xStrCmdLine = xStrCmdLine & """" & P_CON_CMD_JAVA_HOME & """"
		xStrCmdLine = xStrCmdLine & " -classpath "
		xStrCmdLine = xStrCmdLine & """" & P_CON_CMD_ENGINE_PATH_2ND & ";" & P_CON_CMD_SVF_JAR_PATH_2ND & """"
		xStrCmdLine = xStrCmdLine & " " & P_CON_EXEC_FUNCTION_NAME
		xStrCmdLine = xStrCmdLine & " """ & Session("LogonID") & """"
		xStrCmdLine = xStrCmdLine & " """ & SESSION("PROCID") & """"
		xStrCmdLine = xStrCmdLine & " """ & xFileName & """"
		xStrCmdLine = xStrCmdLine & " """ & pLayoutFileName & """"
		xStrCmdLine = xStrCmdLine & " """ & pSql & """"
		xStrCmdLine = xStrCmdLine & " """ & pFormatPage & """"
		xStrCmdLine = xStrCmdLine & " """ & pFormatDate & """"
		xStrCmdLine = xStrCmdLine & " """ & pFormatTime & """"
		xStrCmdLine = xStrCmdLine & " """ & pItemBreak & """"
		xStrCmdLine = xStrCmdLine & " """ & pItemAssign & """"
		xStrCmdLine = xStrCmdLine & " """ & pOutputDateTime & """"
		
		'コマンド実行
		Set xWshShell = Server.CreateObject("WScript.Shell")
		xResult = xWshShell.run(xStrCmdLine,,True)
		Set xWshShell = Nothing
		
		'エラー判別
		If (err.number <> 0) Or (xResult <> 0) Then
			Exit Function
		End If
		
		'正常終了
		Execute2nd = xFileName
		
	End Function
	
	
	
	Private Function cfGetPDFFileName()
		'******************************************************************************
		'*  関数名　　: Private Function cfGetPDFFileName()
		'*  版数　　　: 001
		'*  機能概要　: 出力PDFファイル名を生成する
		'*  引数　　　: 
		'*  戻り値　　: True:処理成功、False:処理失敗
		'*  備考　　　: 
		'*  更新履歴　: 2010/01/13 Ver 001 版数を001とする by 鈴木
		'******************************************************************************
	    Dim xFileName
	    Dim xRnd
	    Dim xUpperBound
	    Dim xLowerbound
	    Dim xDateTime
	    
	    '乱数生成
	    Randomize
	    xLowerbound = 0
	    xUpperBound = 9999
	    xRnd = Int((xUpperBound - xLowerbound + 1) * Rnd + xLowerbound)
	    
	    '日時取得
	    xDateTime = Format(Now(), "yyyymmdd") & Format(Now(), "hhnnss")
	    
	    'ファイル名生成
	    xFileName = "SVF" & xDateTime & Session.SessionID & xRnd & ".pdf" 
	        
	    cfGetPDFFileName = xFileName
		
	End Function
	
	
End Class

%>
