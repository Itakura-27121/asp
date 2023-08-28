<!-- upload_iframe_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../tafa40/const.asp"-->
<!--#INCLUDE FILE="../tafa40/upload_iframe_html.asp"-->
<!--#INCLUDE FILE="../tafa40/upload_iframe_js.asp"-->
<%
'************************************************************************
'*  ファイル名	: upload_iframe_vbs.asp
'*  機能概要	: アップロード処理画面表示
'*  備考		: 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
	
	'--------------------------------------------------
	'	変数宣言
	'--------------------------------------------------
	Dim apStrSyoriTime		'-- 実行日時
	Dim apIntSyoriId		'-- L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間  [処理ID]
	Dim apstrFileNm			'-- アップロードファイル名
	Dim apstrTempPath		'-- アップロード用ファイル格納フォルダパス
	
	Dim apintUpLoad_ErrCd	'-- アップロード時エラーコード
	

	Call asMain


Sub asMain()

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	'	前画面からの引継値を取得
	'--------------------------------------------------
	apintUpLoad_ErrCd = 0
	
	'--------------------------------------------------
	' Javascript読み込み
	'--------------------------------------------------
	Call asCreateJavascriptHtml_MeisaiUpload


	Select Case Trim(request("hidPhase"))
	Case "1"	'-- 明細画面表示
		call asCreateHtml_MeisaiUpload()

	Case "2"	'-- ファイルアップロード処理

		apStrSyoriTime = cfSetDatetime()

		'-- ファイルアップロード
		If Not (asUploadSyori()) Then 
			apintUpLoad_ErrCd = 97
			Call asSubmitHtml_MeisaiUpload()
			Exit sub
		End If
		
		'-- L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間
		if Not(afInsWorkingTimeULLog()) Then
			apintUpLoad_ErrCd = 98
			Call asSubmitHtml_MeisaiUpload()
			Exit sub
		end if
				
		'-- ﾊﾞｯﾁ起動
		If Not(afExecuteBatch()) Then
			apintUpLoad_ErrCd = 99
			Call asSubmitHtml_MeisaiUpload()
			Exit sub
		End If

		'-- アップロード履歴ファイルへ遷移
		Call asSubmitHtml_MeisaiUpload()

	Case Else

	End Select
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

End Sub


Function asUploadSyori()
'************************************************************************
'*  関数名      : Function asUploadSyori()
'*  機能概要    : アップロード処理（送信ボタン押下）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
	Dim xStartMode

	Dim xFileDateNm
	Dim xFolderNm			'-- ファイルアップロード用フォルダパス
	Dim strFromPath1
	Dim xPath

	Dim cFso
	Dim objNTFile
	Dim bary
	Dim rc

	Dim xLastFileNm

	asUploadSyori = False
	
	'on error resume next
		
	xFolderNm   = cfSetDatetime()
	xFileDateNm = Left(xFolderNm,4) & Mid(xFolderNm,6,2) & Mid(xFolderNm,9,2) & Mid(xFolderNm,12,2) & Mid(xFolderNm,15,2) & Right(xFolderNm,2)

	xFolderNm = Right("00000000" & CStr(session("wk_comcd")),8)					'-- ﾛｸﾞｲﾝ企業CD
	xFolderNm = xFolderNm & Right("0000" & CStr(session("wk_brccd")),4)			'-- ﾛｸﾞｲﾝ店舗CD
	xFolderNm = xFolderNm & xFileDateNm & Session("ComType") & ASPIT_TYPE		'-- 実行日時 & 店舗区分 & ASPIT_TYPE
	xFolderNm = "aptxt" & xFolderNm

	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************
	Set cFso  = Server.CreateObject("Scripting.FileSystemObject")
	apstrTempPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderNm
	If cFso.FolderExists(apstrTempPath) = False Then
		cFso.CreateFolder(apstrTempPath)
	End If

	bary = Request.BinaryRead(Request.TotalBytes)
	Set objNTFile = Server.CreateObject("BASP21")

	apstrFileNm = objNTFile.FormFileName(bary,"uploadFile1")
	xStartMode = objNTFile.Form(bary,"hidStartMode")

	If apstrFileNm <> "" Then
	    If InstrRev(apstrFileNm, "\") > 0 Then
	        If apstrFileNm <> Mid(apstrFileNm, InstrRev(apstrFileNm, "\")) Then
    			apstrFileNm = Mid(apstrFileNm, InstrRev(apstrFileNm, "\") + 1)
	        End If
	    End If
		If err <> 0 Then
			Set objNTFile = Nothing
			apstrDetail = "asUploadSyori(upload_iframe_vbs.asp):" & err.Description
			Call asErrorLogTxt(apstrDetail)
			Exit Function
		Else
			rc = objNTFile.FormSaveAs(bary,"uploadFile1", Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderNm & "\" & apstrFileNm)
		End If
	End If

	Set objNTFile = Nothing

	If err = 0 Then
		asUploadSyori = True
	End If

End Function


Function afInsWorkingTimeULLog()
'************************************************************************
'*  関数名      : function afInsWorkingTimeULLog()
'*  機能概要    : アップロード処理（送信ボタン押下）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xUser

	afInsWorkingTimeULLog = False

	on error resume next
	
	'-- ◆ﾛｸﾞFの登録
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " INSERT INTO L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間 ("
	xSql = xSql & "  実行日時 "
	xSql = xSql & " ,企業CD "
	xSql = xSql & " ,ﾕｰｻﾞID "
	xSql = xSql & " ,年月 "
	xSql = xSql & " ,処理ｽﾃｰﾀｽ "
	xSql = xSql & " ,送信ﾌｧｲﾙ名 "
	xSql = xSql & " ,ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙﾊﾟｽ "
	xSql = xSql & " ,ｴﾗｰﾌｧｲﾙﾊﾟｽ "
	xSql = xSql & " ) VALUES ( "
	xSql = xSql & "?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?)"

	Call xParameterList.AddVarchar(apStrSyoriTime, 19)				'実行日時
	Call xParameterList.AddNumeric(CStr(Session("wk_ComCD")), 8, 0)	'企業CD
	if Session("ComType") = 1 then
		xUser = "ASPIT"
	else
		xUser = CStr(Session("LogonID"))
	end if
	Call xParameterList.AddVarchar(xUser, 8)				'ﾕｰｻﾞID
	Call xParameterList.AddVarchar("", 7)					'年月
	Call xParameterList.AddNumeric(0, 3, 0)					'処理ｽﾃｰﾀｽ
	Call xParameterList.AddVarchar(CStr(apstrFileNm), 200)	'送信ファイル名
	Call xParameterList.AddVarchar("", 200)					'ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙﾊﾟｽ
	Call xParameterList.AddVarchar("", 200)					'ｴﾗｰﾌｧｲﾙﾊﾟｽ
	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsWorkingTimeULLog(meisai_vbs.asp):insert", SESSION("PROCID"), apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	
	Set xParameterList = Nothing
	
	'-- ◆上記登録データの『処理ID』を取得
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " SELECT @@IDENTITY FROM L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間 "
	
	'SQL実行
	Select Case cfGetSearchData_Param(xSql, Nothing,apIntSyoriId,"afInsWorkingTimeULLog(meisai_vbs.asp):select", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit function
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afInsWorkingTimeULLog(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		Set xParameterList = Nothing
		Exit function
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	
	afInsWorkingTimeULLog = true
	
End Function


Function afExecuteBatch()
'************************************************************************
'*	関数名		: Function afExecuteBatch
'*	機能概要	: バッチ処理を実行する
'*	引数		: 無し
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
	Dim xSql
	Dim xWshShell
	Dim xExe
	
On Error Resume Next
	
	afExecuteBatch = False
		
	'--------------------------------------------------
	' バッチ処理EXEを実行
	'--------------------------------------------------
	
	'--------------------------------------------------
	' 引数
	'--------------------------------------------------
	'１．フォルダ名
	'２．処理ID
	'３．セッションID
	'４．ﾕｰｻﾞID
	'５．企業CD

	xExe = ""
	'★exeをSRC直下から個別フォルダに移動させ、以下の呼び出しパスを修正すること★
	xExe = xExe & SERVER_EXEPATH & "TAPA40.exe"
	xExe = xExe & " """ & apstrTempPath & """"
	xExe = xExe & " """ & apIntSyoriId & """"
	xExe = xExe & " """ & Session.SessionID & """"
	xExe = xExe & " """ & CStr(Session("LogonID")) & """"
	xExe = xExe & " """ & CStr(Session("wk_ComCD")) & """"
''	Call csOutputLogTxt(err.number, xExe, "Debug", SESSION("PROCID"))
	
	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	If err <> 0 Then
		apstrDetail = "afExecuteBatch(upload_iframe_vbs.asp):" & err.Description
		Call asErrorLogTxt_iframe(apstrDetail)
		Exit Function
	End If
	
	'正常終了
	afExecuteBatch = True
	
End Function


Function PlusYen(xPath)
'************************************************************************
'*	関数名		: Function PlusYen(xPath)
'*	機能概要	: \を\\に変える
'*	引数		: xPath : パス
'*	戻り値		: 変換後パス
'*	備考		:
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
Dim i
Dim xTemp

	PlusYen = ""
	if right(xPath,1) <> "\" then
		xPath = xPath & "\"
	end if
	xTemp = ""
	for i=1 to len(xPath)
		if mid(xPath,i,1) = "\" then
			xTemp = xTemp & mid(xPath,i,1) & "\"
		else
			xTemp = xTemp & mid(xPath,i,1)
		end if
	next
	PlusYen = xTemp
End Function

Sub asErrorLogTxt_iframe(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asErrorLogTxt
'*	機能概要		: エラーログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
	Call csOutputLogTxt(err.number, vMessage, "Error", SESSION("PROCID"))
End Sub

%>
