<%@ Language=VBScript %>
<% Option Explicit %>
<% Response.Buffer = True 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="include.asp"-->
<!-- Rev 14.12.18 upload -->

<%
'************************************************************************
'*  ファイル名  : upload.asp
'*  機能概要    : ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ(ﾕﾆｼｽCOM使用版)
'*  備考        : IISの設定によりServer.MapPath(LOAD_MAPPATH)の
'*              : カッコ内の文字列を変更の必要あり
'*  更新履歴    : 2011/05/19 Rev 11.5.19 新勤怠従業員ﾀﾞｳﾝﾛｰﾄﾞ対応 by oisi
'*              : Rev 11.8.7   新売上管理予算アップロード対応 by 土井
'*              : Rev 12.7.2   勤怠予定アップロード[tef130]対応追加 by 神田
'*              : Rev 14.9.8   afUpload2のファイル名取得操作のバグ修正 by 吉村
'*              : Rev 14.12.18 バッチファイルのフォルダ構成変更(TMP670のみ) by 内田
'************************************************************************
Dim agErrMsg
Dim agErrCd
Dim strFileNm
Dim WshNetwork		'ネットワークドライブオブジェクト
Dim agstrDriveName
Dim agstrLastFileNm
Dim agintStartMode

Call Main


Sub Main()
Dim wshShell		'オブジェクト

On Error Resume Next

	'ファイル名取得
	strFileNm = Session("UploadFileName")


	Select Case strFileNm
	Case "jugyoin"
		'tmf670(新勤怠従業員ダウンロード対応)
		If afUpload2 = True Then
			Set wshShell = Server.CreateObject("WScript.Shell")
			wshShell.Run SERVER_EXEPATH & "BATCH\TMP670\tmp670.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
			Set wshShell = Nothing

			If err = 0 Then
				Call asDisplayMsg(0)
			Else
				Call asDisplayMsg(99)
			End If
		Else
			If agErrMsg = "" Then
				agErrMsg = err.Description
				agErrCd  = err.number
			End If
			Call OutLog("") 
			Call asDisplayMsg(1)
		End If		
	Case "yosan"	'Rev 11.8.7
		'taf260(新売上予算アップロード対応)
		If afUpload2 = True Then
			Set wshShell = Server.CreateObject("WScript.Shell")
			wshShell.Run SERVER_EXEPATH & "gaf290.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
			Set wshShell = Nothing
			If err = 0 Then
				Call asDisplayMsg(0)
			Else
				Call asDisplayMsg(99)
			End If
		Else
			If agErrMsg = "" Then
				agErrMsg = err.Description
				agErrCd  = err.number
			End If
			Call OutLog("") 
			Call asDisplayMsg(1)
		End If
	Case "kintaiyotei"
		'tbf130(勤怠予定アップロード対応)
		If afUpload2 = True Then
			Set wshShell = Server.CreateObject("WScript.Shell")
			wshShell.Run SERVER_EXEPATH & "gbf130.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
			Set wshShell = Nothing
			If err = 0 Then
				Call asDisplayMsg(0)
			Else
				Call asDisplayMsg(99)
			End If
		Else
			If agErrMsg = "" Then
				agErrMsg = err.Description
				agErrCd  = err.number
			End If
			Call OutLog("") 
			Call asDisplayMsg(1)
		End If

	End Select

End Sub
%>

<%
Function afUpload2()
'************************************************************************
'*  関数名      : Function afUpload2()
'*  機能概要    : ファイルのアップロード(BASP使用版)
'*  引数        : 無し
'*  戻り値      : True:成功  False:失敗
'*  備考        :
'*  更新履歴    : 2009/06/29 Ver001 版数を001とする by 鈴木
'*              : Rev 14.9.8   ファイル名取得操作のバグ修正 by 吉村
'************************************************************************
Dim objNTFile
Dim strFile
Dim strTemp
Dim objfs
Dim afFolderNm
Dim strFromPath1
Dim strToPath1
Dim xPath
Dim afFileDateNm
Dim bary
Dim rc
Dim cFso
Dim xTempPath

	afUpload2 = False
	
	'on error resume next
	
	afFolderNm   = cfSetDatetime()
	afFileDateNm = Left(afFolderNm,4) & Mid(afFolderNm,6,2) & Mid(afFolderNm,9,2) & Mid(afFolderNm,12,2) & Mid(afFolderNm,15,2) & Right(afFolderNm,2)

	afFolderNm = Right("00000000" & CStr(session("wk_comcd")),8)
	If strFileNm = "tenpomenu" Or strFileNm = "tenpomenubumon" Or strFileNm = "menu" Then
		afFolderNm = afFolderNm & Right("0" & len(session.SessionID),2) & Right("00000000000000000000" & session.SessionID,20) & Replace(Replace(Replace(Session("CreateDate"),"/",""),":","")," ","") & Session("ComType") & ASPIT_TYPE
	Else
		afFolderNm = afFolderNm & Right("0000" & CStr(session("wk_brccd")),4) & afFileDateNm & Session("ComType") & ASPIT_TYPE
	End If
	If strFileNm = "syokuzai" Or strFileNm = "syukka" Or strFileNm = "order" Then
		afFolderNm = "dat" & afFolderNm
	ElseIf strFileNm = "zaiko" Then
		afFolderNm = "apzaiko" & afFolderNm
	Else
		afFolderNm = "apcsv" & afFolderNm
	End If

	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************
	Set cFso  = Server.CreateObject("Scripting.FileSystemObject")
	xTempPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\"
	If cFso.FolderExists(xTempPath) = False Then
		cFso.CreateFolder(xTempPath)
	End If

	bary = Request.BinaryRead(Request.TotalBytes)
	Set objNTFile = Server.CreateObject("BASP21")

	strFile = objNTFile.FormFileName(bary,"uploadFile1")
	agintStartMode = objNTFile.Form(bary,"hidStartMode")

	If strFile <> "" Then
		If InstrRev(strFile, "\") <> 0 Then
			If strFile <> Mid(strFile, InstrRev(strFile, "\")) Then
				strFile = Mid(strFile, InstrRev(strFile, "\") + 1)
			End If
		End If
		If err <> 0 Then
			Set objNTFile = Nothing
			Exit Function
		Else
			rc = objNTFile.FormSaveAs(bary,"uploadFile1", Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\" & strFile)
		End If
	End If

	Set objNTFile = Nothing

	'---------------------------
	'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙのｺﾋﾟｰ・削除
	'---------------------------
	Set objfs = Server.CreateObject("Scripting.FileSystemObject")

	If strFile <> "" And Session("UploadFileSavePath") <> "" Then
		'一時ﾌｧｲﾙ指定
		strFromPath1 = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\" & strFile

		'保存先ﾌｧｲﾙ指定
		xPath = PlusYen(Session("UploadFileSavePath"))

		agstrLastFileNm = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm
		If strFileNm = "syokuzai" Or strFileNm = "syukka" Or strFileNm = "order" Then
			strToPath1 = agstrLastFileNm & "\" & strFileNm & afFileDateNm & ".dat"
			objfs.CopyFile strFromPath1,strToPath1
			objfs.DeleteFile strFromPath1
		End If

		If strFileNm = "zaiko" Then
			Dim oldFolderNm
			Dim newFolderNm
			Dim oldFileNm
			Dim newFileNm

			oldFolderNm = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm
			newFolderNm = Replace(oldFolderNm,"apzaiko","zaiko")
			oldFileNm = oldFolderNm & "\" & strFile
			newFileNm = newFolderNm & "\" & "Zaiko" & afFileDateNm & ".cab"

			If not objfs.FolderExists(newFolderNm) Then
				objfs.CreateFolder(newFolderNm)	'指定ディレクトリの作成
			End If

			objfs.CopyFile oldFileNm,newFileNm
			objfs.DeleteFile oldFileNm
		End If

		'エラーチェック
		If err <> 0 Then
			agErrMsg = err.description
			agErrCd  = ERR.NUMBER
			Response.Write agErrCd & strFromPath1
		Else
			agErrMsg = "正常に送信されました"
			agErrCd  = 0
		End If

		'ログの記録
		If strFileNm = "syokuzai" Or strFileNm = "syukka" Or strFileNm = "order" Then
			Call OutLog(strToPath1)
		Else
			Call OutLog(strFromPath1)
		End If

	Else
		afUpload2 = False
		Set objfs = Nothing
		Exit Function
	End If

	Set objfs = Nothing

	If err = 0 Then
		afUpload2 = True
	End If

End Function
%>

<%
Function PlusYen(xPath)
'************************************************************************
'*  関数名　　: Function PlusYen(xPath)
'*  版数　　　: 001
'*  機能概要　: \を\\に変える
'*  引数　　　: xPath:パス
'*  戻り値　　: 変換後パス
'*  備考　　　:
'*  更新履歴　: 2001/09/28 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i
Dim xTemp

	PlusYen = ""
	If Right(xPath,1) <> "\" Then
		xPath = xPath & "\"
	End If
	xTemp = ""
	For i=1 To Len(xPath)
		If Mid(xPath,i,1) = "\" Then
			xTemp = xTemp & Mid(xPath,i,1) & "\"
		Else
			xTemp = xTemp & Mid(xPath,i,1)
		End If
	Next
	PlusYen = xTemp
End Function
%>

<%
Sub asDisplayMsg(apstrMsg)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: apstrMsg:ﾒｯｾｰｼﾞ文
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/06/28 Ver 001 版数を001とする  by 志藤
'*            : 2005/11/01 Rev 5.11.1 店舗メニュー部門UL追加対応 by 安倍
'*            : 2006/08/30 Rev 6.8.29 (業態)ﾒﾆｭｰUL追加対応 by 安倍
'*  更新履歴　: 2009/06/29 Rev 9.6.29 在庫ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ追加 by M.Iiduka
'************************************************************************

	Select Case strFileNm
	Case "jugyoin"
		Response.Redirect("../tm/" & Session("PROCID") & "/default.asp?resultUpload=" & apstrMsg & _
																	 "&hidStartMode=" & agintStartMode)
	Case "yosan"
		Response.Redirect("../ta/" & Session("PROCID") & "/default.asp?resultUpload=" & apstrMsg & _
																	 "&hidStartMode=" & agintStartMode)
	Case "kintaiyotei"
		Response.Redirect("../tb/" & Session("PROCID") & "/default.asp?resultUpload=" & apstrMsg & _
																	 "&hidStartMode=" & agintStartMode)
	End Select

End Sub
%>

<%
Function RecordCnt(FilePath)
'************************************************************************
'*  関数名　　: Function RecordCnt() 
'*  版数　　　: 001
'*  機能概要　: レコードカウントの取得
'*  引数　　　: FilePath:対象ファイルのパス
'*  戻り値　　: レコード数
'*  備考　　　:
'*  更新履歴　: 2001/06/28 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim RowCount
Dim DatCount
Dim TextData
Dim Amari
Dim FSO
Dim TextStream
Dim File

'	on error resume next

	RecordCnt = 0

	'レコードカウントの取得
	Set FSO = Server.CreateObject("Scripting.FileSystemObject")

	Set File = FSO.GetFile(FilePath)

	If ERR.NUMBER <> 0 Then
		agErrMsg = err.description
		agErrCd  = ERR.NUMBER
		Exit Function
	End If

	'ファイルOPEN
	Set TextStream = File.OpenAsTextStream(1)

	If ERR.NUMBER <> 0 Then 
		agErrMsg = err.description
		agErrCd  = ERR.NUMBER
		Exit Function
	End If

	'行数の初期化
	RowCount = 0
	'最終行まで読み込む
	Do While Not TextStream.AtEndOfStream
		RowCount = RowCount + 1					'行数のカウントアップ
		TextData = TextStream.ReadLine 'NewLine	'次の行へ進む
	Loop
	DatCount = RowCount \ 3
	Amari    = RowCount Mod 3
	If Amari <> 0 Then
		DatCount = DatCount + 1
	End If

	Select Case strFileNm
	Case "syukka","syokuzai"
		RecordCnt = DatCount
	Case "order"
		RecordCnt = RowCount-2
	Case Else
		RecordCnt = RowCount-1
	End Select
	
	'ファイルCLOSE
	TextStream.Close
End Function
%>

<%
Function OutLog(FilePath)
'************************************************************************
'*  関数名　　: Function OutLog()
'*  版数　　　: 001
'*  機能概要　: L_ﾃﾞｰﾀ送受信にログを排出
'*  引数　　　: FilePath:対象ファイルのパス
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/06/28 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apintRecCont
Dim apRcdCnt
Dim xStr
Dim xKubun

	OutLog = false

On Error Resume Next

	Select Case strFileNm
	Case "syokuzai"
		xKubun = 1
	Case "syukka"
		xKubun = 2
'	Case "tenpomenu"
	Case Else
		xKubun = 9
	End Select

	If FilePath<>"" Then
		'レコードカウントの取得
		apRcdCnt = RecordCnt(FilePath)
	Else
		apRcdCnt = -1
	End If

	'データベース接続
	Call cfConnectDatabase

	xStr = " INSERT INTO L_ﾃﾞｰﾀ送受信 (" & _
		   " 仕入先CD" & _
		   ",ﾕｰｻﾞID" & _
		   ",処理区分" & _
		   ",処理時間" & _
		   ",処理ｽﾃｰﾀｽ" & _
		   ",処理MSG" & _
		   ",ﾚｺｰﾄﾞ件数" & _
		   ") VALUES (" & _
		   "" & Session("WK_ComCD") & _
		   ",'" & Session("LogonID") & "'" & _
		   "," & xKubun & _
		   ",'" & cfSetDatetime() & "'" & _
		   "," & agErrCd & _
		   ",'" & agErrMsg & "'" & _
		   "," & apRcdCnt & ")"

	objConn.execute xStr,apintRecCont

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,False)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,False)
	End If

	'データベース接続解除
	Call cfCloseDatabase
	
	If err = 0 Then
		OutLog = True
	End If

End Function
%>

<%
Function GetUnusedDrive(xChoseDrive,xResultDrive)
'************************************************************************
'*  関数名　　: Function GetUnusedDrive() 
'*  版数　　　: 001
'*  機能概要　: 空きドライブを取得
'*  引数　　　: xChoseDrive 初回検索時指定ドライブ("X:")
'*  　　　　　: xResultDrive 検索結果ドライブ("X:")
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: xChoseDriveは空文字でも可
'*  更新履歴　:
'************************************************************************
Dim FS               'FileSystemObject
Dim i
Dim xDrive(20)

    GetUnusedDrive = False
    xResultDrive = ""
    Set FS = Server.CreateObject("Scripting.FileSystemObject")
    
    If xChoseDrive <> "" And Len(xChoseDrive) = 2 Then
    '指定ドライブを検索
        If Not FS.DriveExists(xChoseDrive) Then
            xResultDrive = xChoseDrive
            Set FS = Nothing
            GetUnusedDrive = True
            Exit Function
        End If
    End If
    
    xDrive(0) = "O:"
    xDrive(1) = "P:"
    xDrive(2) = "Q:"
    xDrive(3) = "R:"
    xDrive(4) = "S:"
    xDrive(5) = "T:"
    xDrive(6) = "U:"
    xDrive(7) = "V:"
    xDrive(8) = "W:"
    xDrive(9) = "X:"
    xDrive(10) = "Y:"
    xDrive(11) = "Z:"
    xDrive(12) = "F:"
    xDrive(13) = "G:"
    xDrive(14) = "H:"
    xDrive(15) = "I:"
    xDrive(16) = "J:"
    xDrive(17) = "K:"
    xDrive(18) = "L:"
    xDrive(19) = "M:"
    xDrive(20) = "N:"

    For i = 0 To UBound(xDrive, 1)
        If Not FS.DriveExists(xDrive(i)) Then
            xResultDrive = xDrive(i)
            Set FS = Nothing
            GetUnusedDrive = True
            err.clear
            Exit Function
        End If
    Next
    Set FS = Nothing
End Function
%>
