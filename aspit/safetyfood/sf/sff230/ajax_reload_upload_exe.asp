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
'*  ファイル名  : ajax_reload_upload_exe.asp
'*  機能概要    : アップロード処理実行(外部EXE起動)のajax処理
'*  備考        : 以下の値を返却する
'*              :       0 : バッチ処理準備正常終了
'*              : 100未満 : バッチ処理中
'*              :     100 : バッチ処理正常完了
'*              :     200 : ファイルチェックエラー
'*              :     999 : エラー終了
'*  更新履歴    : Rev 12.11.6 新規作成 by 神田
'*              : Rev 13.10.9  No.13_017 国分(商品検索改修) アップロード処理のバグ修正 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrFileName
	Dim xstrFilePath
	Dim xstrShoriRitu
	Dim xstrMitumoriNum
	Dim xstrKaikeiTanni
	Dim xIdx
	Dim xblnStartFlag
	Dim xExe
	Dim xWshShell
	Dim xstrErrorCode
	'POST値保持用変数
	Dim xstrSessionId
	Dim xstrWorkDateTime
	Dim xintPhase

	
On Error Resume Next
				
	'POSTされた値を取得
	xstrSessionId    = Trim(CStr(Request("hidSessionId")))
	xstrWorkDateTime = Trim(CStr(Request("hidWorkDateTime")))
	xintPhase        = Trim(CStr(Request("hidPhase")))
	xblnStartFlag = False

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_sf) Then
		Response.End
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
		Case ""
			
			xstrSessionId    = Session.SessionID
			xstrWorkDateTime = cfSetDatetime()
			xblnStartFlag = True

			'--------------------------------------------------
			' サーバーにファイル配置
			'--------------------------------------------------
			If Not afSetUploadFile() Then
				Call asReturn(xstrErrorCode)
			End If

			'--------------------------------------------------
			' 処理状況ワークの準備
			'--------------------------------------------------
			'DELETE
			xSql = ""
			xSql = xSql & "DELETE "
			xSql = xSql & "  FROM WT_処理状況2"
			xSql = xSql & " WHERE SESSIONID = '" & xstrSessionId & "'"
			xSql = xSql & "   AND 作成日時  = '" & xstrWorkDateTime & "'"
			objconn.execute xSql
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "(ajax_reload_upload_exe.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Call asReturn(999)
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
			xSql = xSql & "     , '" & xstrFileName & "'"
			xSql = xSql & "     , '" & xstrFilePath & "'"
			xSql = xSql & "     ) "
			objconn.execute xSql
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "(ajax_reload_upload_exe.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Call asReturn(999)
			End If


			'--------------------------------------------------
			' バッチ処理EXEを実行
			'--------------------------------------------------
			xExe = ""
			'★exeをSRC直下から個別フォルダに移動させ、以下の呼び出しパスを修正すること★
			xExe = xExe & SERVER_EXEPATH & "SFP240.exe"
			xExe = xExe & " """ & xstrSessionId & """"
			xExe = xExe & " """ & xstrWorkDateTime & """"
			xExe = xExe & " """ & Session("wk_ComCD") & """"
			xExe = xExe & " """ & SESSION("SSOLogonID") & """"
			Call csOutputLogTxt(err.number, "(ajax_reload_upload_exe.asp):" & err.Description & "【xExe】" & xExe, "Debug", SESSION("PROCID"))
			'EXE実行
			Set xWshShell = Server.CreateObject("WScript.Shell")
			xWshShell.Run xExe
			Set xWshShell = Nothing
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "(ajax_reload_upload_exe.asp):" & err.Description & "【xExe】" & xExe, "Error", SESSION("PROCID"))
				Call asReturn(-99)
			End If

			'バッチ処理準備正常終了
			Call asReturn(0)

			
		'★ 処理率確認 ★
		Case Else
			
			'--------------------------------------------------
			' 処理状況ワークから処理率取得
			'--------------------------------------------------
			xSql = ""
			xSql = xSql & "SELECT 処理率"
			xSql = xSql & "     , 保存先ﾊﾟｽ"
			xSql = xSql & "     , ﾌｧｲﾙ名"
			xSql = xSql & "  FROM WT_処理状況2 WITH(NOLOCK) "
			xSql = xSql & " WHERE SESSIONID = '" & xstrSessionId & "'"
			xSql = xSql & "   AND 作成日時  = '" & xstrWorkDateTime & "'"
			Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
				Case SQL_NG, SQL_DATA_NONE
					Call csOutputLogTxt(err.number, "(ajax_reload_upload_exe.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					Call asReturn(999)
			End Select
			
			'バッチ処理準備正常終了
			xstrFilePath  = xTempTbl(1, 0)
			xstrFileName  = xTempTbl(2, 0)
			xstrShoriRitu = xTempTbl(0, 0)

			'登録済見積データ変数を初期化
			xstrMitumoriNum = ""
			xstrKaikeiTanni = ""

			'登録済見積データ変数をセット
			If CStr(xstrShoriRitu) = "100" Or CStr(xstrShoriRitu) = "200" Then
				'DB接続解除
				Call cfCloseDatabase()
				'DB再接続
				If cfConnectDatabaseSecond = False Then
					Response.End
				End If
				'--------------------------------------------------
				' 登録済見積データを取得
				'--------------------------------------------------
				xSql = ""
				xSql = xSql & "SELECT 見積書番号"
				xSql = xSql & "     , 会計単位"
				xSql = xSql & "  FROM WUR_Kアップロード成功見積書 WITH(NOLOCK) "
				xSql = xSql & " WHERE SESSIONID = '" & xstrSessionId & "'"
				xSql = xSql & "   AND 作成日時  = '" & xstrWorkDateTime & "'"
				Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "(ajax_reload_upload_exe.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
						Call asReturn(999)
					Case SQL_SUCCESS
						'データ有りの場合
						xstrKaikeiTanni = xTempTbl(1, 0)	'会計単位
						For xIdx = 0 To Ubound(xTempTbl, 2)
							If xstrMitumoriNum <> "" Then
								'カンマ区切り
								xstrMitumoriNum = xstrMitumoriNum & ","	'←JavaScriptで改行コードに再セットさせる
							End If
							xstrMitumoriNum = xstrMitumoriNum & xTempTbl(0, xIdx)	'見積書番号
						Next
				End Select
			End If
			Call asReturn(xstrShoriRitu)
			
	End Select
%>

<%
Function afSetUploadFile()
'************************************************************************
'*  関数名      : Function afSetUploadFile()
'*  機能概要    : ファイルのアップロード(BASP使用版)
'*  引数        : 無し
'*  戻り値      : True:成功  False:失敗
'*  備考        :
'*  更新履歴    : Rev 12.11.6 新規作成 by 神田
'*              : Rev 13.10.9  No.13_017 国分(商品検索改修) アップロード処理のバグ修正 by 吉村
'************************************************************************
Dim xFolderName		'フォルダ名
Dim xFileDateName	'ファイル日付[yyyymmddhhnnss]
Dim xObjFso			'ファイルシステムオブジェクト
Dim xTempPath		'パス名
Dim xBary
Dim xObjNTFile
Dim xFile
Dim xFileSize
Dim xLen
	
	afSetUploadFile = False
	xstrErrorCode   = 999
	
On Error Resume Next
	
	'ファイル日付をセット
	xFileDateName = cfSetDatetime()
	xFileDateName = Left(xFileDateName,4) & Mid(xFileDateName,6,2) & Mid(xFileDateName,9,2) & Mid(xFileDateName,12,2) & Mid(xFileDateName,15,2) & Right(xFileDateName,2)
	
	'フォルダ名称をセット
	xFolderName = Right("00000000" & CStr(session("wk_comcd")),8)
	xFolderName = xFolderName & Right("0000" & CStr(session("wk_brccd")),4) & xFileDateName & Session("ComType") & ASPIT_TYPE
	xFolderName = "apcsv" & xFolderName
	
	'アップロードするフォルダを作成
	Set xObjFso  = Server.CreateObject("Scripting.FileSystemObject")
	xTempPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderName & "\"
	If xObjFso.FolderExists(xTempPath) = False Then
		xObjFso.CreateFolder(xTempPath)
	End If
	Set xObjFso = Nothing
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afSetUploadFile(ajax_reload_upload_exe.asp):アップロードするフォルダの作成に失敗しました。" & err.Description, "Error", SESSION("PROCID"))
		Exit Function
	End If
	
	xBary = Request.BinaryRead(Request.TotalBytes)
	Set xObjNTFile = Server.CreateObject("BASP21")
	xFile = xObjNTFile.FormFileName(xBary,"filUploadFile")
	'Call csOutputLogTxt(err.number, "afSetUploadFile(ajax_reload_upload_exe.asp):【xFile】" & xFile & " : " & err.Description, "Debug", SESSION("PROCID"))
	
	If xFile = "" Then
		Call csOutputLogTxt(err.number, "afSetUploadFile(ajax_reload_upload_exe.asp):ファイルの取得に失敗しました。", "Error", SESSION("PROCID"))
		Set xObjNTFile = Nothing
		Exit Function
	End If
	'Call csOutputLogTxt(err.number, "afSetUploadFile(ajax_reload_upload_exe.asp):【InstrRev(xFile, ""\"")】" & InstrRev(xFile, "\") & " : " & err.Description, "Debug", SESSION("PROCID"))
	If InstrRev(xFile, "\") > 0 Then
		If xFile <> Mid(xFile, InstrRev(xFile, "\")) Then
			xFile = Mid(xFile, InstrRev(xFile, "\") + 1)
		End If
	End If
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afSetUploadFile(ajax_reload_upload_exe.asp):ファイル名称の取得に失敗しました。" & err.Description, "Error", SESSION("PROCID"))
		Set xObjNTFile = Nothing
		Exit Function
	End If
	
	'ファイルサイズチェック
	xFileSize = xObjNTFile.FormFileSize(xBary, "filUploadFile")
	If xFileSize <= 0 Then
		'データ存在無し
		Call csOutputLogTxt(err.number, "afSetUploadFile(ajax_reload_upload_exe.asp):ファイルサイズが0です。", "Error", SESSION("PROCID"))
		xstrErrorCode = 998
		Exit Function
	End If
	
	xLen = xObjNTFile.FormSaveAs(xBary,"filUploadFile", Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderName & "\" & xFile)
	If xLen < 0 Then
		Call csOutputLogTxt(err.number, "afSetUploadFile(ajax_reload_upload_exe.asp):サーバー(" & Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderName & "\)へのファイル配置に失敗しました。", "Error", SESSION("PROCID"))
		Set xObjNTFile = Nothing
		Exit Function
	End If
	Set xObjNTFile = Nothing
	
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afSetUploadFile(ajax_reload_upload_exe.asp):予期せぬエラーが発生しました。" & err.Description, "Error", SESSION("PROCID"))
		Exit Function
	End If
	
	afSetUploadFile = True
	xstrErrorCode   = 0
	xstrFileName    = xFile
	xstrFilePath    = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderName
	
End Function
%>

<%
Sub asReturn(xReturnCode)
'************************************************************************
'*  関数名　　: Sub asReturn() 
'*  機能概要　: 呼び出し元にコードを返却する
'*  引数　　　: xReturnCode：返却コード
'*  備考　　　: 
'*  更新履歴　: Rev12.11.6 新規作成 by 神田
'************************************************************************
	'DB接続解除
	Call cfCloseDatabase
	'HTMLレスポンスの生成
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
	<input type="hidden" id="idUploadExeShoriJokyou" value="<%= xReturnCode %>">
	<input type="hidden" id="idUploadExeFileName"    value="<%= xstrFileName %>">
	<input type="hidden" id="idUploadExeFilePath"    value="<%= xstrFilePath %>">
	<input type="hidden" id="idUploadExeErrFileName" value="<%= Replace(xstrFileName, ".csv", "") & "_Error.csv" %>">
	<input type="hidden" id="idUploadExeMitumoriNum" value="<%= xstrMitumoriNum %>">
	<input type="hidden" id="idUploadExeKaikeiTanni" value="<%= xstrKaikeiTanni %>">
<%
	If xblnStartFlag Then
%>
	<script type="text/javascript">
	<!--
	<%	If xReturnCode = 999 Then%>
		parent.afDisplayMessage_UploadLayer("<%= MSG_ERR001%>");
	<%	ElseIf xReturnCode = 998 Then%>
		parent.afDisplayMessage_UploadLayer("<%= P_CON_MSG_UPLOAD_DATA_NONE%>");
	<%	Else%>
		parent.document.frmUploadForProgress.hidSessionId.value    = "<%= xstrSessionId%>";
		parent.document.frmUploadForProgress.hidWorkDateTime.value = "<%= xstrWorkDateTime%>";
		parent.asDisplayProgress_UploadLayer();
		parent.afAjax_ReloadUploadLayer(1);
	<%	End If%>
	// -->
	</script>
<%
	End If
	Response.End()
End Sub
%>

