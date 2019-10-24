<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../tmf990/const.asp"-->

<%
'************************************************************************
'*  ファイル名  : upload_layer_ajax_upload.asp
'*  機能概要    : アップロード処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'*              : Rev 19.9.20 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'************************************************************************
    Dim apstrFileName       '送信ファイル名
    Dim apobjFSO            'FileSystemObject
    Dim apobjBASP           'BASP
    Dim apBarray            'Request.BinaryReadメソッドで読込んだフォーム全体の内容。
    Dim apstrTempPath

    Dim apblnMenuPointFlg   'True：ポイントソフト社 , Flase：ポイントソフト社以外
    Dim aplngRecCnt
    Dim apstrMessage
    Dim aplngErrCd
    Dim apstrErrMsg
    Dim apstrDispMessage
    Dim aplngTani
    Dim aplngTaishoData
    Dim apstrCreateDate 

    Call csCollectOperationLog("アップロード実行")

    Set apobjFSO  = Server.CreateObject("Scripting.FileSystemObject")
    Set apobjBASP = Server.CreateObject("BASP21")

    apstrLogName = SESSION("PROCID")

	'--------------------------------------------------------
	'主処理
	'--------------------------------------------------------
	Call asMain

	'--------------------------------------------------------
    '開放処理
	'--------------------------------------------------------
    Set apobjFSO = Nothing
    Set apobjBASP = Nothing

Sub asMain

    err.Clear

	'--------------------------------------------------
	'ファイル読込
	'--------------------------------------------------
	If afBinaryRead() = False Then
		Call asMsgHtml(MSG_ERR040)
		Exit Sub
	End If

	'--------------------------------------------------
	'ファイル名取得
	'--------------------------------------------------
	If afGetFileName() = False Then
		Call asMsgHtml(MSG_ERR040)
		Exit Sub
	End If

	'--------------------------------------------------
    'ファイルアップロード
	'--------------------------------------------------
	If Not afUploadFile() Then
		Call asMsgHtml(apstrMessage)
		Exit Sub
	End IF

	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Exit Sub
	End If

	'--------------------------------------------------
	'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注登録
	'--------------------------------------------------
    aplngErrCd = 0
	If afInsULLog() = False Then
		Call cfCloseDatabase
		Call asMsgHtml(apstrMessage)
		Exit Sub
	End If

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	'--------------------------------------------------
	'ﾊﾞｯﾁ起動
	'--------------------------------------------------
	If Not afExecuteBatch() Then
		Call asMsgHtml(MSG_ERR040)
		Exit Sub
	End IF


    If (apblnMenuPointFlg) Then
        apstrDispMessage = "ファイルを送信しました（ポイントソフト社フォーマット）。"
    Else
        apstrDispMessage = "ファイルを送信しました。"
    End If

    apstrDispMessage = apstrDispMessage & "<br><br>正常に更新されたかデータを確認してください。<br>または結果メールを確認してください。"

    Call asMsgHtml(apstrDispMessage)

End Sub

Function afBinaryRead
'************************************************************************
'*	関数名	    : afBinaryRead
'*	機能概要	: ファイル読込
'*	引数		: 無し
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************

    apBarray        = Request.BinaryRead(Request.TotalBytes)

	'エラー検出
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afBinaryRead(upload_layer_ajax_upload.asp):ファイル読込に失敗:" & err.Description, "Error",apstrLogName)
		Exit Function
	End If

	'正常終了
    afBinaryRead = True

End Function


Function afGetFileName()
'************************************************************************
'*	関数名	    : afGetFileName
'*	機能概要	: ファイル名取得
'*	引数		: 無し
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************

	'ファイルパス取得
    apstrFileName   = apobjBASP.FormFileName(apBarray,"nameFilePath")
    apstrCreateDate = apobjBASP.Form(apBarray,"hidCreateDate")
    aplngTani       = CLng(apobjBASP.Form(apBarray,"hidTani"))
    aplngTaishoData = CLng(apobjBASP.Form(apBarray,"hidTaishoData"))

	If apstrFileName <> "" Then
		If InstrRev(apstrFileName, "\") <> 0 Then
			If apstrFileName <> Mid(apstrFileName, InstrRev(apstrFileName, "\")) Then
				apstrFileName = Mid(apstrFileName, InstrRev(apstrFileName, "\") + 1)
			End If
		End If

		'エラー検出
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "afGetFileName(upload_layer_ajax_upload.asp):ファイル名取得に失敗:" & err.Description & "ファイルパス：" & xstrFilePath , "Error",apstrLogName)
			Exit Function
		End If
	End If


	'正常終了
    afGetFileName = True

End Function

Function afUploadFile
'************************************************************************
'*	関数名	    : Sub afUploadFile
'*	機能概要	: アップロード処理
'*	引数		: 無し
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'*              : Rev 19.9.20 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'************************************************************************
	Dim xFolderNm
	Dim strFromPath1
	Dim rc
	Dim xFileSize
    Dim xHeader
    Dim xobjFile
    Dim xFileNme
    Dim xintFcMode

    afUploadFile = False
    
    xintFcMode = CLng(Right(SESSION("PROCID"),1))
    
    '保存フォルダ名生成
	xFolderNm = Right("00000000" & CStr(session("wk_comcd")),8)
	xFolderNm = xFolderNm & right("0" & len(session.SessionID),2) & right("00000000000000000000" & session.SessionID,20) & replace(replace(replace(apstrCreateDate,"/",""),":","")," ","") & Session("ComType") & ASPIT_TYPE
	xFolderNm = "apcsv" & xFolderNm

	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************
	apstrTempPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderNm
	'保存先フォルダ作成
	If apobjFSO.FolderExists(apstrTempPath) = False Then
		apobjFSO.CreateFolder(apstrTempPath)
    Else
        'フォルダが存在すれば、エラーとする
        Exit Function
	End If
	
	'ファイルサイズチェック
	xFileSize = apobjBASP.FormFileSize(apBarray,"nameFilePath")
	If xFileSize = 0 Then
		Call csOutputLogTxt(err.number, "afUploadFile(upload_layer_ajax_upload.asp):ファイルアップロードに失敗:空ファイル", "Error",apstrLogName)
		Exit Function
	End If

    'ファイルをAPサーバーに保存
    rc = apobjBASP.FormSaveAs(apBarray,"nameFilePath", Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderNm & "\" & apstrFileName)

	'---------------------------
	'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙのｺﾋﾟｰ・削除
	'---------------------------
	If apstrFileName <> "" Then
		'一時ﾌｧｲﾙ指定
		strFromPath1 = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderNm & "\" & apstrFileName
      
    Else
		afUploadFile = False
		Exit Function
	End If
	
	'エラー検出
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUploadFile(upload_layer_ajax_upload.asp):ファイルアップロードに失敗:" & err.Description, "Error",apstrLogName)
		aplngErrCd = ERR.NUMBER
        apstrErrMsg = err.description
        Exit Function
    Else
		aplngErrCd = 0
        apstrErrMsg = "正常に送信されました"
	End If

	'------------------------------------
	'ファイル判定＆データ件数取得
	'------------------------------------
    Set xobjFile = apobjFSO.OpenTextFile(strFromPath1, P_CON_FORREADING)

    aplngRecCnt = 0

	Do While Not xobjFile.AtEndOfStream
		xHeader = xobjFile.ReadLine     
        If (aplngRecCnt = 0) Then
            'ヘッダー行でポイントソフト社仕様の判定
            If InStr(1,xHeader,P_CON_MENU_POINT) > 0 Or InStr(1,xHeader,P_CON_MENU_POINT_NEW) > 0Then
                'ポイントソフト社仕様
                apblnMenuPointFlg = True

                If (aplngTani = P_CON_TANI_GYOTAI or aplngTaishoData = P_CON_TAISHO_MENUBUMON) Then
                    If xintFcMode = G_CON_FC_MODE_NORMAL Then
                        apstrMessage = "ポイントソフト社フォーマットのデータをアップロードする場合は<br>単位：店舗メニュー、対象データ：メニューを選択して下さい"
                        Exit Function
                    Else
                        apstrMessage = "ポイントソフト社フォーマットのデータをアップロードする場合は<br>データ区分：店舗メニューを選択して下さい"
                        Exit Function
                    End If
                End If
            Else
                '通常ファイル
                apblnMenuPointFlg = False
            End If
        End If
		aplngRecCnt = aplngRecCnt + 1				'行数のカウントアップ
	Loop

    aplngRecCnt = aplngRecCnt - 1

    Set xobjFile = Nothing

    If (aplngTani = P_CON_TANI_GYOTAI) Then
    '業態
        If (aplngTaishoData = P_CON_TAISHO_MENU) Then
            xFileNme = "menu.csv"
        Else
            xFileNme = "menubumon.csv"
        End If
    Else
    '店舗
        If (aplngTaishoData = P_CON_TAISHO_MENU) Then
            xFileNme = "tenpomenu.csv"
        Else
            xFileNme = "tenpomenubumon.csv"
        End If
    End If

    If apobjFSO.GetFile(strFromPath1).Name <> xFileNme Then
        apobjFSO.GetFile(strFromPath1).Name = xFileNme
    End If


	'正常終了
	afUploadFile = True
	
End Function

Function afInsULLog
'************************************************************************
'*	関数名	    : function afInsULLog
'*	機能概要	: L_ﾃﾞｰﾀ送受信登録
'*	引数		: 無し
'*	戻り値		: True:正常時、False:異常時 
'*	備考		:
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xCnt
    Dim xResultCode

	afInsULLog = False
	
	'SQL文生成
	Set xParameterList = New ParameterList	
	xSql = ""
	xSql = xSql & "INSERT INTO L_ﾃﾞｰﾀ送受信 "
	xSql = xSql & "( 仕入先CD"
	xSql = xSql & ", ﾕｰｻﾞID"
	xSql = xSql & ", 処理区分"
	xSql = xSql & ", 処理時間"
	xSql = xSql & ", 処理ｽﾃｰﾀｽ"
	xSql = xSql & ", 処理MSG"
	xSql = xSql & ", ﾚｺｰﾄﾞ件数"
	xSql = xSql & ")"
	xSql = xSql & " VALUES "
	xSql = xSql & "( ?" '仕入先CD
	xSql = xSql & ", ?" 'ﾕｰｻﾞID
	xSql = xSql & ", ?" '処理区分
	xSql = xSql & ", ?" '処理時間
	xSql = xSql & ", ?" '処理ｽﾃｰﾀｽ
	xSql = xSql & ", ?" '処理MSG
	xSql = xSql & ", ?" 'ﾚｺｰﾄﾞ件数
	xSql = xSql & ")"

	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)   '仕入先CD
	Call xParameterList.AddVarchar(Session("LogonID"), 8)       'ﾕｰｻﾞID
	Call xParameterList.AddNumeric(P_SHORI_KBN, 2, 0)             '処理区分
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)         '処理時間
	Call xParameterList.AddNumeric(aplngErrCd, 5, 0)            '処理ｽﾃｰﾀｽ
	Call xParameterList.AddVarchar(apstrErrMsg, 1000)           '処理MSG
	Call xParameterList.AddNumeric(aplngRecCnt, 5, 0)           'ﾚｺｰﾄﾞ件数

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afInsULLog(upload_layer_ajax_upload.asp):insert", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

	Set xParameterList = Nothing
	
	'正常終了
	afInsULLog = True
	
End Function
Function afExecuteBatch()
'************************************************************************
'*	関数名			: Function afExecuteBatch
'*	機能概要		: バッチ処理を実行する
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
	Dim xWshShell
	Dim xExe
	Dim xExeNm
    Dim xintFcMode

	afExecuteBatch = False

    xintFcMode = CLng(Right(SESSION("PROCID"),1))

	xExe = ""
	'--------------------------------------------------
	' バッチ処理EXEを実行
	'   引数１．指定ﾌｧｲﾙﾊﾟｽ
	'   引数２．ﾕｰｻﾞID
	'--------------------------------------------------

    If (apblnMenuPointFlg) Then
    'ポイントソフト社
        xExeNm = "BATCH\TMPA20\TMPA20.exe "
	    xExe = SERVER_EXEPATH & xExeNm & apstrTempPath & Right("        " & Session("LogonID"),8)

    Else
        'ポイントソフト社以外
        If xintFcMode = G_CON_FC_MODE_NORMAL Then  '本部ログイン時
            If (aplngTani = P_CON_TANI_GYOTAI) Then
                If (aplngTaishoData = P_CON_TAISHO_MENU) Then
                '業態メニュー/メニュー
                    xExeNm = "gmpd80.exe "
                Else
                '業態メニュー/メニュー部門
                    xExeNm = "gmpa10.exe "
                End If
            Else
                If (aplngTaishoData = P_CON_TAISHO_MENU) Then
                '店舗メニュー/メニュー
                    xExeNm = "gmp990.exe "
                Else
                '店舗メニュー/メニュー部門
                    xExeNm = "gmpc40.exe "
                End If
            End If
        Else  'ジーログイン時
            If (aplngTaishoData = P_CON_TAISHO_MENU) Then
            '店舗メニュー
                xExeNm = "gmp990.exe "
            Else
            '店舗メニュー部門
                xExeNm = "gmpc40.exe "
            End If
        End If

	    xExe = SERVER_EXEPATH & xExeNm & apstrTempPath & Right("        " & Session("LogonID"),8)

    End If

    'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afExecuteBatch(upload_layer_ajax_upload.asp):バッチ起動に失敗:" & err.Description, "Error",apstrLogName)
		Exit Function
	End If
	
	'正常終了
	afExecuteBatch = True
	
End Function
Sub asMsgHtml(vstrMsg)
'************************************************************************
'*  関数名      : Sub asMsgHtml() 
'*  機能概要    : エラーメッセージ表示
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'CSS読み込み
Call csIncludeCommonCssHtmlHeader()
'Javascript読込
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<link rel="StyleSheet" type="text/css" href="../tmf990/program.css">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<table width="100%" height="70%">
<tr>
	<td class="forMessage cell_center">
		<%= vstrMsg%>
	</td>
</tr>
</table>

</body>
</html>
<%
End Sub
%>
