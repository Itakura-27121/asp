<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf730/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : preview_ajax.asp
'*  機能概要    : 帳票出力処理のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim bHeaderAdded			'SendHTMLHeader内で使用するグローバル変数・
	Dim aplngKigyoCd			'企業CD
	Dim apstrKigyoName			'企業名称
	Dim apstrPdfType			'"tmf730_1":オーダーブック、"tmf730_2":受注条件一覧、"PdfDownload":PDFダウンロード
	Dim apstrLastUpdateDate		'最終更新日
	Dim apintDisplayPattern		'表示パターン
	Dim apintDisplayCodeType	'表示食材コード
	Dim apintOutputUnit			'出力単位
	Dim apstrKijunDate			'基準日
	Dim apstrKijunDate_Head		'基準日(ヘッダ用)
	Dim apstrPdfName			'PDFファイル名
	Dim apstrMessage			'結果メッセージ（正常時は空文字）
	Dim objBASP
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	'POSTされた値を取得
	'--------------------------------------------------
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName			= cfRequestToCStr("strLogName")
	aplngKigyoCd			= cfRequestToCLng("lngKigyoCd", 0)
	apstrKigyoName			= cfRequestToCStrWithBASP("strKigyoName", objBASP)
	apstrPdfType			= cfRequestToCStr("strPdfType")
	apstrLastUpdateDate		= cfRequestToCStrWithBASP("strLastUpdateDate", objBASP)
	apintDisplayPattern		= cfRequestToCInt("intDisplayPattern", P_CON_DISPLAY_PATTERN_HEAD_0_LF_0)
	apintDisplayCodeType	= cfRequestToCInt("intDisplayCodeType", P_CON_DISPLAY_CODE_TYPE_JISHA_CODE)
	apintOutputUnit			= cfRequestToCInt("intOutputUnit", P_CON_OUTPUT_UNIT_KIGYO)
	apstrKijunDate			= cfRequestToCStr("strKijunDate")
	apstrKijunDate_Head		= "基準日：" & cfYear(apstrKijunDate) & "年" & cfMonth(apstrKijunDate) & "月" & cfDay(apstrKijunDate) & + "日"
	apstrPdfName			= ""
	apstrMessage			= MSG_ERR001
	Set objBASP = Nothing
On Error GoTo 0
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	If apstrPdfType = P_CON_PDF_TYPE_PDF_DOWNLOAD Then
		Call asMain_PdfDownload()
	Else
		Call asMain_Preview()
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_Preview()
	
Sub asMain_PdfDownload()
'************************************************************************
'*  関数名      : Sub asMain_PdfDownload()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim objWScript
	Dim objFSO
	Dim objBASP
	Dim xstrPdfName1
	Dim xstrPdfName2
	Dim xstrZipName
	Dim xstrKijunDate
	Dim xstrZipPath
	Dim xstrPdfPath1
	Dim xstrPdfPath2
	Dim xExe
	Dim xFlg
	
	'--------------------------------------------------
	' Pdfファイル作成
	'--------------------------------------------------
	
	'オーダーブック
	apstrPdfType = P_CON_PDF_TYPE_ORDERBOOK
	Call asMain_Preview()
	If apstrMessage = "" Then
		xstrPdfName1 = apstrPdfName
		apstrPdfName = ""
	Else
		'エラー
		apstrPdfType = P_CON_PDF_TYPE_PDF_DOWNLOAD
		Exit Sub
	End If
	
	'受注条件一覧
	apstrPdfType = P_CON_PDF_TYPE_JUCHU_JOKEN_ICHIRAN
	Call asMain_Preview()
	If apstrMessage = "" Then
		xstrPdfName2 = apstrPdfName
		apstrPdfName = ""
	Else
		'エラー
		apstrPdfType = P_CON_PDF_TYPE_PDF_DOWNLOAD
		Exit Sub
	End If
	
	apstrPdfType = P_CON_PDF_TYPE_PDF_DOWNLOAD
	
	'--------------------------------------------------
	' Zipファイル作成
	'--------------------------------------------------
On Error Resume Next
	Set objFSO  = Server.CreateObject("Scripting.FileSystemObject")
	xstrZipName = Right("00000000" & Trim(Session("wk_ComCd")), 8) & Right("0000" & Trim(Session("wk_BrcCd")), 4)
	xstrZipName = xstrZipName & cfFormatDateTime_YYYYMMDDHHMMSS(Now)
	If Not objFSO.FolderExists(RPT_OUTPUT_PATH & "\" & xstrZipName) Then
		objFSO.CreateFolder(RPT_OUTPUT_PATH & "\" & xstrZipName)
	End If
	xstrKijunDate = Replace(apstrKijunDate, "/", "")
	xstrZipPath = RPT_OUTPUT_PATH & "\" & xstrZipName & ".zip"
	xstrPdfPath1 = RPT_OUTPUT_PATH & "\" & xstrZipName & "\オーダーブック_" & apstrKigyoName & "_" & xstrKijunDate & ".pdf"
	xstrPdfPath2 = RPT_OUTPUT_PATH & "\" & xstrZipName & "\メーカー別受注条件一覧_" & apstrKigyoName & "_" & xstrKijunDate & ".pdf"
	objFSO.MoveFile RPT_OUTPUT_PATH & "\" & xstrPdfName1, xstrPdfPath1
	objFSO.MoveFile RPT_OUTPUT_PATH & "\" & xstrPdfName2, xstrPdfPath2

	xExe = ""
	'★exeをSRC直下から個別フォルダに移動させ、以下の呼び出しパスを修正すること★
	xExe = xExe & SERVER_EXEPATH & "TWP290.exe"
	xExe = xExe & " """ & xstrZipPath & """"
	xExe = xExe & " """ & xstrPdfPath1 & """"
	xExe = xExe & " """ & xstrPdfPath2 & """"
	Call csOutputLogDebug("asMain_PdfDownload(preview_ajax.asp)", "【Exe】" & xExe, apblnConst_DebugMode)
	
	'EXE実行
	Set objWScript = Server.CreateObject("WScript.Shell")
	objWScript.Run xExe
	Set objWScript = Nothing
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "asMain_PdfDownload(preview_ajax.asp):バッチ起動に失敗:" & err.Description & "【Exe】" & xExe, "Error", apstrLogName)
		apstrMessage = MSG_ERR022
		Set objFSO = Nothing
		Exit Sub
	End If
	
	'Zipファイルが排他状態で開けるまで、待ち合わせ
	Set objBASP = Server.CreateObject("BASP21")
	xFlg = False
	Do Until xFlg
		objBASP.sleep 10
		objFSO.OpenTextFile(xstrZipPath, 8, False).Close
		xFlg = (Err.Number = 0)
	Loop
	Set objBASP = Nothing
	Set objFSO = Nothing
	
	apstrPdfName = xstrZipName & ".zip"
	
End Sub


Sub asMain_Preview()
'************************************************************************
'*  関数名      : Sub asMain_Preview()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xstrWorkCreateDate			'ワーク作成日時
	Dim xSql
	Dim xWhichRpt
	Dim objSvfAccessor
	
	xstrWorkCreateDate = cfSetDatetime()
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, xstrWorkCreateDate)
	End If
	
	'--------------------------------------------------------
	' ワーク作成
	'--------------------------------------------------------
	Select Case apstrPdfType
	Case P_CON_PDF_TYPE_ORDERBOOK
		'[M_仕入先発注_オーダーブック表示条件]に登録or更新する
		If Not(afUpdateOrderbookDisplayJyoken(xstrWorkCreateDate)) Then
			apstrMessage = MSG_ERR001
			Exit Sub
		End If
		'[SVM_仕入先発注_オーダーブック]作成
		If Not(afCreateSVMWorkOrderBook(xstrWorkCreateDate)) Then
			apstrMessage = MSG_ERR001
			Exit Sub
		End If
	Case P_CON_PDF_TYPE_JUCHU_JOKEN_ICHIRAN
		'[SVM_仕入先発注_メーカー別受注条件一覧]作成
		If Not(afCreateSVMWorkJuchuJokenIchiran(xstrWorkCreateDate)) Then
			apstrMessage = MSG_ERR001
			Exit Sub
		End If
	End Select
	
	'--------------------------------------------------------
	' ワーク抽出ＳＱＬ構築
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " *"
	Select Case apstrPdfType
	Case P_CON_PDF_TYPE_ORDERBOOK
		xSql = xSql & " FROM [SVM_仕入先発注_オーダーブック] WITH(NOLOCK)"
	Case P_CON_PDF_TYPE_JUCHU_JOKEN_ICHIRAN
		xSql = xSql & " FROM [SVM_仕入先発注_メーカー別受注条件一覧] WITH(NOLOCK)"
	End Select
	xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
	xSql = xSql & " AND [作成日時] = '" & xstrWorkCreateDate & "'"
	xSql = xSql & " ORDER BY [表示順]"
	
	'--------------------------------------------------------
	' データ存在チェック
	'--------------------------------------------------------
	Select Case cfIsExistData_Param(xSql, Nothing, "asMain_Preview(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Exit Sub
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		Exit Sub
	End Select
	
	'--------------------------------------------------------
	' 帳票出力処理実行
	'--------------------------------------------------------
	Set objSvfAccessor = New SvfAccessor
	objSvfAccessor.pLayoutFileName = apstrPdfType & ".xml"
	objSvfAccessor.pSql = xSql
	objSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	apstrPdfName = objSvfAccessor.Execute()
	xWhichRpt = CInt(Request.QueryString("cboReport"))
	Call csOutputLogDebug("asMain_Preview(preview_ajax.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, apblnConst_DebugMode)
	Set objSvfAccessor = Nothing
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, xstrWorkCreateDate)
	End If
	
	If apstrPdfName = "" Then
		'出力エラー
		apstrMessage = MSG_ERR055
		Call csInsErrRepLog(err.Description,err.number)
		Call csInsErrLog(1,err.Description)
	Else
		'正常終了
		apstrMessage = ""
	End If
	
End Sub


Function afUpdateOrderbookDisplayJyoken(ByVal vstrUpdateDate)
'************************************************************************
'*  関数名      : Function afUpdateOrderbookDisplayJyoken
'*  機能概要    : [M_仕入先発注_オーダーブック表示条件]に登録or更新する
'*  引数        : ByVal vstrUpdateDate : 更新日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim objBASP
	
	afUpdateOrderbookDisplayJyoken = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [M_仕入先発注_オーダーブック表示条件] SET"
	xSql = xSql & " [表示パターン] = ?"
	xSql = xSql & ",[表示食材コード] = ?"
	xSql = xSql & ",[出力単位] = ?"
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddNumeric(apintDisplayPattern, 1, 0)		'表示パターン, numeric(1,0)
	Call xParameterList.AddNumeric(apintDisplayCodeType, 1, 0)		'表示食材コード, numeric(1,0)
	Call xParameterList.AddNumeric(apintOutputUnit, 1, 0)			'出力単位, numeric(1,0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(vstrUpdateDate, 19)				'更新日付, varchar(19)
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD, numeric(8,0)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateOrderbookDisplayJyoken(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	If xRcdCount = 0 Then
		xParameterList.Clear()
		
		'SQL文
		xSql = ""
		xSql = xSql & "INSERT INTO [M_仕入先発注_オーダーブック表示条件] "
		xSql = xSql & "([仕入先CD]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[表示パターン]"
		xSql = xSql & ",[表示食材コード]"
		xSql = xSql & ",[出力単位]"
		xSql = xSql & ",[ﾕｰｻﾞID]"
		xSql = xSql & ",[更新日付]"
		xSql = xSql & ")"
		xSql = xSql & " VALUES "
		xSql = xSql & "(?"
		xSql = xSql & ",?"
		xSql = xSql & ",?"
		xSql = xSql & ",?"
		xSql = xSql & ",?"
		xSql = xSql & ",?"
		xSql = xSql & ",?"
		xSql = xSql & ")"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD, numeric(8,0)
		Call xParameterList.AddNumeric(apintDisplayPattern, 1, 0)		'表示パターン, numeric(1,0)
		Call xParameterList.AddNumeric(apintDisplayCodeType, 1, 0)		'表示食材コード, numeric(1,0)
		Call xParameterList.AddNumeric(apintOutputUnit, 1, 0)			'出力単位, numeric(1,0)
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID, varchar(8)
		Call xParameterList.AddVarchar(vstrUpdateDate, 19)				'更新日付, varchar(19)
		
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateOrderbookDisplayJyoken(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	
	Set xParameterList = Nothing
	
	afUpdateOrderbookDisplayJyoken = True
	
End Function


Function afCreateSVMWorkOrderBook(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afCreateSVMWorkOrderBook
'*  機能概要    : [SVM_仕入先発注_オーダーブック]作成
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 結構処理が複雑になってしまった。
'*              : 概要を説明すると、
'*              :  １．明細データ行を一括登録
'*              :  ２．Noの採番（１の処理が複雑なので採番を後にした）
'*              :  ３．仕入先行が必要な場合に登録する
'*              :  ４．表示順をこの時点の暫定で採番する
'*              :  ５．登録データリストを取得する
'*              :  ６．改ページキーの更新を行う
'*              :  ６－１．キーブレークまたは行数がMAX_MEISAI_RECORDに到達したら改ページ処理を行う
'*              :  ６－２．改ページの追加によって、必要が発生した場合、仕入先行を追加する
'*              :  ７．仕入先行の追加がある場合、表示順を改めて採番する
'*              :  ８．ページ番号の採番
'*              : という処理手順
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Const MAX_MEISAI_RECORD = 25
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xRequireShiiresakiHeader
	Dim xRequireShiiresakiPageBreak
	Dim xRequireUpdateDisplayOrder
	Dim xTargetIdx
	Dim xShiiresakiDisplayOrder
	Dim xIdx
	Dim xPage
	Dim xCount
	Dim xTempTempo
	Dim xTempShiiresaki
	Dim xFlagPageReset
	Dim xRecordType
	Dim xCountOver
	
	afCreateSVMWorkOrderBook = False
	
	Select Case apintDisplayPattern
	Case P_CON_DISPLAY_PATTERN_HEAD_0_LF_0
		xRequireShiiresakiHeader = False
		xRequireShiiresakiPageBreak = False
	Case P_CON_DISPLAY_PATTERN_HEAD_0_LF_1
		xRequireShiiresakiHeader = False
		xRequireShiiresakiPageBreak = True
	Case P_CON_DISPLAY_PATTERN_HEAD_1_LF_0
		xRequireShiiresakiHeader = True
		xRequireShiiresakiPageBreak = False
	Case P_CON_DISPLAY_PATTERN_HEAD_1_LF_1
		xRequireShiiresakiHeader = True
		xRequireShiiresakiPageBreak = True
	End Select
	
	'明細データ行登録
	If Not(afCreateSVMWorkOrderBook_InsertMeisai(vstrWorkCreateDate)) Then
		Exit Function
	End If
	
	'Noの採番
	If Not(afCreateSVMWorkOrderBook_UpdateMeisaiNo(vstrWorkCreateDate)) Then
		Exit Function
	End If
	
	'備考行登録
	If Not(afCreateSVMWorkOrderBook_InsertBikou(vstrWorkCreateDate)) Then
		Exit Function
	End If
	
	If xRequireShiiresakiHeader Then
		'仕入先行登録
		If Not(afCreateSVMWorkOrderBook_InsertShiiresaki(vstrWorkCreateDate)) Then
			Exit Function
		End If
	End If
	
	'表示順の採番(暫定)
	If Not(afCreateSVMWorkOrderBook_UpdateDisplayOrder(vstrWorkCreateDate)) Then
		Exit Function
	End If
	xRequireUpdateDisplayOrder = False
	
	Set xParameterList = New ParameterList
	'SQL文(改ページキー更新用の情報取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " CASE WHEN [SVM_仕入先発注_オーダーブック].[出力順] < 99999 THEN 0 ELSE [SVM_仕入先発注_オーダーブック].[仕入先CD] END AS 仕入先"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[レコード種別]"		'1
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[表示順]"			'2
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[店舗CD]"			'3
	xSql = xSql & " FROM [SVM_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [SVM_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & " WHERE [SVM_仕入先発注_オーダーブック].[SESSIONID] = ?"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[作成日時] = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [SVM_仕入先発注_オーダーブック].[店舗CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[出力順]"
	xSql = xSql & ",[M_仕入先].[仕入先名称]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[レコード種別]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afCreateSVMWorkOrderBook(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		afCreateSVMWorkOrderBook = True
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	For xIdx = 0 To UBound(xTempTbl, 2)
		If xIdx = 0 Then
			xPage = 1
			xCount = 0
			xTempTempo = CInt(xTempTbl(3, xIdx))
			xTempShiiresaki = CLng(xTempTbl(0, xIdx))
		End If
		
		xCount = xCount + 1
		If xCount > MAX_MEISAI_RECORD Or CLng(xTempTbl(3, xIdx)) <> xTempTempo Or (xRequireShiiresakiPageBreak And CLng(xTempTbl(0, xIdx)) <> xTempShiiresaki) Then
			If CLng(xTempTbl(3, xIdx)) <> xTempTempo Then
				xFlagPageReset = True
			Else
				xFlagPageReset = False
			End If
			'要改ページ
			xPage = xPage + 1
			'Call csOutputLogDebug("afCreateSVMWorkOrderBook(preview_ajax.asp)", err.Description & ":xCount=" & (xCount), apblnConst_DebugMode)
			'Call csOutputLogDebug("afCreateSVMWorkOrderBook(preview_ajax.asp)", err.Description & ":xPage=" & (xPage), apblnConst_DebugMode)
			'Call csOutputLogDebug("afCreateSVMWorkOrderBook(preview_ajax.asp)", err.Description & ":xTempTbl(0, xIdx)=" & (xTempTbl(0, xIdx)), apblnConst_DebugMode)
			'Call csOutputLogDebug("afCreateSVMWorkOrderBook(preview_ajax.asp)", err.Description & ":xTempTbl(1, xIdx)=" & (xTempTbl(1, xIdx)), apblnConst_DebugMode)
			'Call csOutputLogDebug("afCreateSVMWorkOrderBook(preview_ajax.asp)", err.Description & ":xTempTbl(2, xIdx)=" & (xTempTbl(2, xIdx)), apblnConst_DebugMode)
			'Call csOutputLogDebug("afCreateSVMWorkOrderBook(preview_ajax.asp)", err.Description & ":xTempTbl(3, xIdx)=" & (xTempTbl(3, xIdx)), apblnConst_DebugMode)
			xTempTempo = CInt(xTempTbl(3, xIdx))
			xTempShiiresaki = CLng(xTempTbl(0, xIdx))
			xRecordType = CInt(xTempTbl(1, xIdx))
			xCountOver = (xCount > MAX_MEISAI_RECORD)
			Select Case xRecordType
			Case 0
				xTargetIdx = xIdx
				xCount = 1
			Case 1
				xTargetIdx = xIdx - 1
				xCount = 2
			Case Else
				xTargetIdx = xIdx
				xCount = 1
			End Select
			If xRequireShiiresakiHeader Then
				If xRecordType < 2 And Not(xFlagPageReset) Then
					If CInt(xTempTbl(1, xTargetIdx - 1)) < 2 Then
						If xCountOver And xTempShiiresaki > 0 Then
							'仕入先行の追加挿入
							If Not(afCreateSVMWorkOrderBook_AddShiiresaki(vstrWorkCreateDate, xTempShiiresaki, xTempTempo, xPage)) Then
								Exit Function
							End If
							xRequireUpdateDisplayOrder = True
						End If
					Else
						xTargetIdx = xTargetIdx - 1
					End If
					xCount = xCount + 1
				End If
			End If
			'対象の表示順以降について改ページキーを更新する
			If Not(afCreateSVMWorkOrderBook_UpdatePageBreakKey(vstrWorkCreateDate, xTempTbl(2, xTargetIdx), xPage)) Then
				Exit Function
			End If
		End If
	Next
	
	If xRequireUpdateDisplayOrder Then
		'表示順の採番(確定)
		If Not(afCreateSVMWorkOrderBook_UpdateDisplayOrder(vstrWorkCreateDate)) Then
			Exit Function
		End If
	End If
	'ページ番号の採番
	If Not(afCreateSVMWorkOrderBook_UpdatePageCount(vstrWorkCreateDate)) Then
		Exit Function
	End If
	
	afCreateSVMWorkOrderBook = True
	
End Function


Function afCreateSVMWorkOrderBook_InsertMeisai(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afCreateSVMWorkOrderBook_InsertMeisai
'*  機能概要    : [SVM_仕入先発注_オーダーブック]作成・明細データ行登録
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afCreateSVMWorkOrderBook_InsertMeisai = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [SVM_仕入先発注_オーダーブック] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[仕入先食材CD]"
	xSql = xSql & ",[レコード種別]"
	xSql = xSql & ",[出力順]"
	xSql = xSql & ",[最終更新日]"
	xSql = xSql & ",[基準日]"
	xSql = xSql & ",[仕入先_1]"
	xSql = xSql & ",[仕入先_2]"
	xSql = xSql & ",[仕入先_3]"
	xSql = xSql & ",[仕入先_4]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[納品先_1]"
	xSql = xSql & ",[納品先_2]"
	xSql = xSql & ",[納品先_3]"
	xSql = xSql & ",[納品先_4]"
	xSql = xSql & ",[納品先_5]"
	xSql = xSql & ",[改ページキー]"
	xSql = xSql & ",[コード]"
	xSql = xSql & ",[名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[発注単位]"
	xSql = xSql & ",[仕入先表示行フラグ]"
	xSql = xSql & ",[備考行フラグ]"
	xSql = xSql & ",[下枠線非表示フラグ]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",(CASE WHEN ? >= [M_業者食材].[新発注先仕入先開始日] THEN [M_業者食材].[新発注先仕入先CD] ELSE [M_業者食材].[旧発注先仕入先CD] END) AS [仕入先CD]"
	Call xParameterList.AddVarchar(apstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
	xSql = xSql & ",[M_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & ",0 AS [レコード種別]"
	xSql = xSql & ",ISNULL(CONVERT(NUMERIC(5,0), [M_仕入先発注_オーダーブック].[出力順]), 99999) AS [出力順]"
	xSql = xSql & ",? AS [最終更新日]"
	xSql = xSql & ",? AS [基準日]"
	Call xParameterList.AddVarchar(apstrLastUpdateDate, 32)			'最終更新日, varchar(32)
	Call xParameterList.AddVarchar(apstrKijunDate_Head, 22)			'基準日, varchar(22)
	xSql = xSql & ",CASE WHEN ISNULL([M_仕入先営業所].[営業所名称],'') = ''"
	xSql = xSql & " THEN [M_仕入先].[仕入先名称]"
	xSql = xSql & " ELSE CONVERT(varchar(50),[M_仕入先].[仕入先名称] + ' ' + [M_仕入先営業所].[営業所名称])"
	xSql = xSql & " END AS [仕入先_1]"
	xSql = xSql & ",CONVERT(varchar(50), (CASE"
	xSql = xSql & " WHEN ISNULL([M_仕入先].[所在地郵便番号], '') = ''"
	xSql = xSql & " THEN ''"
	xSql = xSql & " ELSE '〒' + [M_仕入先].[所在地郵便番号] + ' '"
	xSql = xSql & " END) + [M_仕入先].[所在地1] + [M_仕入先].[所在地2]) AS [仕入先_2]"
	xSql = xSql & ",(CASE WHEN ISNULL([M_仕入先].[電話番号], '') = '' THEN '' ELSE 'TEL：' + [M_仕入先].[電話番号] END) AS [仕入先_3]"
	xSql = xSql & ",(CASE WHEN ISNULL(ISNULL(店舗自社情報.[表示自社FAX番号], [M_仕入先].[FAX番号]), '') = '' THEN '' ELSE 'FAX：' + ISNULL(店舗自社情報.[表示自社FAX番号], [M_仕入先].[FAX番号]) END) AS [仕入先_4]"
	xSql = xSql & ",[M_仕入先発注_オーダーブック].[企業CD]"
	xSql = xSql & ",CONVERT(varchar(42), [M_企業].[企業名称]) + '　様向け' AS [企業名称]"
	Select Case apintOutputUnit
	Case P_CON_OUTPUT_UNIT_KIGYO
		xSql = xSql & ",0 AS [店舗CD]"
		xSql = xSql & ",'' AS [納品先_1]"
		xSql = xSql & ",'' AS [納品先_2]"
		xSql = xSql & ",'' AS [納品先_3]"
		xSql = xSql & ",'' AS [納品先_4]"
		xSql = xSql & ",'' AS [納品先_5]"
	Case P_CON_OUTPUT_UNIT_TEMPO
		xSql = xSql & ",[M_仕入先営業所設定].[店舗CD]"
		xSql = xSql & ",CONVERT(varchar(50), CASE WHEN ISNULL(店舗自社情報.[宛先表示名称], '') = '' THEN [M_企業].[企業名称] + ' ' + [M_店舗].[店舗名称] ELSE 店舗自社情報.[宛先表示名称] END) AS [納品先_1]"
		xSql = xSql & ",CONVERT(varchar(50), '〒' + [M_店舗].[所在地郵便番号] + ' ' + [M_店舗].[所在地1]) AS [納品先_2]"
		xSql = xSql & ",CONVERT(varchar(50), CASE WHEN ISNULL([M_店舗].[所在地2], '') = ''"
		xSql = xSql & " THEN (CASE WHEN ISNULL([M_店舗].[電話番号], '') = '' THEN '' ELSE 'TEL：' + [M_店舗].[電話番号] END)"
		xSql = xSql & " ELSE [M_店舗].[所在地2]"
		xSql = xSql & " END) AS [納品先_3]"
		xSql = xSql & ",CONVERT(varchar(50), CASE WHEN ISNULL([M_店舗].[所在地2], '') = ''"
		xSql = xSql & " THEN (CASE WHEN ISNULL([M_店舗].[FAX番号], '') = '' THEN '' ELSE 'FAX：' + [M_店舗].[FAX番号] END)"
		xSql = xSql & " ELSE (CASE WHEN ISNULL([M_店舗].[電話番号], '') = '' THEN '' ELSE 'TEL：' + [M_店舗].[電話番号] END)"
		xSql = xSql & " END) AS [納品先_4]"
		xSql = xSql & ",CONVERT(varchar(50), CASE WHEN ISNULL([M_店舗].[所在地2], '') = ''"
		xSql = xSql & " THEN ''"
		xSql = xSql & " ELSE (CASE WHEN ISNULL([M_店舗].[FAX番号], '') = '' THEN '' ELSE 'FAX：' + [M_店舗].[FAX番号] END)"
		xSql = xSql & " END) AS [納品先_5]"
	End Select
	xSql = xSql & ",1 [改ページキー]"
	If apintDisplayCodeType = P_CON_DISPLAY_CODE_TYPE_KIGYO_SHOKUZAI Then
		xSql = xSql & ",ISNULL([M_仕入先発注_オーダーブック].[企業食材CD], '') AS [コード]"
	Else
		xSql = xSql & ",ISNULL([M_仕入先発注_オーダーブック].[仕入先食材CD], '') AS [コード]"
	End If
	xSql = xSql & ",CONVERT(varchar(40),[M_業者食材].[食材名]) AS [名称]"
	xSql = xSql & ",[M_業者食材].[規格]"
	xSql = xSql & ",dbo.fn_FormatNumeric([M_業者食材].[入数]) AS [入数]"
	xSql = xSql & ",'ケース・バラ' AS [発注単位]"
	xSql = xSql & ",0 AS [仕入先表示行フラグ]"
	xSql = xSql & ",0 AS [備考行フラグ]"
	xSql = xSql & ",CASE WHEN ISNULL([M_仕入先発注_オーダーブック].[オーダーブック表示備考], '') = ''"
	xSql = xSql & " THEN 0"
	xSql = xSql & " ELSE 1"
	xSql = xSql & " END AS [下枠線非表示フラグ]"
	xSql = xSql & " FROM [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_業者食材] WITH(NOLOCK)"
	xSql = xSql & " ON [M_業者食材].[仕入先CD] = [M_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = [M_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & " LEFT JOIN [M_企業] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業].[企業CD] = [M_仕入先発注_オーダーブック].[企業CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [M_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先営業所] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先営業所].[仕入先CD] = [M_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & " AND [M_仕入先営業所].[営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)	'営業所CD:Numeric(3, 0)
	Select Case apintOutputUnit
	Case P_CON_OUTPUT_UNIT_KIGYO
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "(SELECT TOP 1"
		xSql = xSql & " [仕入先CD]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[表示自社FAX番号]"
		xSql = xSql & " FROM [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] WITH(NOLOCK)"
		xSql = xSql & " WHERE [仕入先CD] = ?"
		xSql = xSql & " AND [企業CD] = ?"
		xSql = xSql & " AND [表示自社FAX番号] IS NOT NULL"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD, numeric(8,0)
		xSql = xSql & ") AS 店舗自社情報"
		xSql = xSql & " ON 店舗自社情報.[仕入先CD] = [M_仕入先発注_オーダーブック].[仕入先CD]"
		xSql = xSql & " AND 店舗自社情報.[企業CD] = [M_仕入先発注_オーダーブック].[企業CD]"
	Case P_CON_OUTPUT_UNIT_TEMPO
		xSql = xSql & " LEFT JOIN [M_仕入先営業所設定] WITH(NOLOCK)"
		xSql = xSql & " ON [M_仕入先営業所設定].[企業CD] = [M_仕入先発注_オーダーブック].[企業CD]"
		xSql = xSql & " AND [M_仕入先営業所設定].[仕入先CD] = [M_仕入先発注_オーダーブック].[仕入先CD]"
		xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗].[企業CD] = [M_仕入先営業所設定].[企業CD]"
		xSql = xSql & " AND [M_店舗].[店舗CD] = [M_仕入先営業所設定].[店舗CD]"
		xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] AS 店舗自社情報 WITH(NOLOCK)"
		xSql = xSql & " ON 店舗自社情報.[仕入先CD] = [M_仕入先営業所設定].[仕入先CD]"
		xSql = xSql & " AND 店舗自社情報.[企業CD] = [M_仕入先営業所設定].[企業CD]"
		xSql = xSql & " AND 店舗自社情報.[店舗CD] = [M_仕入先営業所設定].[店舗CD]"
	End Select
	xSql = xSql & " WHERE [M_仕入先発注_オーダーブック].[仕入先CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_オーダーブック].[選択フラグ] = 1"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD, numeric(8,0)
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] AS 発注先選択 WITH(NOLOCK)"
	xSql = xSql & " WHERE 発注先選択.[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND 発注先選択.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 発注先選択.[納品先企業CD] IN (0, ?)"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'納品先企業CD:Numeric(8, 0)
	xSql = xSql & " AND 発注先選択.[発注先仕入先CD] = (CASE WHEN ? >= [M_業者食材].[新発注先仕入先開始日] THEN [M_業者食材].[新発注先仕入先CD] ELSE [M_業者食材].[旧発注先仕入先CD] END)"
	Call xParameterList.AddVarchar(apstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
	xSql = xSql & " AND 発注先選択.[発注不可ﾌﾗｸﾞ] = 0"
	xSql = xSql & ")"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] AS 店舗発注不可設定 WITH(NOLOCK)"
	xSql = xSql & " WHERE 店舗発注不可設定.[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND 店舗発注不可設定.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 店舗発注不可設定.[納品先企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'納品先企業CD:Numeric(8, 0)
	xSql = xSql & " AND 店舗発注不可設定.[発注先仕入先CD] = (CASE WHEN ? >= [M_業者食材].[新発注先仕入先開始日] THEN [M_業者食材].[新発注先仕入先CD] ELSE [M_業者食材].[旧発注先仕入先CD] END)"
	Call xParameterList.AddVarchar(apstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
	xSql = xSql & " AND 店舗発注不可設定.[発注不可ﾌﾗｸﾞ] = 1"
	xSql = xSql & ")"
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateSVMWorkOrderBook_InsertMeisai(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afCreateSVMWorkOrderBook_InsertMeisai = True
	
End Function


Function afCreateSVMWorkOrderBook_UpdateMeisaiNo(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afCreateSVMWorkOrderBook_UpdateMeisaiNo
'*  機能概要    : [SVM_仕入先発注_オーダーブック]作成・Noの採番
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afCreateSVMWorkOrderBook_UpdateMeisaiNo = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [SVM_仕入先発注_オーダーブック] SET"
	xSql = xSql & " [No] = TMP.No"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [SVM_仕入先発注_オーダーブック].[SESSIONID]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[作成日時]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[レコード種別]"
	Select Case apintOutputUnit
	Case P_CON_OUTPUT_UNIT_KIGYO
		xSql = xSql & ",RANK() OVER (ORDER BY"
	Case P_CON_OUTPUT_UNIT_TEMPO
		xSql = xSql & ",RANK() OVER (PARTITION BY [SVM_仕入先発注_オーダーブック].[店舗CD] ORDER BY"
	End Select
	xSql = xSql & " [SVM_仕入先発注_オーダーブック].[出力順]"
	xSql = xSql & ",[M_仕入先].[仕入先名称]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & ") AS No"
	xSql = xSql & " FROM [SVM_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [SVM_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & " WHERE [SVM_仕入先発注_オーダーブック].[SESSIONID] = ?"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[作成日時] = ?"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[レコード種別] = 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE [SVM_仕入先発注_オーダーブック].[SESSIONID] = TMP.SESSIONID"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[作成日時] = TMP.作成日時"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[仕入先CD] = TMP.仕入先CD"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[仕入先食材CD] = TMP.仕入先食材CD"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[レコード種別] = TMP.レコード種別"
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateSVMWorkOrderBook_UpdateMeisaiNo(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afCreateSVMWorkOrderBook_UpdateMeisaiNo = True
	
End Function


Function afCreateSVMWorkOrderBook_InsertBikou(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afCreateSVMWorkOrderBook_InsertBikou
'*  機能概要    : [SVM_仕入先発注_オーダーブック]作成・備考行登録
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afCreateSVMWorkOrderBook_InsertBikou = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [SVM_仕入先発注_オーダーブック] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[仕入先食材CD]"
	xSql = xSql & ",[レコード種別]"
	xSql = xSql & ",[出力順]"
	xSql = xSql & ",[最終更新日]"
	xSql = xSql & ",[基準日]"
	xSql = xSql & ",[仕入先_1]"
	xSql = xSql & ",[仕入先_2]"
	xSql = xSql & ",[仕入先_3]"
	xSql = xSql & ",[仕入先_4]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[納品先_1]"
	xSql = xSql & ",[納品先_2]"
	xSql = xSql & ",[納品先_3]"
	xSql = xSql & ",[納品先_4]"
	xSql = xSql & ",[納品先_5]"
	xSql = xSql & ",[改ページキー]"
	xSql = xSql & ",[備考]"
	xSql = xSql & ",[仕入先表示行フラグ]"
	xSql = xSql & ",[備考行フラグ]"
	xSql = xSql & ",[下枠線非表示フラグ]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " [SVM_仕入先発注_オーダーブック].[SESSIONID]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[作成日時]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & ",1 AS [レコード種別]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[出力順]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[最終更新日]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[基準日]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先_1]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先_2]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先_3]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先_4]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[企業CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[企業名称]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[店舗CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[納品先_1]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[納品先_2]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[納品先_3]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[納品先_4]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[納品先_5]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[改ページキー]"
	xSql = xSql & ",CASE WHEN ISNULL([M_仕入先発注_オーダーブック].[オーダーブック表示備考],'') = ''"
	xSql = xSql & " THEN ''"
	xSql = xSql & " ELSE CONVERT(varchar(86), '備考：' + [M_仕入先発注_オーダーブック].[オーダーブック表示備考])"
	xSql = xSql & " END AS [備考]"
	xSql = xSql & ",0 AS [仕入先表示行フラグ]"
	xSql = xSql & ",1 AS [備考行フラグ]"
	xSql = xSql & ",0 AS [下枠線非表示フラグ]"
	xSql = xSql & " FROM [SVM_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先発注_オーダーブック].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = [SVM_仕入先発注_オーダーブック].[企業CD]"
	xSql = xSql & " AND [M_仕入先発注_オーダーブック].[仕入先食材CD] = [SVM_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & " WHERE [SVM_仕入先発注_オーダーブック].[SESSIONID] = ?"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[作成日時] = ?"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[下枠線非表示フラグ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateSVMWorkOrderBook_InsertBikou(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afCreateSVMWorkOrderBook_InsertBikou = True
	
End Function


Function afCreateSVMWorkOrderBook_InsertShiiresaki(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afCreateSVMWorkOrderBook_InsertShiiresaki
'*  機能概要    : [SVM_仕入先発注_オーダーブック]作成・仕入先行登録
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afCreateSVMWorkOrderBook_InsertShiiresaki = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [SVM_仕入先発注_オーダーブック] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[仕入先食材CD]"
	xSql = xSql & ",[レコード種別]"
	xSql = xSql & ",[出力順]"
	xSql = xSql & ",[最終更新日]"
	xSql = xSql & ",[基準日]"
	xSql = xSql & ",[仕入先_1]"
	xSql = xSql & ",[仕入先_2]"
	xSql = xSql & ",[仕入先_3]"
	xSql = xSql & ",[仕入先_4]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[納品先_1]"
	xSql = xSql & ",[納品先_2]"
	xSql = xSql & ",[納品先_3]"
	xSql = xSql & ",[納品先_4]"
	xSql = xSql & ",[納品先_5]"
	xSql = xSql & ",[改ページキー]"
	xSql = xSql & ",[発注先仕入先]"
	xSql = xSql & ",[仕入先表示行フラグ]"
	xSql = xSql & ",[備考行フラグ]"
	xSql = xSql & ",[下枠線非表示フラグ]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & " [SVM_仕入先発注_オーダーブック].[SESSIONID]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[作成日時]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & ",'' AS [仕入先食材CD]"
	xSql = xSql & ",2 AS [レコード種別]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[出力順]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[最終更新日]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[基準日]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先_1]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先_2]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先_3]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先_4]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[企業CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[企業名称]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[店舗CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[納品先_1]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[納品先_2]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[納品先_3]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[納品先_4]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[納品先_5]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[改ページキー]"
	xSql = xSql & ",CONVERT(varchar(60), ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先CD]) + '：' + [M_仕入先].[仕入先名称]) AS [発注先仕入先]"
	xSql = xSql & ",1 AS [仕入先表示行フラグ]"
	xSql = xSql & ",0 AS [備考行フラグ]"
	xSql = xSql & ",0 AS [下枠線非表示フラグ]"
	xSql = xSql & " FROM [SVM_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先CD] = [SVM_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [SVM_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & " WHERE [SVM_仕入先発注_オーダーブック].[SESSIONID] = ?"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[作成日時] = ?"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[レコード種別] = 0"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[出力順] = 99999"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateSVMWorkOrderBook_InsertShiiresaki(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afCreateSVMWorkOrderBook_InsertShiiresaki = True
	
End Function


Function afCreateSVMWorkOrderBook_UpdateDisplayOrder(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afCreateSVMWorkOrderBook_UpdateDisplayOrder
'*  機能概要    : [SVM_仕入先発注_オーダーブック]作成・表示順の採番
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afCreateSVMWorkOrderBook_UpdateDisplayOrder = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [SVM_仕入先発注_オーダーブック] SET"
	xSql = xSql & " [表示順] = TMP.表示順"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [SVM_仕入先発注_オーダーブック].[SESSIONID]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[作成日時]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[レコード種別]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[店舗CD]"
	xSql = xSql & ",RANK() OVER (ORDER BY"
	xSql = xSql & " [SVM_仕入先発注_オーダーブック].[改ページキー]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[店舗CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[出力順]"
	xSql = xSql & ",[M_仕入先].[仕入先名称]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & ",[SVM_仕入先発注_オーダーブック].[レコード種別]"
	xSql = xSql & ") AS 表示順"
	xSql = xSql & " FROM [SVM_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [SVM_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & " WHERE [SVM_仕入先発注_オーダーブック].[SESSIONID] = ?"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE [SVM_仕入先発注_オーダーブック].[SESSIONID] = TMP.SESSIONID"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[作成日時] = TMP.作成日時"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[仕入先CD] = TMP.仕入先CD"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[仕入先食材CD] = TMP.仕入先食材CD"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[レコード種別] = TMP.レコード種別"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[店舗CD] = TMP.店舗CD"
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateSVMWorkOrderBook_UpdateDisplayOrder(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afCreateSVMWorkOrderBook_UpdateDisplayOrder = True
	
End Function


Function afCreateSVMWorkOrderBook_AddShiiresaki(ByVal vstrWorkCreateDate, ByVal vlngShiiresaki,ByVal vintTenpoCd, ByVal vintPage)
'************************************************************************
'*  関数名      : Function afCreateSVMWorkOrderBook_AddShiiresaki
'*  機能概要    : [SVM_仕入先発注_オーダーブック]作成・仕入先行の追加挿入
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*              : ByVal vlngShiiresaki     : 仕入先CD
'*              : ByVal vintTenpoCd        : 店舗CD
'*              : ByVal vintPage           : 改ページキー
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afCreateSVMWorkOrderBook_AddShiiresaki = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [SVM_仕入先発注_オーダーブック] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[仕入先食材CD]"
	xSql = xSql & ",[レコード種別]"
	xSql = xSql & ",[出力順]"
	xSql = xSql & ",[最終更新日]"
	xSql = xSql & ",[基準日]"
	xSql = xSql & ",[仕入先_1]"
	xSql = xSql & ",[仕入先_2]"
	xSql = xSql & ",[仕入先_3]"
	xSql = xSql & ",[仕入先_4]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[納品先_1]"
	xSql = xSql & ",[納品先_2]"
	xSql = xSql & ",[納品先_3]"
	xSql = xSql & ",[納品先_4]"
	xSql = xSql & ",[納品先_5]"
	xSql = xSql & ",[改ページキー]"
	xSql = xSql & ",[発注先仕入先]"
	xSql = xSql & ",[仕入先表示行フラグ]"
	xSql = xSql & ",[備考行フラグ]"
	xSql = xSql & ",[下枠線非表示フラグ]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " [SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[仕入先食材CD]"
	xSql = xSql & ",[レコード種別] + 1 AS [レコード種別]"
	xSql = xSql & ",[出力順]"
	xSql = xSql & ",[最終更新日]"
	xSql = xSql & ",[基準日]"
	xSql = xSql & ",[仕入先_1]"
	xSql = xSql & ",[仕入先_2]"
	xSql = xSql & ",[仕入先_3]"
	xSql = xSql & ",[仕入先_4]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[納品先_1]"
	xSql = xSql & ",[納品先_2]"
	xSql = xSql & ",[納品先_3]"
	xSql = xSql & ",[納品先_4]"
	xSql = xSql & ",[納品先_5]"
	xSql = xSql & ",? AS [改ページキー]"
	Call xParameterList.AddNumeric(vintPage, 4, 0)					'改ページキー, numeric(4, 0)
	xSql = xSql & ",[発注先仕入先]"
	xSql = xSql & ",[仕入先表示行フラグ]"
	xSql = xSql & ",[備考行フラグ]"
	xSql = xSql & ",[下枠線非表示フラグ]"
	xSql = xSql & " FROM [SVM_仕入先発注_オーダーブック]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	xSql = xSql & " AND [仕入先食材CD] = ''"
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddNumeric(vlngShiiresaki, 8, 0)			'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)				'店舗CD:Numeric(4, 0)
	xSql = xSql & " AND NOT EXISTS"
	xSql = xSql & "(SELECT * FROM [SVM_仕入先発注_オーダーブック] AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [SVM_仕入先発注_オーダーブック].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [SVM_仕入先発注_オーダーブック].[作成日時]"
	xSql = xSql & " AND TMP.[仕入先CD] = [SVM_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & " AND TMP.[仕入先食材CD] = [SVM_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & " AND TMP.[店舗CD] = [SVM_仕入先発注_オーダーブック].[店舗CD]"
	xSql = xSql & " AND TMP.[レコード種別] > [SVM_仕入先発注_オーダーブック].[レコード種別]"
	xSql = xSql & ")"
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateSVMWorkOrderBook_AddShiiresaki(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afCreateSVMWorkOrderBook_AddShiiresaki = True
	
End Function


Function afCreateSVMWorkOrderBook_UpdatePageBreakKey(ByVal vstrWorkCreateDate, ByVal vintDisplayOrder, ByVal vintPage)
'************************************************************************
'*  関数名      : Function afCreateSVMWorkOrderBook_UpdatePageBreakKey
'*  機能概要    : [SVM_仕入先発注_オーダーブック]作成・改ページキー更新
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*              : ByVal vintDisplayOrder   : 表示順
'*              : ByVal vintPage           : 改ページキー
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afCreateSVMWorkOrderBook_UpdatePageBreakKey = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [SVM_仕入先発注_オーダーブック] SET"
	xSql = xSql & " [改ページキー] = ?"
	Call xParameterList.AddNumeric(vintPage, 4, 0)					'改ページキー, numeric(4, 0)
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [表示順] >= ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(vintDisplayOrder, 8, 0)	'表示順, numeric(8, 0)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateSVMWorkOrderBook_UpdatePageBreakKey(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afCreateSVMWorkOrderBook_UpdatePageBreakKey = True
	
End Function


Function afCreateSVMWorkOrderBook_UpdatePageCount(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afCreateSVMWorkOrderBook_UpdatePageCount
'*  機能概要    : [SVM_仕入先発注_オーダーブック]作成・ページ番号更新
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afCreateSVMWorkOrderBook_UpdatePageCount = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [SVM_仕入先発注_オーダーブック] SET"
	xSql = xSql & " pageSum = TMP.pageSum"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [店舗CD]"
	xSql = xSql & ",COUNT(*) AS pageSum"
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT DISTINCT"
	xSql = xSql & " [店舗CD]"
	xSql = xSql & ",[改ページキー]"
	xSql = xSql & " FROM [SVM_仕入先発注_オーダーブック]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & ") AS TMP改ページ"
	xSql = xSql & " GROUP BY [店舗CD]"
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE [SVM_仕入先発注_オーダーブック].[店舗CD] = TMP.[店舗CD]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateSVMWorkOrderBook_UpdatePageCount(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [SVM_仕入先発注_オーダーブック] SET"
	xSql = xSql & " page = TMP.page"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [店舗CD]"
	xSql = xSql & ",[改ページキー]"
	xSql = xSql & ",RANK() OVER (PARTITION BY [店舗CD] ORDER BY [改ページキー]) AS page"
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT DISTINCT"
	xSql = xSql & " [店舗CD]"
	xSql = xSql & ",[改ページキー]"
	xSql = xSql & " FROM [SVM_仕入先発注_オーダーブック]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & ") AS TMP改ページ"
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE [SVM_仕入先発注_オーダーブック].[店舗CD] = TMP.[店舗CD]"
	xSql = xSql & " AND [SVM_仕入先発注_オーダーブック].[改ページキー] = TMP.[改ページキー]"
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateSVMWorkOrderBook_UpdatePageCount(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afCreateSVMWorkOrderBook_UpdatePageCount = True
	
End Function


Function afCreateSVMWorkJuchuJokenIchiran(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afCreateSVMWorkJuchuJokenIchiran
'*  機能概要    : [SVM_仕入先発注_メーカー別受注条件一覧]作成
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	'定数名が長いので短くする
	Dim xHour
	Dim xMinute
	xHour = P_CON_JUCHU_JOKEN_ICHIRAN_OFFSET_HOUR
	xMinute = P_CON_JUCHU_JOKEN_ICHIRAN_OFFSET_MINUTE
	
	afCreateSVMWorkJuchuJokenIchiran = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [SVM_仕入先発注_メーカー別受注条件一覧]"
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[最終更新日]"
	xSql = xSql & ",[基準日]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[表示順]"
	xSql = xSql & ",[発注先仕入先]"
	xSql = xSql & ",[日曜納品]"
	xSql = xSql & ",[月曜納品]"
	xSql = xSql & ",[火曜納品]"
	xSql = xSql & ",[水曜納品]"
	xSql = xSql & ",[木曜納品]"
	xSql = xSql & ",[金曜納品]"
	xSql = xSql & ",[土曜納品]"
	xSql = xSql & ",[祝日受注・納品]"
	xSql = xSql & ",[発注条件]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",店舗リスト.[納品先企業CD]"
	xSql = xSql & ",店舗リスト.[納品先店舗CD]"
	xSql = xSql & ",基本設定.[発注先仕入先CD]"
	xSql = xSql & ",? AS [最終更新日]"
	xSql = xSql & ",? AS [基準日]"
	Call xParameterList.AddVarchar(apstrLastUpdateDate, 32)			'最終更新日, varchar(32)
	Call xParameterList.AddVarchar(apstrKijunDate_Head, 22)			'基準日, varchar(22)
	xSql = xSql & ",CONVERT(varchar(42), [M_企業].[企業名称]) + '　様向け' AS [企業名称]"
	xSql = xSql & ",CASE WHEN [M_店舗].[店舗名称] IS NULL THEN '' ELSE '（' + CONVERT(varchar(40), [M_店舗].[店舗名称]) + '　専用）' END AS [店舗名称]"
	xSql = xSql & ",RANK() OVER (ORDER BY"
	xSql = xSql & " CASE WHEN 店舗リスト.[納品先店舗CD] = 0 THEN 99999 ELSE 店舗リスト.[納品先店舗CD] END"
	xSql = xSql & ",基本設定.[発注先仕入先CD]"
	xSql = xSql & ",ISNULL(店舗設定.[発注先営業所CD],基本設定.[発注先営業所CD])"
	xSql = xSql & ") AS [表示順]"
	xSql = xSql & ",基本設定.[発注先仕入先]"
	xSql = xSql & ",(CASE WHEN 店舗設定.[発注先営業所CD] IS NULL THEN 基本設定.[日曜納品] ELSE 店舗設定.[日曜納品] END) AS 日曜納品"
	xSql = xSql & ",(CASE WHEN 店舗設定.[発注先営業所CD] IS NULL THEN 基本設定.[月曜納品] ELSE 店舗設定.[月曜納品] END) AS 月曜納品"
	xSql = xSql & ",(CASE WHEN 店舗設定.[発注先営業所CD] IS NULL THEN 基本設定.[火曜納品] ELSE 店舗設定.[火曜納品] END) AS 火曜納品"
	xSql = xSql & ",(CASE WHEN 店舗設定.[発注先営業所CD] IS NULL THEN 基本設定.[水曜納品] ELSE 店舗設定.[水曜納品] END) AS 水曜納品"
	xSql = xSql & ",(CASE WHEN 店舗設定.[発注先営業所CD] IS NULL THEN 基本設定.[木曜納品] ELSE 店舗設定.[木曜納品] END) AS 木曜納品"
	xSql = xSql & ",(CASE WHEN 店舗設定.[発注先営業所CD] IS NULL THEN 基本設定.[金曜納品] ELSE 店舗設定.[金曜納品] END) AS 金曜納品"
	xSql = xSql & ",(CASE WHEN 店舗設定.[発注先営業所CD] IS NULL THEN 基本設定.[土曜納品] ELSE 店舗設定.[土曜納品] END) AS 土曜納品"
	xSql = xSql & ",(CASE WHEN 店舗設定.[発注先営業所CD] IS NULL THEN 基本設定.[祝日受注・納品] ELSE 店舗設定.[祝日受注・納品] END) AS 祝日受注・納品"
	xSql = xSql & ",CONVERT(varchar(100), [M_仕入先発注_仕入先間取引設定].[発注条件]) AS 発注条件"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT DISTINCT [納品先企業CD],[納品先店舗CD] FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND [発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 4, 0)		'発注元営業所CD:Numeric(4, 0)
	xSql = xSql & " AND [納品先企業CD] IN (0, ?)"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'納品先企業CD, numeric(8,0)
	xSql = xSql & " AND [発注不可ﾌﾗｸﾞ] <> 1"
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_業者食材] WITH(NOLOCK)"
	xSql = xSql & " ON [M_業者食材].[仕入先CD] = [M_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = [M_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & " WHERE [M_仕入先発注_オーダーブック].[仕入先CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_オーダーブック].[選択フラグ] = 1"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先仕入先CD]"
	xSql = xSql & " = (CASE WHEN [M_業者食材].[新発注先仕入先開始日] <= ? THEN [M_業者食材].[新発注先仕入先CD] ELSE [M_業者食材].[旧発注先仕入先CD] END)"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD, numeric(8,0)
	Call xParameterList.AddVarchar(apstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
	xSql = xSql & ")"
	xSql = xSql & ") AS 店舗リスト"
	xSql = xSql & " CROSS JOIN"
	xSql = xSql & "(SELECT"
	xSql = xSql & " [M_仕入先発注_発注先選択].[発注元仕入先CD]"
	xSql = xSql & ",[M_仕入先発注_発注先選択].[納品先企業CD]"
	xSql = xSql & ",[M_仕入先発注_発注先選択].[納品先店舗CD]"
	xSql = xSql & ",[M_仕入先発注_発注先選択].[発注先仕入先CD]"
	xSql = xSql & ",[M_仕入先発注_発注先選択].[発注先営業所CD]"
	xSql = xSql & ",[M_仕入先].[仕入先名称] AS [発注先仕入先]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[日曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [日曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[月曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [月曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[火曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [火曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[水曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [水曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[木曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [木曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[金曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [金曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[土曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [土曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[祝日受注配送フラグ]"
	xSql = xSql & " WHEN 0 THEN '不可'"
	xSql = xSql & " WHEN 1 THEN '可'"
	xSql = xSql & " END AS [祝日受注・納品]"
	xSql = xSql & " FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_仕入先発注_締設定] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先発注_締設定].[発注元仕入先CD] = [M_仕入先発注_発注先選択].[発注元仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_締設定].[発注元営業所CD] = [M_仕入先発注_発注先選択].[発注元営業所CD]"
	xSql = xSql & " AND [M_仕入先発注_締設定].[発注先仕入先CD] = [M_仕入先発注_発注先選択].[発注先仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_締設定].[発注先営業所CD] = [M_仕入先発注_発注先選択].[発注先営業所CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [M_仕入先発注_発注先選択].[発注先仕入先CD]"
	xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 4, 0)		'発注元営業所CD:Numeric(4, 0)
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先企業CD] = 0"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注不可ﾌﾗｸﾞ] <> 1"
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_業者食材] WITH(NOLOCK)"
	xSql = xSql & " ON [M_業者食材].[仕入先CD] = [M_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = [M_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & " WHERE [M_仕入先発注_オーダーブック].[仕入先CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_オーダーブック].[選択フラグ] = 1"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先仕入先CD]"
	xSql = xSql & " = (CASE WHEN [M_業者食材].[新発注先仕入先開始日] <= ? THEN [M_業者食材].[新発注先仕入先CD] ELSE [M_業者食材].[旧発注先仕入先CD] END)"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD, numeric(8,0)
	Call xParameterList.AddVarchar(apstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
	xSql = xSql & ")"
	xSql = xSql & ") AS 基本設定"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [M_仕入先発注_発注先選択].[発注元仕入先CD]"
	xSql = xSql & ",[M_仕入先発注_発注先選択].[納品先企業CD]"
	xSql = xSql & ",[M_仕入先発注_発注先選択].[納品先店舗CD]"
	xSql = xSql & ",[M_仕入先発注_発注先選択].[発注先仕入先CD]"
	xSql = xSql & ",[M_仕入先発注_発注先選択].[発注先営業所CD]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[日曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [日曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[月曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [月曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[火曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [火曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[水曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [水曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[木曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [木曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[金曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [金曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[土曜納品リードタイム]"
	xSql = xSql & " WHEN 0 THEN '当日' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 1 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 2 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 3 THEN '水曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[水曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 4 THEN '火曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[火曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 5 THEN '月曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[月曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 6 THEN '日曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[日曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 7 THEN '土曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[土曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 8 THEN '金曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[金曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " WHEN 9 THEN '木曜' + ' ' + dbo.fn_GetOffsetTime([M_仕入先発注_締設定].[木曜発注締時間], " & xHour & ", " & xMinute & ")"
	xSql = xSql & " END AS [土曜納品]"
	xSql = xSql & ",CASE [M_仕入先発注_締設定].[祝日受注配送フラグ]"
	xSql = xSql & " WHEN 0 THEN '不可'"
	xSql = xSql & " WHEN 1 THEN '可'"
	xSql = xSql & " END AS [祝日受注・納品]"
	xSql = xSql & " FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_仕入先発注_締設定] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先発注_締設定].[発注元仕入先CD] = [M_仕入先発注_発注先選択].[発注元仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_締設定].[発注元営業所CD] = [M_仕入先発注_発注先選択].[発注元営業所CD]"
	xSql = xSql & " AND [M_仕入先発注_締設定].[発注先仕入先CD] = [M_仕入先発注_発注先選択].[発注先仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_締設定].[発注先営業所CD] = [M_仕入先発注_発注先選択].[発注先営業所CD]"
	xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 4, 0)		'発注元営業所CD:Numeric(4, 0)
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'納品先企業CD, numeric(8,0)
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注不可ﾌﾗｸﾞ] <> 1"
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_業者食材] WITH(NOLOCK)"
	xSql = xSql & " ON [M_業者食材].[仕入先CD] = [M_仕入先発注_オーダーブック].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = [M_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & " WHERE [M_仕入先発注_オーダーブック].[仕入先CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_オーダーブック].[選択フラグ] = 1"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先仕入先CD]"
	xSql = xSql & " = (CASE WHEN [M_業者食材].[新発注先仕入先開始日] <= ? THEN [M_業者食材].[新発注先仕入先CD] ELSE [M_業者食材].[旧発注先仕入先CD] END)"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD, numeric(8,0)
	Call xParameterList.AddVarchar(apstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
	xSql = xSql & ")"
	xSql = xSql & ") AS 店舗設定"
	xSql = xSql & " ON 店舗設定.[納品先企業CD] = 店舗リスト.[納品先企業CD]"
	xSql = xSql & " AND 店舗設定.[納品先店舗CD] = 店舗リスト.[納品先店舗CD]"
	xSql = xSql & " AND 店舗設定.[発注先仕入先CD] = 基本設定.[発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_企業] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD, numeric(8,0)
	xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
	xSql = xSql & " ON [M_店舗].[企業CD] = 店舗リスト.[納品先企業CD]"
	xSql = xSql & " AND [M_店舗].[店舗CD] = 店舗リスト.[納品先店舗CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_仕入先間取引設定] WITH( NOLOCK )"
	xSql = xSql & " ON [M_仕入先発注_仕入先間取引設定].[発注元仕入先CD] = 基本設定.[発注元仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_仕入先間取引設定].[発注先仕入先CD] = 基本設定.[発注先仕入先CD]"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " CASE WHEN 店舗リスト.[納品先店舗CD] = 0 THEN 99999 ELSE 店舗リスト.[納品先店舗CD] END"
	xSql = xSql & ",基本設定.[発注先仕入先CD]"
	xSql = xSql & ",基本設定.[発注先営業所CD]"
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateSVMWorkJuchuJokenIchiran(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afCreateSVMWorkJuchuJokenIchiran = True
	
End Function


Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strMessage" : "<% = apstrMessage %>",
"strPdfName" : "<% = apstrPdfName %>",
"strPdfType" : "<% = apstrPdfType %>"
}
<%
End Sub
%>
