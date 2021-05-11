<%@ Language=VBScript %>
<% Option Explicit %>
<!-- status -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="message.asp"-->
<%
'************************************************************************
'*	ファイル名	: status.asp
'*	機能概要	: 営業日報：処理状況ASP
'*	備考		: 
'*	更新履歴	: Rev 11.7.8   新規作成 by 吉村
'*				: Rev 12.4.24  afUpdateBatchParamRptDispConf追加 by 吉村
'*				: Rev 13.1.21  プロシージャ内からのSELECTするとSVFがデータ無しとなる事の対応 by 鈴木
'*				: Rev 13.2.4   No.12_035 SQLServer2008 検証 プロシージャ分割対応 by 吉村
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 19.9.6   No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'*              : Rev 21.5.11  No.175 FC機能の強化（FCザーとFCジー間データの合算と閲覧権限設定を設ける）（s-1075） by 鈴木
'************************************************************************
	Const P_CON_BATCH_PATH = "BatchFdb\batchReport.bat"
	Dim P_CON_LOG_NAME
	Dim apstrSessionId
	Dim apstrLogonKigyoCd
	Dim apstrLogonUserId
	Dim apstrParam_CreateDate
	Dim apstrParam_TargetDate
	Dim apintParam_FcMode
	Dim apstrParam_SelKigyo
	Dim apstrParam_TenpoList
	Dim apintParam_TemplateId
	Dim apstrParam_FilePath
	Dim apintReportType
	Dim apcurProgress
	Dim apstrMessage
	Dim apstrDetail
	Dim apblnDegugMode
	
	Dim rptServer
	Dim fName
	Dim bRunSuccess
	Dim bHeaderAdded
	Dim iWhichRpt
	
	P_CON_LOG_NAME = "tar82"
	apblnDegugMode = False
	apblnDegugMode = (Request.ServerVariables("SERVER_NAME") = "cos100")	'自マシンだけデバッグモード
'	apblnDegugMode = True
	
	Call asMain()

Sub asMain()
'************************************************************************
'*	関数名		: Sub asMain 
'*	機能概要	: メイン処理。
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: Rev 11.7.8  新規作成 by 吉村
'*				: Rev 13.2.4   No.12_035 SQLServer2008 検証 プロシージャ分割対応 by 吉村
'*              : Rev 19.9.6   No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'************************************************************************
	Dim xStartBatch
	Dim xExist
	Dim xstrPreProcedure
	Dim xstrSelectProcedure
    Dim xstrTemplateFile
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	apstrSessionId        = SESSION.SessionID
	apstrLogonKigyoCd     = Session("wk_ComCD")
	apstrLogonUserId      = Session("LOGONID")
	apstrParam_CreateDate = Trim(CStr(Request("CreateDate")))
	apstrParam_TargetDate = Trim(CStr(Request("TargetDate")))
	apintParam_FcMode     = CInt(Trim(CStr(Request("FcMode"))))
	apstrParam_SelKigyo   = Trim(CStr(Request("SelKigyo")))
	apstrParam_TenpoList  = Trim(CStr(Request("TenpoList")))
	apintParam_TemplateId = CLng(Trim(CStr(Request("TemplateId"))))
	apstrParam_FilePath   = Replace(Trim(CStr(Request("FilePath"))),"\","\\")
	P_CON_LOG_NAME = P_CON_LOG_NAME & apintParam_FcMode
	apcurProgress = 0
	xStartBatch = False
	
    'ダウンロード（プレビュー）ボタン押下ログ出力
	If apstrParam_CreateDate = "" Then
        Call csOutputLogTxt(err.number, "asMain(status.asp):ダウンロード（プレビュー）ボタン押下", "Debug", P_CON_LOG_NAME)
    End If

	'DB接続
	If Not(cfConnectDatabase) Then
		apcurProgress = 300
		apstrMessage = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(status.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Call asResponseResult()
		Exit Sub
	End If
	
	'初期処理
	If apstrParam_CreateDate = "" Then
		'レコード存在チェック
		If Not(afCheckRecordExist(xExist)) Then
			apcurProgress = 400
			Call cfCloseDatabase
			Call asResponseResult()
			Exit Sub
		End If
		If Not(xExist) Then
			'レコードなし
			apcurProgress = 900
			Call cfCloseDatabase
			Call asResponseResult()
			Exit Sub
		End If
		
		apstrParam_CreateDate = cfSetDatetime()
		xStartBatch = True
		'WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀ登録
		If Not(afInsertBatchParam()) Then
			apcurProgress = 500
			Call cfCloseDatabase
			Call asResponseResult()
			Exit Sub
		End If
		
		'W_バッチ連携抽出条件_選択店舗
		If Not(afInsertBatchTargetTenpo()) Then
			apcurProgress = 500
			Call cfCloseDatabase
			Call asResponseResult()
			Exit Sub
		End If
		
		'仕入伝票データ集約プロシージャの事前実行
		If Not(afExecutePreProcedure_ShiireShuuyaku()) Then
			apcurProgress = 500
			Call cfCloseDatabase
			Call asResponseResult()
			Exit Sub
		End If
		
	End If
	
	'帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄ情報取得
	If Not(afGetReportInfo(apintReportType, xstrPreProcedure, xstrSelectProcedure, xstrTemplateFile)) Then
		apcurProgress = 600
		Call cfCloseDatabase
		Call asResponseResult()
		Exit Sub
	End If
	
	'ﾌｧｲﾙﾊﾟｽ取得
	If apstrParam_FilePath = "" Then
		apstrParam_FilePath = afGetOutPutFilePath()
	End If
	
	If xStartBatch Or CInt(apintReportType) = 2 Then
		'事前プロシージャ実行
		If Not afExecutePreProcedure(xstrPreProcedure) Then
			apcurProgress = 640
			Call cfCloseDatabase
			Call asResponseResult()
			Exit Sub
		End If
	End If
	
	'帳票出力処理
	If CInt(apintReportType) = 2 Then
		'PDF(SVF)の場合
		If Not afCreatePdf(xstrSelectProcedure, xstrTemplateFile) Then
			apcurProgress = 996
			Call cfCloseDatabase
			Call asResponseResult()
			Exit Sub
		End If
	Else
		'Excel、OpenOfficeの場合
		If xStartBatch Then
			'初回時のみ帳票作成バッチ起動
			If Not(afStartBatch()) Then
				apcurProgress = 700
				Call cfCloseDatabase
				Call asResponseResult()
				Exit Sub
			End If
		End If
		'処理率取得(帳票作成バッチ完了チェック)
		If Not(afGetProgress(apcurProgress)) Then
			apcurProgress = 800
			Call cfCloseDatabase
			Call asResponseResult()
			Exit Sub
		End If
	End If
	
	'終了処理
	Call cfCloseDatabase
	Call asResponseResult()
	
End Sub

Sub asOutputDebugModeSqlLogTxt(vPlaceName)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: SQL文字列出力用デバッグログ
'*	引数			: vPlaceName："関数名(aspファイル名)"
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & xStr, "Debug", P_CON_LOG_NAME)
	End If
End Sub

Function afCheckRecordExist(ByRef rExist)
'************************************************************************
'*	関数名			: Function afCheckRecordExist
'*	機能概要		: レコード存在チェック
'*	引数			: ByRef rExist:レコード有無(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
Dim xValue
	
	afCheckRecordExist = False
	
	'SQL文
	xStr = "SELECT COUNT('X')"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別売上F", apstrParam_TargetDate, apstrParam_TargetDate, apintParam_FcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrParam_SelKigyo, apstrParam_TenpoList, "", False)
	If CStr(SESSION("wk_ComType")) = CON_TENPO Then
		xStr = xStr & " WHERE 企業CD = " & SESSION("wk_ComCD")
		xStr = xStr & " AND 店舗CD = " & SESSION("wk_BrcCD")
	Else
		xStr = xStr & " INNER JOIN "
		xStr = xStr & "("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintParam_FcMode, apstrLogonKigyoCd, apstrLogonUserId)
		xStr = xStr & ") TMP_店舗"
		xStr = xStr & " ON TMP_店舗.企業CD = A_日別売上F.企業CD"
		xStr = xStr & " AND TMP_店舗.店舗CD = A_日別売上F.店舗CD"
		xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & apstrParam_TenpoList & ")"
	End If
	xStr = xStr & " AND 売上日 = '" & apstrParam_TargetDate & "'"
	asOutputDebugModeSqlLogTxt("afCheckRecordExist(status.asp)")
	
	Select Case cfGetSearchData(xStr, xValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afCheckRecordExist(status.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
		rExist = False
	Case Else
		'SQL_SUCCESS
		If CInt(xValue) > 0 Then
			rExist = True
		Else
			rExist = False
		End If
	End Select
	
	afCheckRecordExist = True
	
End Function

Function afInsertBatchParam()
'************************************************************************
'*	関数名			: Function afInsertBatchParam
'*	機能概要		: 初期処理：WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀ登録
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'*					: Rev 12.4.24 afUpdateBatchParamRptDispConf追加 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertBatchParam = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀ]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[通番]"
	xStr = xStr & ",[ﾃﾝﾌﾟﾚｰﾄID]"
	xStr = xStr & ",[対象日]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[FCMode]"
	xStr = xStr & ",[ﾛｸﾞｲﾝ企業CD]"
	xStr = xStr & ")"
	If CStr(SESSION("wk_ComType")) = CON_TENPO Then
		xStr = xStr & " VALUES ("
		xStr = xStr & " '" & apstrSessionId & "'"
		xStr = xStr & ",'" & apstrParam_CreateDate & "'"
		xStr = xStr & ",0"
		xStr = xStr & "," & apintParam_TemplateId
		xStr = xStr & ",'" & apstrParam_TargetDate & "'"
		xStr = xStr & "," & SESSION("wk_ComCD")
		xStr = xStr & "," & SESSION("wk_BrcCD")
		xStr = xStr & "," & apintParam_FcMode
		xStr = xStr & "," & apstrLogonKigyoCd
		xStr = xStr & " )"
	Else
		xStr = xStr & "SELECT"
		xStr = xStr & " '" & apstrSessionId & "'"
		xStr = xStr & ",'" & apstrParam_CreateDate & "'"
		xStr = xStr & ",row_number()OVER (ORDER BY TMP_店舗.企業CD,TMP_店舗.店舗CD)"
		xStr = xStr & "," & apintParam_TemplateId
		xStr = xStr & ",'" & apstrParam_TargetDate & "'"
		xStr = xStr & ",TMP_店舗.企業CD"
		xStr = xStr & ",TMP_店舗.店舗CD"
		xStr = xStr & "," & apintParam_FcMode
		xStr = xStr & "," & apstrLogonKigyoCd
		xStr = xStr & " FROM"
		xStr = xStr & "("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintParam_FcMode, apstrLogonKigyoCd, apstrLogonUserId)
		xStr = xStr & ") TMP_店舗"
		xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & apstrParam_TenpoList & ")"
	End If
	asOutputDebugModeSqlLogTxt("afInsertBatchParam(status.asp)")
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertBatchParam(status.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	End If
	
	'WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀに帳票表示設定を追加
	If Not(cfUpdateBatchParamRptDispConf(apstrSessionId, apstrParam_CreateDate)) Then
		apstrMessage = MSG_ERR001
		Exit Function
	End If
	
	afInsertBatchParam = True
	
End Function

Function afInsertBatchTargetTenpo()
'************************************************************************
'* 関数名     : Function afInsertBatchTargetTenpo
'* 機能概要   : 初期処理：WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀ登録
'* 引数       : なし
'* 戻り値     : True:正常時、False:異常時
'* 備考       : 
'* 更新履歴   : Rev 21.5.11 新規作成 by 鈴木
'************************************************************************
Dim xRecCnt
	
	afInsertBatchTargetTenpo = False
	
'エラー時も次のステップへ進む
On Error Resume Next

	'事前削除
	xStr = ""
	xStr = xStr & "DELETE "
	xStr = xStr & "  FROM [W_バッチ連携抽出条件_選択店舗]"
	xStr = xStr & " WHERE [作成日時] = '" & apstrParam_CreateDate & "'"
	xStr = xStr & "   AND [AspitID]  = '" & apstrSessionId & "'"
	'クエリ実行
	asOutputDebugModeSqlLogTxt("afInsertBatchTargetTenpo(status.asp)")
	objConn.execute xStr, xRecCnt
	'DBエラー発生時処理
	If err<>0 Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertBatchTargetTenpo(status.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	End If
	
	'登録実行
	xStr = ""
	xStr = xStr & "INSERT INTO [W_バッチ連携抽出条件_選択店舗]"
	xStr = xStr & "     ( [作成日時]"
	xStr = xStr & "     , [AspitID]"
	xStr = xStr & "     , [企業CD]"
	xStr = xStr & "     , [店舗CD]"
	xStr = xStr & "     ) "
	If CStr(SESSION("wk_ComType")) = CON_TENPO Then
		xStr = xStr & " VALUES ("
		xStr = xStr & "  '" & apstrParam_CreateDate & "'"
		xStr = xStr & ", '" & apstrSessionId & "'"
		xStr = xStr & ", " & SESSION("wk_ComCD")
		xStr = xStr & ", " & SESSION("wk_BrcCD")
		xStr = xStr & " )"
	Else
		xStr = xStr & "SELECT '" & apstrParam_CreateDate & "'"
		xStr = xStr & "     , '" & apstrSessionId & "'"
		xStr = xStr & "     , 企業CD"
		xStr = xStr & "     , 店舗CD"
		xStr = xStr & "  FROM (" & cfGetTenpoSelectSqlSubQuery(apintParam_FcMode, apstrLogonKigyoCd, apstrLogonUserId)
		xStr = xStr & "       ) TMP_店舗"
	End If
	'クエリ実行
	asOutputDebugModeSqlLogTxt("afInsertBatchTargetTenpo(status.asp)")
	objConn.execute xStr, xRecCnt
	'DBエラー発生時処理
	If err<>0 Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertBatchTargetTenpo(status.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	End If
	
	afInsertBatchTargetTenpo = True
	
End Function


Function afExecutePreProcedure_ShiireShuuyaku()
'************************************************************************
'* 関数名     : Function afExecutePreProcedure_ShiireShuuyaku
'* 機能概要   : 事前プロシージャ実行（仕入伝票集約）
'* 引数       : 無し
'* 戻り値     : True:正常時、False:異常時
'* 備考       : 
'* 更新履歴   : Rev 21.5.11 新規作成 by 鈴木
'************************************************************************
	Dim xRecCnt
	
	afExecutePreProcedure_ShiireShuuyaku = False
	
On Error Resume Next
	
	'プロシージャを実行
	xStr = ""
	xStr = xStr & "EXEC [dbo].[PS_仕入伝票_集約参照_合算データ作成] "
	xStr = xStr & " @CreateDateTime='" & apstrParam_CreateDate & "'"
	xStr = xStr & ",@AspitId='" & apstrSessionId & "'"
	xStr = xStr & ",@JyokenDateKbn=1"
	xStr = xStr & ",@JyokenDate='" & apstrParam_TargetDate & apstrParam_TargetDate & "'" '抽出開始日＝終了日
	xStr = xStr & ",@JyokenGetsudo=''"
	xStr = xStr & ",@TargetKbn=3"
	'クエリ実行
	asOutputDebugModeSqlLogTxt("afExecutePreProcedure_ShiireShuuyaku(status.asp)")
	objConn.execute xStr, xRecCnt
	'DBエラー発生時処理
	If err<>0 Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afExecutePreProcedure_ShiireShuuyaku(status.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	End If
	
	afExecutePreProcedure_ShiireShuuyaku = True
	
End Function


Function afGetReportInfo(ByRef rintReportType, ByRef rstrPreProcedure, ByRef rstrSelectProcedure, ByRef rstrTemplateFile)
'************************************************************************
'*	関数名			: Function afGetReportInfo
'*	機能概要		: 帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄ情報取得
'*	引数			: ByRef rintReportType      :帳票種別(OUT)
'*					: ByRef rstrPreProcedure    :事前プロシージャ(OUT)
'*					: ByRef rstrSelectProcedure :SELECTプロシージャ(OUT)
'*					: ByRef rstrTemplateFile    :ﾃﾝﾌﾟﾚｰﾄﾌｧｲﾙ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.7.8   新規作成 by 吉村
'*  				: Rev 13.2.4   No.12_035 SQLServer2008 検証
'*  				:              afGetReportType→afGetReportInfo
'*  				:              実行プログラム定義取得を追加 by 吉村
'*                  : Rev 19.9.6   No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'************************************************************************
Dim xListCnt
Dim xListTbl()
	
	afGetReportInfo = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [帳票種別]"
	xStr = xStr & ",[事前ﾌﾟﾛｸﾞﾗﾑ定義]"
	xStr = xStr & ",[ﾌﾟﾛｸﾞﾗﾑ定義]"
    xStr = xStr & ",[ﾃﾝﾌﾟﾚｰﾄﾌｧｲﾙ]"
	xStr = xStr & " FROM [MNT_帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄ]"
	xStr = xStr & " WHERE [ﾃﾝﾌﾟﾚｰﾄID]=" & apintParam_TemplateId
	asOutputDebugModeSqlLogTxt("afGetReportInfo(status.asp)")
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetReportInfo(status.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
		'帳票ファイルテンプレートマスタに必要なデータが存在しませんでした
		apstrMessage = Replace(MSG_INF006,"{0}","帳票ファイルテンプレートマスタ")
		Exit Function
	Case Else
		'SQL_SUCCESS
		rintReportType = CInt(xListTbl(0, 0))
		If rintReportType < 0 Or rintReportType > 2 Then
			apstrMessage = Replace(MSG_INF006,"{0}","帳票ファイルテンプレートマスタ")
			Exit Function
		End If
		rstrPreProcedure = CStr(xListTbl(1, 0))
		rstrSelectProcedure = CStr(xListTbl(2, 0))
        rstrTemplateFile = CStr(xListTbl(3, 0))
	End Select
	
	afGetReportInfo = True
	
End Function

Function afGetOutPutFilePath()
'************************************************************************
'*	関数名			: Function afGetOutPutFilePath
'*	機能概要		: ﾌｧｲﾙ出力先Path取得
'*	引数			: なし
'*	戻り値			: ﾌｧｲﾙ出力先Path
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
Dim xTmp
	
	'RPT_OUTPUT_PATH（config.asp定義）+"\"+出力ﾃﾝﾌﾟﾚｰﾄID+"_"+生成日時+SESSIONID+拡張子（".xls" or ".ods" or ".pdf"）
	xTmp = Replace(RPT_OUTPUT_PATH,"\","\\") & "\\"
	xTmp = xTmp & apintParam_TemplateId
	xTmp = xTmp & "_"
	xTmp = xTmp & Replace(Replace(Replace(apstrParam_CreateDate, "/", ""), ":", ""), " ", "")
	xTmp = xTmp & apstrSessionId
	Select Case CInt(apintReportType)
	Case 0
		xTmp = xTmp & ".xls"
	Case 1
		xTmp = xTmp & ".ods"
	Case 2
		xTmp = xTmp & ".pdf"
	End Select
	
	afGetOutPutFilePath = xTmp
	
End Function


Function afExecutePreProcedure(ByVal vPreProcedure)
'************************************************************************
'*	関数名			: Function afExecutePreProcedure
'*	機能概要		: 事前プロシージャ実行
'*	引数			: ByVal vPreProcedure    :事前プロシージャ(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.2.4   No.12_035 SQLServer2008 検証 新規作成 by 吉村
'************************************************************************
	Dim xQuery
	Dim xRecCnt
	
	afExecutePreProcedure = False
	
On Error Resume Next
	
	'プロシージャを実行
	xQuery = Replace(Replace(vPreProcedure, "{0}", apstrSessionId), "{1}", apstrParam_CreateDate)
	objConn.execute xQuery, xRecCnt
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afExecutePreProcedure(status.asp):" & err.Description & "【SQL】" & xQuery
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	End If
	
	afExecutePreProcedure = True
	
End Function


Function afCreatePdf(ByVal vSelectProcedure, ByVal vTemplateFile)
'************************************************************************
'*	関数名			: Function afCreatePdf
'*	機能概要		: PDF出力処理
'*	引数			: ByVal vSelectProcedure :SELECTプロシージャ(IN)
'*	    			: ByVal vTemplateFile    :ﾃﾝﾌﾟﾚｰﾄﾌｧｲﾙ(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.2.4   No.12_035 SQLServer2008 検証 新規作成 by 吉村
'*                  : Rev 19.9.6   No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'************************************************************************
	Dim xRecCnt
	Dim xobjSvf
	Dim xobjFileSys
	Dim xFileNameFrom
	Dim xFileNameTo
	
	afCreatePdf = False
	
On Error Resume Next
	
	'----------------------------------------------
	' 帳票作成
	'----------------------------------------------
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = vTemplateFile
	'データ抽出SQL
	xobjSvf.pSql = Replace(Replace(vSelectProcedure, "{0}", apstrSessionId), "{1}", apstrParam_CreateDate)
	'出力形式(ページ,日付,時間)
	'xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	xobjSvf.SetFormat 0, 0, 0
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	If fName <> "" Then
		apcurProgress = 100
	Else
		'帳票出力に失敗しました
		apstrDetail = "afCreatePdf(status.asp):SVF処理エラー:" & err.Description & ":" & xobjSvf.pLayoutFileName & ":" & xobjSvf.pSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		apcurProgress = 995
	End If
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	
	If apcurProgress = 100 Then
		'----------------------------------------------
		' ファイル名変更
		'----------------------------------------------
		xFileNameFrom = RPT_OUTPUT_PATH & "\" & fName
		xFileNameTo   = apstrParam_FilePath
		'ファイル操作オブジェクト作成
		Set xobjFileSys = CreateObject("Scripting.FileSystemObject")
		'処理実行
		xobjFileSys.MoveFile xFileNameFrom, xFileNameTo
		'オブジェクトの破棄
		Set xobjFileSys = Nothing
		If err <> 0 Then
			apstrMessage = MSG_ERR001
			apstrDetail = "afCreatePdf(status.asp):" & err.Description
			Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
			Exit Function
		End If
	End If
	
	'正常終了
	afCreatePdf = True
	
End Function


Function afStartBatch()
'************************************************************************
'*	関数名			: Function afStartBatch
'*	機能概要		: Java処理開始
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
Dim xExe
Dim wshShell		'オブジェクト
	
	'-----------------------------------------------
	' Javaプログラムの起動コマンドラインを作成
	'-----------------------------------------------
	xExe = SERVER_EXEPATH & SERVER_EXEPATH_FDB & P_CON_BATCH_PATH
	
	'SESSIONID
	xExe = xExe & " " & apstrSessionId
	'作成日時
	xExe = xExe & " " & Replace(apstrParam_CreateDate, " ", "-")
	'ユーザID
	xExe = xExe & " " & apstrLogonUserId
	'プログラムID
	xExe = xExe & " " & SESSION("PROCID")
	'出力テンプレートID
	xExe = xExe & " " & apintParam_TemplateId
	'ﾌｧｲﾙﾊﾟｽ
	xExe = xExe & " """ & apstrParam_FilePath & """"
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, "afStartBatch(status.asp)" & ":【Exe】" & xExe, "Debug", P_CON_LOG_NAME)
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'exeの実行
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run xExe
	Set wshShell=Nothing
	
	If err<>0 Then
		'帳票作成開始時にエラーが発生しました
		apstrMessage = MSG_ERR028
		apstrDetail = "afStartBatch(status.asp):" & err.Description & "【Exe】" & xExe
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	End If
	
	afStartBatch = True
	
End Function

Function afGetProgress(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetProgress
'*	機能概要		: 処理率取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
	
	afGetProgress = False
	
	'SQL文
	xStr = "SELECT [処理率]"
	xStr = xStr & " FROM [W_処理状況]"
	xStr = xStr & " WHERE [SESSIONID]=" & apstrSessionId
	xStr = xStr & " AND [作成日時]='" & apstrParam_CreateDate & "'"
	asOutputDebugModeSqlLogTxt("afGetProgress(status.asp)")
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetProgress(status.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		rValue = CCur(rValue)
	End Select
	
	afGetProgress = True
	
End Function
	
Sub asResponseResult()
'************************************************************************
'*	関数名			: Sub asResponseResult
'*	機能概要		: 終了処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'*                  : Rev 19.9.6   No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'************************************************************************
Dim objFSO
Dim xFileName
Dim xPreviewScript
	
	If apcurProgress = 100 Then
		Set objFSO = CreateObject("Scripting.FileSystemObject")
		If objFSO.FileExists(apstrParam_FilePath) Then
			'正常に終了しました
			apstrMessage = MSG_INF015
			xFileName = Mid(apstrParam_FilePath, InstrRev(apstrParam_FilePath, "\") + 1)
			Select Case CInt(apintReportType)
                Case 0 'xls
				    apstrMessage = apstrMessage & "<br>"
				    apstrMessage = apstrMessage & "<a href=""/temprdf/" & xFileName & """>" & xFileName & "</a>"
                Case 1 'ods
				    apstrMessage = apstrMessage & "<br>"
				    apstrMessage = apstrMessage & "<a href=""/temprdf/" & xFileName & """ target=""_blank"">" & xFileName & "</a>"
                Case Else
                    'PDFプレビュー
            End Select
		Else
			If apintReportType = 0 Or apintReportType = 1 Then
				'ファイルダウンロードに失敗しました
				apstrMessage = MSG_ERR022
			Else
				'プレビューに失敗しました
				apstrMessage = MSG_ERR023
			End If
		End If
		Set objFSO = Nothing
	Else
		If apstrMessage = "" And apcurProgress > 100 Then
			Select Case apcurProgress
			Case 900
				'検索ﾃﾞｰﾀはありませんでした
				apstrMessage = MSG_ERR024
			Case 999
				'ﾃﾝﾌﾟﾚｰﾄ情報の取得に失敗しました
				apstrMessage = Replace(MSG_ERR025,"{0}","ﾃﾝﾌﾟﾚｰﾄ情報")
			Case 998
				'項目定義ﾌｧｲﾙの読み込みに失敗しました
				apstrMessage = Replace(MSG_ERR026,"{0}","項目定義ﾌｧｲﾙ")
			Case 997
				'ﾃﾝﾌﾟﾚｰﾄﾌｧｲﾙの読み込みに失敗しました
				apstrMessage = Replace(MSG_ERR026,"{0}","ﾃﾝﾌﾟﾚｰﾄﾌｧｲﾙ")
			Case 996
				'処理がタイムアウトになりました<br>時間をおいて再度実行してください
				apstrMessage = MSG_ERR001
			Case Else
				'帳票出力に失敗しました
				apstrMessage = MSG_ERR027 & fName
			End Select
		End If
	End If
	
	If apblnDegugMode Then
		If apstrMessage = "" Then
			apstrMessage = "まだです<br>"
			apstrMessage = apstrMessage & "処理率=[" & apcurProgress & "]<br>"
			apstrMessage = apstrMessage & "作成日=[" & apstrParam_CreateDate & "]<br>"
			apstrMessage = apstrMessage & "パス=[" & apstrParam_FilePath & "]<br>"
			xFileName = Mid(apstrParam_FilePath, InstrRev(apstrParam_FilePath, "\") + 1)
			apstrMessage = apstrMessage & "<a href=""/temprdf/" & xFileName & """>" & xFileName & "</a>"
		End If
	End If
%>
<div id="divResult">
	<%	Call asMake_MessageHtml() %>
	<input type="hidden" id="hidProgress" value="<% = apcurProgress %>" />
	<input type="hidden" id="hidCreateDate" value="<% = apstrParam_CreateDate %>" />
	<input type="hidden" id="hidTargetDate" value="<% = apstrParam_TargetDate %>" />
	<input type="hidden" id="hidFcMode" value="<% = apintParam_FcMode %>" />
	<input type="hidden" id="hidSelKigyo" value="<% = apstrParam_SelKigyo %>" />
	<input type="hidden" id="hidTenpoList" value="<% = apstrParam_TenpoList %>" />
	<input type="hidden" id="hidTemplateId" value="<% = apintParam_TemplateId %>" />
	<input type="hidden" id="hidFilePath" value="<% = apstrParam_FilePath %>" />
	<input type="hidden" id="hidFileName" value="<% = xFileName %>" />
</div>
<%= xPreviewScript%>
<%
End Sub
%>
