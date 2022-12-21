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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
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
'*              : Rev 22.7.19  V2A9-306 売上日報入力の機能追加 by 吉村
'************************************************************************
	Const P_CON_BATCH_PATH = "BatchFdb\batchReport.bat"
	Dim P_CON_LOG_NAME
	Dim apstrSessionId
	Dim apstrLogonKigyoCd
	Dim apstrLogonUserId
	Dim apintProgramType
	Dim apstrParam_ShoriId
	Dim apstrParam_CreateDate
	Dim apstrParam_TargetDate
	Dim apintParam_FcMode
	Dim apstrParam_SelKigyo
	Dim apstrParam_TenpoList
	Dim apintParam_TemplateId
	Dim apstrParam_FilePath
	Dim apintReportType
	Dim apcurProgress   '処理率：100 or 900 or 999 or 998 or 997 or 996以外はざっくりデバッグモード時の確認用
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
'*  関数名      : Sub asMain 
'*  機能概要    : メイン処理。
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.8  新規作成 by 吉村
'*              : Rev 13.2.4   No.12_035 SQLServer2008 検証 プロシージャ分割対応 by 吉村
'*              : Rev 19.9.6   No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'*              : Rev 22.7.19  V2A9-306 売上日報入力の機能追加 by 吉村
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
	apstrParam_ShoriId    = Trim(CStr(Request("ShoriId")))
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
    agblnDebugMode = apblnDegugMode
    agstrLogName = P_CON_LOG_NAME
	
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
	
    '帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄ情報取得
    If Not(afGetReportInfo(apintReportType, xstrPreProcedure, xstrSelectProcedure, xstrTemplateFile, apintProgramType)) Then
        apcurProgress = 600
        Call cfCloseDatabase
        Call asResponseResult()
        Exit Sub
    End If
    
    '初期処理
    If apstrParam_CreateDate = "" Then
        If apintProgramType = 1 Then
            'マスタ＆レコード存在チェック
            If Not(afExistsMasterAndRecord(xExist)) Then
                apcurProgress = 400
                Call cfCloseDatabase
                Call asResponseResult()
                Exit Sub
            End If
            If Not(xExist) Then
                'レコードなし
                apcurProgress = 998
                Call cfCloseDatabase
                Call asResponseResult()
                Exit Sub
            End If
            
            apstrParam_CreateDate = cfSetDatetime()
            'ﾌｧｲﾙﾊﾟｽ取得
            If apstrParam_FilePath = "" Then
                apstrParam_FilePath = afGetOutPutFilePath()
            End If
            xStartBatch = True
            If Not(afInsertLogAndWorkForTAPD30()) Then
                apcurProgress = 500
                Call cfCloseDatabase
                Call asResponseResult()
                Exit Sub
            End If
        Else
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
            'ﾌｧｲﾙﾊﾟｽ取得
            If apstrParam_FilePath = "" Then
                apstrParam_FilePath = afGetOutPutFilePath()
            End If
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
        End If
    End If
    
    If apintProgramType = 1 Then
        If xStartBatch Then
            '初回時のみTAPD30.exe起動
            If Not(afStartTAPD30()) Then
                apcurProgress = 700
                Call cfCloseDatabase
                Call asResponseResult()
                Exit Sub
            End If
        End If
        '処理ステータス取得(帳票作成バッチ完了チェック)
        If Not(afGetLDownloadLogStatus(apcurProgress)) Then
            apcurProgress = 800
            Call cfCloseDatabase
            Call asResponseResult()
            Exit Sub
        End If
    Else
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
	xStr = xStr & "SELECT DISTINCT 作成日時"
	xStr = xStr & "     , SESSIONID"
	xStr = xStr & "     , 企業CD"
	xStr = xStr & "     , 店舗CD"
	xStr = xStr & "  FROM WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀ WITH(NOLOCK)"
	xStr = xStr & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xStr = xStr & "   AND 作成日時 = '" & apstrParam_CreateDate & "'"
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


Function afGetReportInfo(ByRef rintReportType, ByRef rstrPreProcedure, ByRef rstrSelectProcedure, ByRef rstrTemplateFile, ByRef rintProgramType)
'************************************************************************
'*  関数名      : Function afGetReportInfo
'*  機能概要    : 帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄ情報取得
'*  引数        : ByRef rintReportType      :帳票種別(OUT)
'*              : ByRef rstrPreProcedure    :事前プロシージャ(OUT)
'*              : ByRef rstrSelectProcedure :SELECTプロシージャ(OUT)
'*              : ByRef rstrTemplateFile    :ﾃﾝﾌﾟﾚｰﾄﾌｧｲﾙ(OUT)
'*              : ByRef rintProgramType     :ﾌﾟﾛｸﾞﾗﾑ種別(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 11.7.8   新規作成 by 吉村
'*              : Rev 13.2.4   No.12_035 SQLServer2008 検証
'*              :              afGetReportType→afGetReportInfo
'*              :              実行プログラム定義取得を追加 by 吉村
'*              : Rev 19.9.6   No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'*              : Rev 22.7.19  V2A9-306 売上日報入力の機能追加 by 吉村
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
    xStr = xStr & ",[ﾌﾟﾛｸﾞﾗﾑ種別]"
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
        rintProgramType = CInt(xListTbl(4, 0))
	End Select
	
	afGetReportInfo = True
	
End Function

Function afGetOutPutFilePath()
'************************************************************************
'*  関数名      : Function afGetOutPutFilePath
'*  機能概要    : ﾌｧｲﾙ出力先Path取得
'*  引数        : なし
'*  戻り値      : ﾌｧｲﾙ出力先Path
'*  備考        :
'*  更新履歴    : Rev 11.7.8  新規作成 by 吉村
'*              : Rev 22.7.19  V2A9-306 売上日報入力の機能追加 by 吉村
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
        If apintProgramType = 1 Then
            xTmp = xTmp & ".xlsx"
        Else
            xTmp = xTmp & ".xls"
        End If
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


Function afExistsMasterAndRecord(ByRef rExist)
'************************************************************************
'*  関数名      : Function afExistsMasterAndRecord
'*  機能概要    : マスタ＆レコード存在チェック
'*  引数        : ByRef rExist:レコード有無(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev 22.7.19  V2A9-306 売上日報入力の機能追加 by 吉村
'************************************************************************
Dim xArray
Dim xSql
Dim xSubQuery
Dim xIdx
Dim xParameterList
Dim xDBResult
    
    afExistsMasterAndRecord = False
    rExist = False
    
    If apstrParam_TenpoList <> "0" Then
        xArray = Split(apstrParam_TenpoList, ",")
    End If
    
    Set xParameterList = New ParameterList
    'マスタ存在チェック・SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [M_営業日報内訳カテゴリ] WITH(NOLOCK)"
    If CStr(SESSION("wk_ComType")) = CON_TENPO Then
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        Call xParameterList.AddNumeric(SESSION("wk_ComCD"), 8, 0)
        Call xParameterList.AddNumeric(SESSION("wk_BrcCD"), 4, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetTenpoSelectSqlSubQuery_Param(apintParam_FcMode, apstrLogonKigyoCd, apstrLogonUserId, xParameterList)
        xSql = xSql & ") AS TMP_店舗"
        xSql = xSql & " WHERE [M_営業日報内訳カテゴリ].企業CD = TMP_店舗.[企業CD]"
        xSql = xSql & " AND [M_営業日報内訳カテゴリ].店舗CD IN (0, TMP_店舗.[店舗CD])"
        If apstrParam_TenpoList <> "0" Then
            xSql = xSql & " AND TMP_店舗.表示順 IN (?"
            Call xParameterList.AddNumeric(xArray(0), 4, 0)
            For xIdx = 1 To Ubound(xArray)
                xSql = xSql & ",?"
                Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)
            Next
            xSql = xSql & ")"
        End If
        xSql = xSql & ")"
    End If
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afExistsMasterAndRecord(status.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        afExistsMasterAndRecord = True
        Exit Function
    Case Else
        apstrMessage = MSG_ERR001
        apstrDetail = "afExistsMasterAndRecord(status.asp):" & err.Description & "【SQL】" & xSql
        Exit Function
    End Select
    xParameterList.Clear()
    
    'レコード存在チェック・SQL文
    xSubQuery = cfGetJissekiDataSubQuery("A_日別売上F", apstrParam_TargetDate, apstrParam_TargetDate, apintParam_FcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrParam_SelKigyo, apstrParam_TenpoList, "", False)
    xSql = ""
    xSql = xSql & "SELECT * FROM " & xSubQuery
    If CStr(SESSION("wk_ComType")) = CON_TENPO Then
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        Call xParameterList.AddNumeric(SESSION("wk_ComCD"), 8, 0)
        Call xParameterList.AddNumeric(SESSION("wk_BrcCD"), 4, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetTenpoSelectSqlSubQuery_Param(apintParam_FcMode, apstrLogonKigyoCd, apstrLogonUserId, xParameterList)
        xSql = xSql & ") AS TMP_店舗"
        xSql = xSql & " WHERE TMP_店舗.企業CD = A_日別売上F.[企業CD]"
        xSql = xSql & " AND TMP_店舗.店舗CD = A_日別売上F.[店舗CD]"
        If apstrParam_TenpoList <> "0" Then
            xSql = xSql & " AND TMP_店舗.表示順 IN (?"
            Call xParameterList.AddNumeric(xArray(0), 4, 0)
            For xIdx = 1 To Ubound(xArray)
                xSql = xSql & ",?"
                Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)
            Next
            xSql = xSql & ")"
        End If
        xSql = xSql & ")"
    End If
    xSql = xSql & " AND [売上日] = ?"
    Call xParameterList.AddVarchar(apstrParam_TargetDate, 10)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afExistsMasterAndRecord(status.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        rExist = True
    Case SQL_DATA_NONE
        xParameterList.Clear()
        
        'A_日別売上Fが無くてもA_営業日報内訳明細があれば許容
        xSql = ""
        xSql = xSql & "SELECT * FROM [A_営業日報内訳明細] WITH(NOLOCK)"
        If CStr(SESSION("wk_ComType")) = CON_TENPO Then
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = ?"
            Call xParameterList.AddNumeric(SESSION("wk_ComCD"), 8, 0)
            Call xParameterList.AddNumeric(SESSION("wk_BrcCD"), 4, 0)
        Else
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM ("
            xSql = xSql & cfGetTenpoSelectSqlSubQuery_Param(apintParam_FcMode, apstrLogonKigyoCd, apstrLogonUserId, xParameterList)
            xSql = xSql & ") AS TMP_店舗"
            xSql = xSql & " WHERE TMP_店舗.企業CD = [A_営業日報内訳明細].[企業CD]"
            xSql = xSql & " AND TMP_店舗.店舗CD = [A_営業日報内訳明細].[店舗CD]"
            If apstrParam_TenpoList <> "0" Then
                xSql = xSql & " AND TMP_店舗.表示順 IN (?"
                Call xParameterList.AddNumeric(xArray(0), 4, 0)
                For xIdx = 1 To Ubound(xArray)
                    xSql = xSql & ",?"
                    Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)
                Next
                xSql = xSql & ")"
            End If
            xSql = xSql & ")"
        End If
        xSql = xSql & " AND [売上日] = ?"
        Call xParameterList.AddVarchar(apstrParam_TargetDate, 10)
        
        Set xDBResult = cfIsExistData(xSql, xParameterList, "afExistsMasterAndRecord(status.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            'OK
            rExist = True
        Case SQL_DATA_NONE
            xParameterList.Clear()
            
            'A_日別売上FもA_営業日報内訳明細も無くてもF_小口現金出金Fがあれば許容
            xSql = ""
            xSql = xSql & "SELECT * FROM [F_小口現金出金F] WITH(NOLOCK)"
            If CStr(SESSION("wk_ComType")) = CON_TENPO Then
                xSql = xSql & " WHERE [企業CD] = ?"
                xSql = xSql & " AND [店舗CD] = ?"
                Call xParameterList.AddNumeric(SESSION("wk_ComCD"), 8, 0)
                Call xParameterList.AddNumeric(SESSION("wk_BrcCD"), 4, 0)
            Else
                xSql = xSql & " WHERE EXISTS "
                xSql = xSql & "(SELECT * FROM ("
                xSql = xSql & cfGetTenpoSelectSqlSubQuery_Param(apintParam_FcMode, apstrLogonKigyoCd, apstrLogonUserId, xParameterList)
                xSql = xSql & ") AS TMP_店舗"
                xSql = xSql & " WHERE TMP_店舗.企業CD = [F_小口現金出金F].[企業CD]"
                xSql = xSql & " AND TMP_店舗.店舗CD = [F_小口現金出金F].[店舗CD]"
                If apstrParam_TenpoList <> "0" Then
                    xSql = xSql & " AND TMP_店舗.表示順 IN (?"
                    Call xParameterList.AddNumeric(xArray(0), 4, 0)
                    For xIdx = 1 To Ubound(xArray)
                        xSql = xSql & ",?"
                        Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)
                    Next
                    xSql = xSql & ")"
                End If
                xSql = xSql & ")"
            End If
            xSql = xSql & " AND [年月日] = ?"
            Call xParameterList.AddVarchar(apstrParam_TargetDate, 10)
            
            Set xDBResult = cfIsExistData(xSql, xParameterList, "afExistsMasterAndRecord(status.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
                'OK
                rExist = True
            Case SQL_DATA_NONE
                afExistsMasterAndRecord = True
                Exit Function
            Case Else
                apstrMessage = MSG_ERR001
                apstrDetail = "afExistsMasterAndRecord(status.asp):" & err.Description & "【SQL】" & xSql
                Exit Function
            End Select
        Case Else
            apstrMessage = MSG_ERR001
            apstrDetail = "afExistsMasterAndRecord(status.asp):" & err.Description & "【SQL】" & xSql
            Exit Function
        End Select
    Case Else
        apstrMessage = MSG_ERR001
        apstrDetail = "afExistsMasterAndRecord(status.asp):" & err.Description & "【SQL】" & xSql
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afExistsMasterAndRecord = True
    
End Function

Function afInsertLogAndWorkForTAPD30()
'************************************************************************
'*  関数名      : Function afInsertLogAndWorkForTAPD30
'*  機能概要    : [L_ダウンロードログF]＆[W_バッチ連携抽出条件]＆[W_バッチ連携抽出条件_選択店舗]登録処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev 22.7.19  V2A9-306 売上日報入力の機能追加 by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
Dim xOption
Dim xArray
Dim xIdx
    
    afInsertLogAndWorkForTAPD30 = False
    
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
    xSql = xSql & ",[処理ｽﾃｰﾀｽ]"
    xSql = xSql & ")"
    xSql = xSql & " VALUES"
    xSql = xSql & "(?"
    Call xParameterList.AddVarchar(SESSION("AspitId"), 60)      '<SESSIONID, varchar(60),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrParam_CreateDate, 26)   '<作成日時, varchar(26),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(cfGetServerName(), 20)       '<サーバー名, varchar(20),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(SESSION("PROCID"), 20)       '<ProgramId, varchar(8),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Session("LogonId"), 8)       '<実行ﾕｰｻﾞID, varchar(8),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("ComType"), 1, 0)    '<ComType, numeric(1,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("WK_ComCD"), 8, 0)   '<ComCD, numeric(8,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("WK_BrcCD"), 4, 0)   '<BrcCD, numeric(4,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(0, 3, 0)                     '<処理ｽﾃｰﾀｽ, numeric(3,0),>
    xSql = xSql & ")"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogAndWorkForTAPD30(status.asp)")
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
    xSql = xSql & " FROM [L_ダウンロードログF] WITH(NOLOCK) "
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertLogAndWorkForTAPD30(status.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrParam_ShoriId = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    '--------------------------------------------------
    ' [W_バッチ連携抽出条件]と[W_バッチ連携抽出条件_選択店舗]の事前削除
    '--------------------------------------------------
    'SQL文
    xSql = "DELETE FROM [W_バッチ連携抽出条件] WHERE [作成日時] = ? AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrParam_CreateDate, 26)   '<作成日時, varchar(26),>
    Call xParameterList.AddVarchar(SESSION("AspitId"), 60)      '<AspitID, nvarchar(60),>
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogAndWorkForTAPD30(status.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文
    xSql = "DELETE FROM [W_バッチ連携抽出条件_選択店舗] WHERE [作成日時] = ? AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrParam_CreateDate, 26)   '<作成日時, varchar(26),>
    Call xParameterList.AddVarchar(SESSION("AspitId"), 60)      '<AspitID, nvarchar(60),>
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogAndWorkForTAPD30(status.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    '--------------------------------------------------
    ' [W_バッチ連携抽出条件]へ登録
    '--------------------------------------------------
    xOption = ""
    xOption = xOption & "{""ReportType"":" & apintReportType
    xOption = xOption & ",""FilePath"":""" & apstrParam_FilePath & """"
    xOption = xOption & ",""WorkKigyoCode"":" & Session("WK_ComCD")
    xOption = xOption & ",""WorkTenpoCode"":" & Session("WK_BrcCD")
    xOption = xOption & ",""WorkUserKubun"":" & SESSION("WK_ComType")
    xOption = xOption & ",""FCModeKubun"":" & apintParam_FcMode
    xOption = xOption & "}"
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [W_バッチ連携抽出条件] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[対象期間From]"
    xSql = xSql & ",[対象期間To]"
    xSql = xSql & ",[オプション条件]"
    xSql = xSql & ")"
    xSql = xSql & " VALUES "
    xSql = xSql & "(?"
    Call xParameterList.AddVarchar(apstrParam_CreateDate, 26)   '<作成日時, varchar(26),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(SESSION("AspitId"), 60)      '<AspitID, nvarchar(60),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrParam_TargetDate, 10)   '<対象期間From, varchar(10),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrParam_TargetDate, 10)   '<対象期間To, varchar(10),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(xOption, 4000)               '<オプション条件, nvarchar(4000),>
    xSql = xSql & ")"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogAndWorkForTAPD30(status.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    '--------------------------------------------------
    ' [W_バッチ連携抽出条件_選択店舗]へ登録
    '--------------------------------------------------
    If apstrParam_TenpoList <> "0" Then
        xArray = Split(apstrParam_TenpoList, ",")
    End If
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [W_バッチ連携抽出条件_選択店舗] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ")"
    If CStr(SESSION("wk_ComType")) = CON_TENPO Then
        xSql = xSql & " VALUES "
        xSql = xSql & "(?"
        Call xParameterList.AddVarchar(apstrParam_CreateDate, 26)   '<作成日時, varchar(26),>
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(SESSION("AspitId"), 60)      '<AspitID, nvarchar(60),>
        xSql = xSql & ",?"
        Call xParameterList.AddNumeric(SESSION("WK_ComCD"), 8, 0)   '<企業CD, numeric(8,0),>
        xSql = xSql & ",?"
        Call xParameterList.AddNumeric(SESSION("WK_BrcCD"), 4, 0)   '<店舗CD, numeric(4,0),>
        xSql = xSql & ")"
    Else
        xSql = xSql & " SELECT "
        xSql = xSql & " ? AS [作成日時]"
        Call xParameterList.AddVarchar(apstrParam_CreateDate, 26)   '<作成日時, varchar(26),>
        xSql = xSql & ",? AS [AspitID]"
        Call xParameterList.AddVarchar(SESSION("AspitId"), 60)      '<AspitID, nvarchar(60),>
        xSql = xSql & ",TMP_店舗.[企業CD]"
        xSql = xSql & ",TMP_店舗.[店舗CD]"
        xSql = xSql & " FROM ("
        xSql = xSql & cfGetTenpoSelectSqlSubQuery_Param(apintParam_FcMode, apstrLogonKigyoCd, apstrLogonUserId, xParameterList)
        xSql = xSql & ") AS TMP_店舗"
        If apstrParam_TenpoList <> "0" Then
            xSql = xSql & " WHERE TMP_店舗.表示順 IN (?"
            Call xParameterList.AddNumeric(xArray(0), 4, 0)
            For xIdx = 1 To Ubound(xArray)
                xSql = xSql & ",?"
                Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)
            Next
            xSql = xSql & ")"
        End If
    End If
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogAndWorkForTAPD30(status.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertLogAndWorkForTAPD30 = True
    
End Function

Function afStartTAPD30()
'************************************************************************
'*  関数名      : Function afStartTAPD30
'*  機能概要    : TAPD30.exe起動
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev 22.7.19  V2A9-306 売上日報入力の機能追加 by 吉村
'************************************************************************
Dim xExe
Dim wshShell        'オブジェクト
    
    afStartTAPD30 = False
    
    'TAPD30.exe ([L_ダウンロードログF].[処理ID])
    xExe = SERVER_EXEPATH & "\BATCH\TAPD30\TAPD30.exe " & apstrParam_ShoriId

    
    If apblnDegugMode Then
        Call csOutputLogTxt(err.number, "afStartTAPD30(status.asp)" & ":【Exe】" & xExe, "Debug", P_CON_LOG_NAME)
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
        apstrDetail = "afStartTAPD30(status.asp):" & err.Description & "【Exe】" & xExe
        Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
        Exit Function
    End If
    
    afStartTAPD30 = True
    
End Function

Function afGetLDownloadLogStatus(ByRef rValue)
'************************************************************************
'*  関数名      : Function afGetLDownloadLogStatus
'*  機能概要    : 処理ステータス取得処理
'*  引数        : ByRef rValue : 処理ステータス
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev 22.7.19  V2A9-306 売上日報入力の機能追加 by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
    
    afGetLDownloadLogStatus = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT [処理ｽﾃｰﾀｽ] FROM [L_ダウンロードログF] WITH(NOLOCK) WHERE [処理ID] = ?"
    Call xParameterList.AddNumeric(apstrParam_ShoriId, 32, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetLDownloadLogStatus(status.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        rValue = CStr(xDBResult.FirstData)
    Case Else
        apstrMessage = MSG_ERR001
        apstrDetail = "afGetLDownloadLogStatus(status.asp):" & err.Description & "【SQL】" & xSql
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetLDownloadLogStatus = True
    
End Function


Sub asResponseResult()
'************************************************************************
'*  関数名      : Sub asResponseResult
'*  機能概要    : 終了処理
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 11.7.8  新規作成 by 吉村
'*              : Rev 19.9.6   No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'*              : Rev 22.7.19  V2A9-306 売上日報入力の機能追加 by 吉村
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
            If apintProgramType = 1 Then
                Select Case apcurProgress
                Case 998    'StatusCode.NoData
                    '検索ﾃﾞｰﾀはありませんでした
                    apstrMessage = MSG_ERR024
                Case 999    'StatusCode.NG
                    '処理がタイムアウトになりました<br>時間をおいて再度実行してください
                    apstrMessage = MSG_ERR001
                Case Else
                    '帳票出力に失敗しました
                    apstrMessage = MSG_ERR027 & fName
                End Select
            Else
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
	<input type="hidden" id="hidFilePath" value="<% = Replace(apstrParam_FilePath,"\\","\") %>" />
	<input type="hidden" id="hidFileName" value="<% = xFileName %>" />
	<input type="hidden" id="hidShoriId" value="<% = apstrParam_ShoriId %>" />
</div>
<%= xPreviewScript%>
<%
End Sub
%>
