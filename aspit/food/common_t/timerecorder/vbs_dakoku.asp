<!-- vbs_dakoku.asp -->
<%
'************************************************************************
'*  ファイル名  : vbs_dakoku.asp
'*  機能概要    : 打刻関連関数
'*  備考        :
'*              : Rev 12.2.6  新規作成 by 神田
'*              : Rev 12.9.24 B_自動打刻管理Fの登録処理を追加 by 神田
'*              : Rev 12.10.15 cfInsertDakokuTime()引数の存在チェック処理追加 by 神田
'*              : Rev 13.2.15 関数csPutTimeRecorderLog()の追加と操作ログ追加 by 神田
'*              : Rev 17.9.12  No.16_070 【その他】サーバ負荷とエラー対策(s-9) by 吉村
'*              :              ・EXISTS書換、WITH(NOLOCK)付与によるSQL性能改善
'************************************************************************
%>

<%
Function cfInsertDakokuTime(ByVal vKigyoCode, ByVal vTenpoCode, ByVal vJugyouinCode, ByVal vDate, _
                            ByVal vDakokuTime, ByVal vDakokuKubun, ByVal vMarumeTime, ByVal vCount, ByVal vUserId,_
                            ByRef rResult, ByVal vLocalFlag)
'************************************************************************
'*  関数名      : Function cfInsertDakokuTime()
'*  機能概要    : 打刻処理
'*  引数        : vKigyoCode    : 企業CD
'*              : vTenpoCode    : 店舗CD
'*              : vJugyouinCode : 従業員CD
'*              : vDate         : 年月日
'*              : vDakokuTime   : 打刻日時
'*              : vDakokuKubun  : 打刻区分
'*              : vMarumeTime   : まるめ時刻
'*              : vCount        : ｶｳﾝﾄ数
'*              : vUserId       : ﾕｰｻﾞID
'*              : rResult       : 共通処理結果
'*              : vLocalFlag    : ローカル実行フラグ[True:ローカル/False:サーバー]
'*  戻り値      : True:処理成功 / False:処理失敗
'*  備考        : 
'*  更新履歴    : Rev 12.2.6 新規作成 by 神田
'*              : Rev 17.9.12  No.16_070 【その他】サーバ負荷とエラー対策(s-9) by 吉村
'*              :              ・EXISTS書換、WITH(NOLOCK)付与によるSQL性能改善
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRcdCount
Dim xResultCode

On Error Resume Next


	cfInsertDakokuTime = False


	'引数の存在チェック
	If CStr(vKigyoCode) = "" Or CStr(vTenpoCode) = "" Or _
	   CStr(vJugyouinCode) = "" Or CStr(vDate) = "" Or _
	   CStr(vDakokuTime) = "" Or CStr(vDakokuKubun) = "" Then
		'企業CD・店舗CD・従業員CD・年月日・打刻日時・打刻区分が入力されていない場合、エラー処理として返す
		Dim xErrText
		xErrText = ""
		xErrText = xErrText & "企業CD=" & CStr(vKigyoCode) & ",入力店舗CD=" & CStr(vTenpoCode)
		xErrText = xErrText & ",社員CD=" & CStr(vJugyouinCode) & ",年月日=" & CStr(vDate)
		xErrText = xErrText & ",打刻日時=" & CStr(vDakokuTime) & ",打刻区分=" & CStr(vDakokuKubun)
		Call csOutputLogTxt(err.number, "cfInsertDakokuTime(vbs_dakoku.asp):引数存在チェックエラー:" & xErrText, "Error", "timerecorder")
		Exit Function
	End If


	'操作ログ【処理開始】
	Call csPutTimeRecorderLog(vKigyoCode, vTenpoCode, vLocalFlag, "社員CD[" & CStr(vJugyouinCode) & "] 打刻処理開始")

	objConn.BeginTrans	'ﾄﾗﾝｻﾞｸｼｮﾝ開始

	'操作ログ
	Call csPutTimeRecorderLog(vKigyoCode, vTenpoCode, vLocalFlag, "  B_ﾀｲﾑﾚｺｰﾀﾞｰFの削除開始")

	'打刻データ登録
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF"
	xSql = xSql & " WHERE 企業CD   =  " & vKigyoCode
	xSql = xSql & "   AND 社員CD   =  " & vJugyouinCode
	xSql = xSql & "   AND 年月日   = '" & vDate & "'"
	xSql = xSql & "   AND 打刻日時 = '" & vDakokuTime & "'"
	objConn.execute xSql
	If err <> 0 Then
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		Call csOutputLogTxt(err.number, "cfInsertDakokuTime(vbs_dakoku.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
		Exit Function
	End If

	'操作ログ
	Call csPutTimeRecorderLog(vKigyoCode, vTenpoCode, vLocalFlag, "  B_ﾀｲﾑﾚｺｰﾀﾞｰFの登録開始")

	xSql = ""
	xSql = xSql & "INSERT INTO B_ﾀｲﾑﾚｺｰﾀﾞｰF"
	xSql = xSql & "     ( 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 打刻日時"
	xSql = xSql & "     , 打刻区分"
	xSql = xSql & "     , 入力店舗CD"
	xSql = xSql & "     , まるめ時刻"
	xSql = xSql & "     , カウント数"
	xSql = xSql & "     , 処理ステータス"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 更新日付"
	xSql = xSql & ") VALUES "
	xSql = xSql & "     (  " & vKigyoCode
	xSql = xSql & "     ,  " & vJugyouinCode
	xSql = xSql & "     , '" & vDate & "'"
	xSql = xSql & "     , '" & vDakokuTime & "'"
	xSql = xSql & "     ,  " & vDakokuKubun
	xSql = xSql & "     ,  " & vTenpoCode
	xSql = xSql & "     , '" & vMarumeTime & "'"
	xSql = xSql & "     ,  " & vCount
	xSql = xSql & "     , 0"
	xSql = xSql & "     , '" & vUserId & "'"
	xSql = xSql & "     , '" & vDakokuTime & "'"
	xSql = xSql & ") "
	objConn.execute xSql
	If err <> 0 Then
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		Call csOutputLogTxt(err.number, "cfInsertDakokuTime(vbs_dakoku.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
		Exit Function
	End If

	'操作ログ
	Call csPutTimeRecorderLog(vKigyoCode, vTenpoCode, vLocalFlag, "  B_自動打刻管理Fの登録開始")

On Error GoTo 0

    '自動退勤ﾊﾞｯﾁ用のB_自動打刻管理Fの登録処理
    '  【条件】①M_社員.出退勤管理区分 = 1 の従業員
    '          ②M_勤怠基本.退勤時間設定区分 <> 0
    '          ③B_自動打刻管理F が登録されていない
    '        ①～③全てを満たす場合に、登録処理を行う
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " INSERT INTO B_自動打刻管理F "
    xSql = xSql & "      ( 企業CD "
    xSql = xSql & "      , 社員CD "
    xSql = xSql & "      , 年月日 "
    xSql = xSql & "      , 状態 "
    xSql = xSql & "      , ﾕｰｻﾞID "
    xSql = xSql & "      , 更新日付 "
    xSql = xSql & " )"
    xSql = xSql & " SELECT "
    xSql = xSql & "       ? AS 企業CD "
    xSql = xSql & "     , ? AS 社員CD "
    xSql = xSql & "     , ? AS 年月日 "
    xSql = xSql & "     , 0 AS 状態 "
    xSql = xSql & "     , ? AS ﾕｰｻﾞID "
    xSql = xSql & "     , ? AS 更新日付 "
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)    '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vJugyouinCode, 8, 0) '社員CD, numeric(8, 0)
    Call xParameterList.AddVarchar(vDate, 10)           '年月日, varchar(10)
    Call xParameterList.AddVarchar(vUserId, 8)          'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(vDakokuTime, 19)     '更新日付, varchar(19)
    xSql = xSql & "   FROM M_社員 WITH(NOLOCK)"
    xSql = xSql & "  WHERE M_社員.企業CD = ?"
    xSql = xSql & "    AND M_社員.社員CD = ?"
    xSql = xSql & "    AND M_社員.出退勤管理区分 = 1"
    xSql = xSql & "    AND NOT EXISTS"
    xSql = xSql & "    (SELECT * FROM B_自動打刻管理F"
    xSql = xSql & "     WHERE B_自動打刻管理F.企業CD = M_社員.企業CD"
    xSql = xSql & "     AND B_自動打刻管理F.社員CD = M_社員.社員CD"
    xSql = xSql & "     AND B_自動打刻管理F.年月日 = ?"
    xSql = xSql & "    )"
    xSql = xSql & "    AND EXISTS"
    xSql = xSql & "    (SELECT * FROM VM_店舗別勤怠設定 WITH(NOLOCK)"
    xSql = xSql & "     WHERE VM_店舗別勤怠設定.企業CD = M_社員.企業CD"
    xSql = xSql & "     AND VM_店舗別勤怠設定.店舗CD = (CASE WHEN M_社員.新店舗開始日 <= ? THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)"
    xSql = xSql & "     AND VM_店舗別勤怠設定.退勤時間設定区分 <> 0"
    xSql = xSql & "    )"
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)        '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vJugyouinCode, 8, 0)     '社員CD, numeric(8, 0)
    Call xParameterList.AddVarchar(vDate, 10)               '年月日, varchar(10)
    Call xParameterList.AddVarchar(vDate, 10)               '新店舗開始日, varchar(10)
    xParameterList.RecompileOption = G_CON_RECOMPILE_FORCE  '改修前準拠のためRECOMPILEあり
    'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "cfInsertDakokuTime(vbs_dakoku.asp)", "timerecorder", False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        objConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing


	objConn.CommitTrans	'ｺﾐｯﾄ

	'操作ログ
	Call csPutTimeRecorderLog(vKigyoCode, vTenpoCode, vLocalFlag, "  共通処理cfKintaiDataUpdate()開始")

	'共通処理実行
	rResult= cfKintaiDataUpdate(G_CON_TB_PROC_FLAG_TIMERECORDER _
									, Session.SessionID _
									, vDakokuTime _
									, vUserId _
									, vKigyoCode _
									, vJugyouinCode _
									, vDate _
									, vDakokuKubun _
									, vDakokuTime _
									, vMarumeTime _
									, vCount _
									, vTenpoCode _
									, False)

	'操作ログ【処理終了】
	Call csPutTimeRecorderLog(vKigyoCode, vTenpoCode, vLocalFlag, "社員CD[" & CStr(vJugyouinCode) & "] 打刻処理終了")


	cfInsertDakokuTime = True

End Function
%>

<%
Sub csPutTimeRecorderLog(vKigyoCode, vTenpoCode, vLocalFlag, vContent)
'************************************************************************
'*  関数名　　      : csPutTimeRecorderLog
'*  機能概要　　　　: ﾀｲﾑﾚｺｰﾀﾞｰ出力用ﾛｸﾞ
'*  引数　　　　　　: vKigyoCode : 企業CD
'*  　　　　　　　　: vTenpoCode : 店舗CD
'*  　　　　　　　　: vLocalFlag : ローカルフラグ[True:ローカル/False:サーバー]
'*  　　　　　　　　: vContent   : 出力内容
'*  備考　　　　　　: ﾀｲﾑﾚｺｰﾀﾞｰ(Web,Local)の操作ﾛｸﾞをｻｰﾊﾞｰ側で管理するために使用
'*  更新履歴　　　　: Rev 13.2.15 新規作成 by 神田
'************************************************************************

On Error Resume Next

Dim objFileSystem
Dim objTextStream
Dim objFileData
Dim xFilePath		'ﾌｧｲﾙﾊﾟｽ名
Dim xFolderPath		'ﾌｫﾙﾀﾞﾊﾟｽ名
Dim xFileFolder		'ﾌｧｲﾙﾌｫﾙﾀﾞ名(K + 企業CD)
Dim xFileName		'ﾌｧｲﾙ名(TimeRecorderLog + 店舗CD[9999])
Dim xLogLineText	'出力するﾃｷｽﾄ


	'ﾌｫﾙﾀﾞ名ｾｯﾄ
	xFileFolder = "K" & vKigyoCode
	'ﾌｧｲﾙ名ｾｯﾄ
	xFileName = "TimeRecorderLog" & Right("000" & vTenpoCode, 4)

    Set objFileSystem = Server.CreateObject("Scripting.FileSystemObject")

    '*** ﾌｫﾙﾀﾞのﾌﾙﾊﾟｽ名を生成 ******************************
    xFolderPath = Server.MapPath("/actionlog/")
    If Right(xFolderPath, 1) = "\" Then
		xFolderPath = xFolderPath & xFileFolder
    Else
        xFolderPath = xFolderPath & "\" & xFileFolder
    End If

    '*** ﾌｫﾙﾀﾞ存在ﾁｪｯｸ *************************************
    If objFileSystem.FolderExists(xFolderPath) = False Then
		'ﾌｫﾙﾀﾞ作成
		objFileSystem.CreateFolder(xFolderPath)
    End If


    '*** ﾌｧｲﾙのﾌﾙﾊﾟｽ名を生成 ********************************
    xFilePath = xFolderPath & "\" & xFileName & ".log"

	'*** ﾊﾞｯｸｱｯﾌﾟ処理 ***************************************
	If objFileSystem.FileExists(xFilePath) = True Then
		Set objFileData = objFileSystem.GetFile(xFilePath)	'ﾌｧｲﾙが存在する場合、ﾌｧｲﾙ情報を取得
		If objFileData.Size > LOGFILE_MAXSIZE Then			'ﾌｧｲﾙｻｲｽﾞをﾁｪｯｸ
			If objFileSystem.FolderExists(xFolderPath & "\bkup") = False Then	'ﾌｫﾙﾀﾞ存在ﾁｪｯｸ
				objFileSystem.CreateFolder(xFolderPath & "\bkup")				'ﾌｫﾙﾀﾞ作成
			End If
			'ﾌｧｲﾙ名変更及び移動
			objFileSystem.MoveFile xFilePath,xFolderPath & "\bkup" & "\" & xFileName & "_" & Format(Now,"yyyymmdd") & Left(Format(Now,"hhnnss"),4) & ".log"
		End If
		Set objFileData = Nothing
	End If


	'*** ﾛｸﾞ出力処理 ****************************************
    Application.Lock
    Set objTextStream = objFileSystem.OpenTextFile(xFilePath, 8, True, 0)
	'出力文字列作成
    xLogLineText = ""
    xLogLineText = xLogLineText & "出力内容:"
    xLogLineText = xLogLineText & "【環境】"
    If CBool(vLocalFlag) Then
		xLogLineText = xLogLineText & "ローカル"
    Else
		xLogLineText = xLogLineText & "サーバー"
    End If
    xLogLineText = xLogLineText & "【ｻｰﾊﾞｰ日時】" & Now()
    xLogLineText = xLogLineText & "【内容】" & vContent
    'ﾛｸﾞ出力
    objTextStream.WriteLine xLogLineText
    
    Application.Unlock

    objTextStream.Close
    Set objTextStream = Nothing
    Set objFileSystem = Nothing

End Sub
%>