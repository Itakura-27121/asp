<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload_layeriframe_Start.asp
'*  機能概要    : アップロード処理のファイルアップロード開始処理
'*  備考        : (レイヤ内インラインフレーム)
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*              : Rev 14.7.8  仕入先ログイン時処理修正 by 福岡
'*              : Rev 17.4.20 店舗ログイン時アップロード失敗する不具合を修正 by 末永
'************************************************************************
	'■変数宣言
	Dim xIdx
	
	Dim apstrShoriId		'処理ID
	Dim apstrExecuteTime	'実行日時
	Dim apstrFileName		'ファイル名
	Dim apstrFilePath		'ファイルパス
	Dim apIntWriteFlg       'モード（0:上書き、1:追記）	
	Dim apstrTenpoIndex     '選択店舗INDEX（カンマ区切り）
	Dim apstrTenpoCd        '選択店舗CD（カンマ区切り）
	Dim apstrGyotaiCd       '選択業態CD（カンマ区切り）
	Dim apstrKitenDay       '基点日
	Dim apstrSysDate        '作成日時
	Dim apintUnit           'アップロード対象(0:指定なし 1:業態 2:店舗）	
    Dim apTest
' Add -S- Rev 14.7.8
	Dim aplngKigyoCd		'企業CD
' Add -E- Rev 14.7.8

	'ログ名称は決め打ち
	If apblnConst_DebugMode Then
		apstrLogName = "tmf740_DebugMode"
	Else
		apstrLogName = "tmf740"
	End If
	
	'ｼｽﾃﾑ日付取得
	apstrSysDate = cfSetDatetime()
	
	'ｾｯｼｮﾝID取得
	apstrSessionID = session.SessionID		
	
	'主処理
	If afMain() Then
		'アップロード履歴画面へ転送
		Call asCreateFowardingHtml
	Else
		Call asCreateErrorHtml
	End If
	
Function afMain()
	
	afMain = False		
	
	'開始時刻取得
	apstrExecuteTime = cfSetDatetime()		
	
	apintUnit = cfRequestToCStr("hidUnit")
	
	'--------------------------------------------------
	' アップロード処理
	'--------------------------------------------------
	If Not afUploadLogic() Then
		Exit Function
	End If				
	
	'-------------------------------------------------
	' 店舗CD取得
	'-------------------------------------------------				
    If Not(afGetTenpo(apstrTenpoCd, apstrTenpoIndex, G_CON_TENPO_KBN_ALL)) Then 
	    Exit Function
    End If   
              
	'--------------------------------------------------
	' テーブル登録処理
	'--------------------------------------------------
	If Not afInsertLogTable() Then
		Exit Function
	End If
		
	'--------------------------------------------------
	' アップロードバッチ開始処理
	'--------------------------------------------------
	If Not afKickBatchExe() Then
		Exit Function
	End If		
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
	    Exit Function
	End If		
	
    '--------------------------------------------------
    ' ワーク登録(WM_オーダーブックDL対象業態店舗）
    '--------------------------------------------------
    If Not afWkTouroku() Then
		Exit Function
	End If        
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	afMain = True
	
End Function


Function afUploadLogic()
'************************************************************************
'*  関数名      : Function afUploadLogic
'*  機能概要    : アップロード処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	Dim objFSO
	Dim objBASP
	Dim xFolderPath
	Dim xTmpBinary
	Dim xWriteLen	
	
	afUploadLogic = False
	
	'作業フォルダパス取得
	xFolderPath = Server.MapPath(LOAD_MAPPATH)
	xFolderPath = xFolderPath & "\Tmpfile\"
	xFolderPath = xFolderPath & "apcsv"
	xFolderPath = xFolderPath & Right("00000000" & Trim(Session("wk_ComCd")), 8)
	xFolderPath = xFolderPath & Right("0000" & Trim(Session("wk_BrcCd")), 4)
	xFolderPath = xFolderPath & cfFormatDateTime_YYYYMMDDHHMMSS(apstrExecuteTime)
	xFolderPath = xFolderPath & Trim(Session("ComType"))
	xFolderPath = xFolderPath & ASPIT_TYPE
	
On Error Resume Next
	
	'作業フォルダ作成
	Set objFSO  = Server.CreateObject("Scripting.FileSystemObject")
	If Not(objFSO.FolderExists(xFolderPath)) Then
		objFSO.CreateFolder(xFolderPath)
	End If
	Set objFSO = Nothing
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUploadLogic(upload_layeriframe_Start.asp):作業フォルダ作成に失敗:" & err.Description, "Error",apstrLogName)
		Set objNTFile = Nothing
		Exit Function
	End If
	
	'アップロードデータ取得
	xTmpBinary = Request.BinaryRead(Request.TotalBytes)
	Set objBASP  = Server.CreateObject("BASP21")
	If objBASP.FormFileSize(xTmpBinary,"uploadFile1") = 0 Then
		Call csOutputLogTxt(err.number, "afUploadLogic(upload_layeriframe_Start.asp):ファイルアップロードに失敗:空ファイル", "Error", apstrLogName)
		Set objBASP = Nothing
		Exit Function
	End If

	'ファイル名取得
	apstrFileName = objBASP.FormFileName(xTmpBinary,"uploadFile1")
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUploadLogic(upload_layeriframe_Start.asp):ファイル名取得に失敗:" & err.Description, "Error",apstrLogName)
		Set objBASP = Nothing
		Exit Function
	End If
	If apstrFileName = "" Then
		Call csOutputLogTxt(err.number, "afUploadLogic(upload_layeriframe_Start.asp):ファイル名取得に失敗:空ファイル", "Error", apstrLogName)
		Set objBASP = Nothing
		Exit Function
	End If
	If InstrRev(apstrFileName, "\") <> 0 Then
		If apstrFileName <> Mid(apstrFileName, InstrRev(apstrFileName, "\")) Then
			apstrFileName = Mid(apstrFileName, InstrRev(apstrFileName, "\") + 1)
		End If
	End If
	
	'アップロードファイル保存
	apstrFilePath = xFolderPath & "\" & apstrFileName
	xWriteLen = objBASP.FormSaveAs(xTmpBinary,"uploadFile1", apstrFilePath)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUploadLogic(upload_layeriframe_Start.asp):ファイルアップロードに失敗:" & err.Description, "Error",apstrLogName)
		Set objBASP = Nothing
		Exit Function
	End If
	
	'引継値取得	
	apIntWriteFlg    = objBASP.Form(xTmpBinary,"hidWrite")	
	apstrTenpoIndex  = objBASP.Form(xTmpBinary,"hidTenpo")
	apstrGyotaiCd    = objBASP.Form(xTmpBinary,"hidGyotai")
	apstrKitenDay    = objBASP.Form(xTmpBinary,"hidKiten")
	apintUnit        = objBASP.Form(xTmpBinary,"hidUnit")
' Add -S- Rev 14.7.8
	aplngKigyoCd     = objBASP.Form(xTmpBinary,"hidKigyoCd")
' Add -E- Rev 14.7.8
	
	Set objBASP = Nothing	
	
	Call csOutputLogDebug("afUploadLogic(upload_layeriframe_Start.asp)", "ファイルアップロード完了：xWriteLen＝" & xWriteLen & vbCrLf & "apstrFilePath＝" & apstrFilePath, apblnConst_DebugMode)
	
	afUploadLogic = True
	
End Function


Function afInsertLogTable()
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : テーブル登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xUnit
	Dim xFlg
	Dim objBASP	
	Dim xTmpBinary
	
	afInsertLogTable = False	
	
	'発注単位が未選択の場合
	If CInt(apintUnit) = 0 Then
	    xUnit = 0
	Else
	    xUnit = apintUnit
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Exit Function
	End If
	
	'登録処理
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_OB]"
	xSql = xSql & "([実行日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[実行ﾕｰｻﾞID]"
	xSql = xSql & ",[処理ｽﾃｰﾀｽ]"
	xSql = xSql & ",[ULモード]"
	xSql = xSql & ",[業態店舗区分]"
	xSql = xSql & ",[対象件数]"
	xSql = xSql & ",[処理件数]"
	xSql = xSql & ",[ｴﾗｰ件数]"
	xSql = xSql & ",[処理対象ﾌｧｲﾙ名]"
	xSql = xSql & ")"
	xSql = xSql & " VALUES"
	xSql = xSql & "(?"
	Call xParameterList.AddVarchar(apstrExecuteTime, 19)			'実行日時:Varchar(19)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        'ﾛｸﾞｲﾝ企業CD:Numeric(8, 0)	
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'実行ﾕｰｻﾞID:Varchar(8)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 3, 0)							'処理ｽﾃｰﾀｽ:Numeric(3, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apIntWriteFlg, 1, 0)				'ULモード:Numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xUnit, 1, 0)				        '業態店舗区分:Numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 8, 0)							'対象件数:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 8, 0)							'処理件数:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 8, 0)							'ｴﾗｰ件数:Numeric(8, 0)
	xSql = xSql & ",?"	
	Call xParameterList.AddVarchar(apstrFileName, 200)				'処理対象ﾌｧｲﾙ名:Varchar(200)
	
	xSql = xSql & ")"
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertLogTable(upload_layeriframe_Start.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Exit Function
	End If
	
	xParameterList.Clear()
	xSql = "SELECT"
	xSql = xSql & " @@IDENTITY"
	xSql = xSql & " FROM [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_OB]"
	Select Case cfGetSearchData_Param(xSql, xParameterList, apstrShoriId, "afInsertLogTable(upload_layeriframe_Start.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	afInsertLogTable = True
	
End Function


Function afKickBatchExe()
'************************************************************************
'*  関数名      : Function afKickBatchExe
'*  機能概要    : アップロードバッチ開始処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	Dim objWScript
	Dim xExe
	
	afKickBatchExe = False
	
On Error Resume Next
	
	'--------------------------------------------------
	' バッチ処理EXEを実行
	'   引数１．ﾌｧｲﾙﾊﾟｽ
	'   引数２．処理ID
	'   引数３．ﾕｰｻﾞID
	'   引数４．ログイン企業コード
	'   引数５．SessionID
	'   引数６．作成日時
	'   引数７．アップロード対象（０：指定なし　１：業態　２：店舗）
	'   引数８．ログインユーザ区分
	'   引数９．更新モード（０：上書き　１：追記）
	'--------------------------------------------------
	xExe = ""
	
	xExe = xExe & SERVER_EXEPATH & "\BATCH\TMP74U\TMP74U.exe"	            'AspitWeb用
	'xExe = xExe & "C:\ASPIT\ASPIT_Batch\TMP74U\bin\Debug\TMP740U.exe"      'ローカル用
	
	xExe = xExe & " """ & apstrFilePath & """"	    '1   
	xExe = xExe & " """ & apstrShoriId & """"	    '2
    xExe = xExe & " """ & apstrLogonUserId & """"   '3
    xExe = xExe & " """ & aplngLogonKigyoCd & """"  '4
    xExe = xExe & " """ & Session.SessionID & """"  '5
    xExe = xExe & " """ & apstrSysDate & """"       '6
    xExe = xExe & " """ & apintUnit & """"          '7
    xExe = xExe & " """ & apstrComType & """"       '8
    xExe = xExe & " """ & apIntWriteFlg & """"      '9
    	
	Call csOutputLogDebug("afKickBatchExe(upload_layeriframe_Start.asp)", "【Exe】" & xExe, apblnConst_DebugMode)
	
	'EXE実行
	Set objWScript = Server.CreateObject("WScript.Shell")
	objWScript.Run xExe
	Set objWScript = Nothing
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afKickBatchExe(upload_layeriframe_Start.asp):バッチ起動に失敗:" & err.Description & "【Exe】" & xExe, "Error", apstrLogName)
		Exit Function
	End If
	
	afKickBatchExe = True
	
End Function

Function afGetTenpo(ByRef rSelectCd, ByVal vSelectIdx, ByVal vTenpoKbn)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗CDを取得
'*  引数        : ByRef rTenpoCd    : 選択店舗CD(OUT)
'*		        : ByVal vSelectIdx  : 選択店舗INDEX(IN)
'*		        : ByVal vTenpoKbn   : 店舗区分(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*              : Rev 14.7.8  仕入先ログイン時処理修正 by 福岡
'*              : Rev 17.4.20 店舗ログイン時アップロード失敗する不具合を修正 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetTenpo = False

    If apstrComType = CON_SIIRE Or apstrComType = CON_TENPO Then
        If vSelectIdx <> 0 Then
            rSelectCd = vSelectIdx
            afGetTenpo = True
            Exit Function
        End If
    End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Exit Function
	End If
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & "  [店舗CD]"
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
' Add -S- Rev 14.7.8
    If apstrComType = CON_SIIRE Then
		xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI, False, aplngLogonKigyoCd, aplngLogonTenpoCd, vTenpoKbn, apstrKitenDay, aplngKigyoCd, "0", xParameterList)
    Else
' Add -E- Rev 14.7.8
	    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, vTenpoKbn, apstrKitenDay, "0", vSelectIdx, xParameterList)
' Add -S- Rev 14.7.8
    End If
' Add -E- Rev 14.7.8
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
		For xIdx = 0 To UBound(xTempTbl, 2)
		    If xIdx = 0 Then
    		    rSelectCd = xTempTbl(0, 0)
		    Else
    		    rSelectCd = rSelectCd & "," & xTempTbl(0, xIdx)
		    End If
		Next
		
		'配送部門の場合、配送部門名取得
		If vTenpoKbn = G_CON_TENPO_KBN_HAISOU Then
		    xstrBumonNm = xTempTbl(1, 0)
		End If
		afGetTenpo = True
	End Select
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	Set xParameterList = Nothing
	
End Function

Function afWkTouroku()
'************************************************************************
'*  関数名      : Function afWkTouroku
'*  機能概要    : 対象店舗/業態をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	Dim xFlg
	
	afWkTouroku = False
	xFlg = false
	
	'◆業態選択時
	If CInt(apintUnit) = P_CON_UNIT_GYOTAI Then
	    xArray = Split(apstrGyotaiCd, ",")
	ElseIf CInt(apintUnit) = P_CON_UNIT_TENPO Then
	'◆店舗選択時
	    xArray = Split(apstrTenpoCd, ",")
	Else
	'◆未選択時(全業態/全店舗登録)
	    xArray = Split(apstrTenpoCd, ",")
	    xFlg = True
	End If
	
	For xIdx = 0 To UBound(xArray)
	    Set xParameterList = New ParameterList
    	
	    xSql = "INSERT INTO [WM_オーダーブックUL対象業態店舗] ( "
	    xSql = xSql & "  [SESSIONID]"
	    xSql = xSql & " ,[作成日時]"
	    xSql = xSql & " ,[対象企業CD]"
	    xSql = xSql & " ,[対象業態店舗CD])"
	    xSql = xSql & " VALUES ("
	    xSql = xSql & "   ?"
	    Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	    xSql = xSql & " , ?"
	    Call xParameterList.AddVarchar(apstrSysDate,19)             '作成日時：Varchar(19)
	    xSql = xSql & " , ?"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	    'ﾛｸﾞｲﾝ企業CD：Numeric(8,0)	    
	    xSql = xSql & " , ?"
	    Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'店舗CD or 業態CD：Numeric(4,0)
	    xSql = xSql & " )"
    	
	    'INSERT実行
	    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afWkTouroku(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		    Set xParameterList = Nothing
		    Exit Function
	    End If
	Next
	
	'◆発注単位未選択時、残りの業態を登録
	If xFlg = True Then
	    xArray = Split(apstrGyotaiCd, ",")
	    For xIdx = 0 To UBound(xArray)
	        Set xParameterList = New ParameterList
        	
	        xSql = "INSERT INTO [WM_オーダーブックUL対象業態店舗] ( "
	        xSql = xSql & "  [SESSIONID]"
	        xSql = xSql & " ,[作成日時]"
	        xSql = xSql & " ,[対象企業CD]"
	        xSql = xSql & " ,[対象業態店舗CD])"
	        xSql = xSql & " VALUES ("
	        xSql = xSql & "   ?"
	        Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	        xSql = xSql & " , ?"
	        Call xParameterList.AddVarchar(apstrSysDate,19)             '作成日時：Varchar(19)
	        xSql = xSql & " , ?"
	        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	    'ﾛｸﾞｲﾝ企業CD：Numeric(8,0)	    
	        xSql = xSql & " , ?"
	        Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'業態CD：Numeric(4,0)
	        xSql = xSql & " )"
        	
	        'INSERT実行
	        If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afWkTouroku(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		        Set xParameterList = Nothing
		        Exit Function
	        End If
	    Next
	End If
	Set xParameterList = Nothing
	afWkTouroku = True
End Function

Sub asCreateFowardingHtml()
'************************************************************************
'*  関数名      : Sub asCreateFowardingHtml()
'*  機能概要    : アップロード履歴画面へ転送するHTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
'インラインフレーム内HTMLを作成（アップロード履歴画面へ転送）
Response.Clear()
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body onload="parent.asOpenPopupUploadHistoryLayer('<% = apstrShoriId %>')">
</body>
<%
' 共通Javascript読み込み
Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
%>
</script>
</html>
<%
End Sub

Sub asCreateErrorHtml()
'************************************************************************
'*  関数名      : Sub asCreateErrorHtml()
'*  機能概要    : エラーメッセージ表示HTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
'インラインフレーム内HTMLを作成
Response.Clear()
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
%>
<link rel="StyleSheet" type="text/css" href="<%= TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tmf740/tmf740.css">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<table width="100%" height="70%">
<tr>
	<td class="forMessage cell_center">
		<% = MSG_ERR040 %>
	</td>
</tr>
</table>

</body>
</html>
<%
End Sub
%>
