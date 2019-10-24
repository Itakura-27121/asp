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
<!--#INCLUDE FILE="../tnf050/const.asp"-->
<!--#INCLUDE FILE="../tnf050/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tnf050/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	'■定数宣言
	'【更新対象テーブル区分値】
    Const P_CON_TABLE_TYPE_HACCHU_F             = 1 'N_発注F
    Const P_CON_TABLE_TYPE_NYUSHUKKAYOTEI_HF    = 2 'N_入出荷予定伝票HF
    Const P_CON_TABLE_TYPE_NYUSHUKKAYOTEI_MF    = 3 'N_入出荷予定伝票MF
    
	'■変数宣言
	Dim apintDefault_ErrCd			'エラーコード
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim aparrRecordTbl()			'表示レコード配列
	Dim aplngErrDataCount           '更新エラーデータ件数
	Dim apstrCurrentDateTime        '更新日時
	Dim apRequestDataMap
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
	apintDefault_ErrCd = 0
	
	'現在時刻の取得
	apstrCurrentDateTime = cfSetDatetime()
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiUpdate()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintDefault_ErrCd = 0 Then
		Call asCreateHtml_MeisaiUpdate()
	Else
		Response.Clear()
		Call asCreateHtml_MeisaiAjax_Error(P_CON_MEISAI_TYPE_UPDATE)
	End If
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiUpdate()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	
	'--------------------------------------------------------
	' 画面の内容をワークテーブルに反映
	'--------------------------------------------------------
	If Not afUpdateWork_Check_Input() Then
		Exit Sub
	End If
	
	'--------------------------------------------------------
	'更新対象データの存在チェック
	'--------------------------------------------------------
	If Not afValidate_Exist_TargetData() Then
	    Exit Sub
	End If
	
	'▼▼トランザクション▼▼
	objConn.BeginTrans
	'--------------------------------------------------------
	' 実テーブルの行ロック
	'--------------------------------------------------------
	If Not afLockMasterTable() Then
	    objConn.RollbackTrans
	    Exit Sub
	End If
	
	'--------------------------------------------------------
	' 他ユーザにより更新が行われていないかをチェック
	'--------------------------------------------------------
	If Not afUpdateWork_UpdateErrFlg() Then
		objConn.RollbackTrans
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 実テーブルの更新・削除
	'--------------------------------------------------------
	If Not afUpdateTable() Then
		objConn.RollbackTrans
		Exit Sub
	End If
	
	objConn.CommitTrans
	'▲▲コミット▲▲
	
	'--------------------------------------------------------
	' 更新不可明細があれば取得
	'--------------------------------------------------------
	If Not afGetWorkDataList_UpdateError() Then
		Exit Sub
	End If
	
End Sub


Function afValidate_Exist_TargetData()
'************************************************************************
'*  関数名      : Function afValidate_Exist_TargetData
'*  機能概要    : 更新対象の有無を判定
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afValidate_Exist_TargetData = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
	xSql = xSql & "SELECT [表示順_確定] "
	xSql = xSql & "FROM [WTN_コード無し発注照会] "
	xSql = xSql & " WHERE [WTN_コード無し発注照会].[SESSIONID] = ?"
    xSql = xSql & " AND [WTN_コード無し発注照会].[作成日時] = ?"
    xSql = xSql & " AND [WTN_コード無し発注照会].[更新対象フラグ] = 1 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
    
    'SQL実行
    Select Case cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_TargetData(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Exit Function
	Case SQL_DATA_NONE
		'更新対象データ無し
		Set xParameterList = Nothing
		apintDefault_ErrCd = P_CON_ERROR_CODE_TARGETDATA_NONE
		Exit Function
	Case Else
		'OK
	End Select
    
    Set xParameterList = Nothing
    
    afValidate_Exist_TargetData = True
        
End Function

Function afLockMasterTable()
'************************************************************************
'*  関数名      : Function afLockMasterTable
'*  機能概要    : 処理対象データのロック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
    
    afLockMasterTable = False
    
    Set xParameterList = New ParameterList
    
    '◆N_発注Fのロック
    'SQL文
    xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM [N_発注F] WITH (ROWLOCK, UPDLOCK)"
	xSql = xSql & " INNER JOIN [WTN_コード無し発注照会]"
	xSql = xSql & " ON [WTN_コード無し発注照会].[仕入先発注ID] = [N_発注F].[仕入先発注ID]"
	xSql = xSql & " WHERE [WTN_コード無し発注照会].[SESSIONID] = ?"
    xSql = xSql & " AND [WTN_コード無し発注照会].[作成日時] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
    xSql = xSql & " AND [WTN_コード無し発注照会].[更新対象フラグ] = 1 "
	
	'SQL実行
    Select Case cfIsExistData_Param(xSql, xParameterList, "afLockMasterTable[N_発注F](meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Exit Function
	End Select
	
	xParameterList.Clear()
    
    '◆N_入出荷予定伝票HFのロック
    'SQL文
    xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM [N_入出荷予定伝票HF] WITH (ROWLOCK, UPDLOCK)"
	xSql = xSql & " INNER JOIN [WTN_コード無し発注照会]"
	xSql = xSql & " ON [WTN_コード無し発注照会].[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND [WTN_コード無し発注照会].[伝票作成時納品日] = [N_入出荷予定伝票HF].[伝票作成時納品日]"
	xSql = xSql & " WHERE [N_入出荷予定伝票HF].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	xSql = xSql & " AND [WTN_コード無し発注照会].[SESSIONID] = ?"
    xSql = xSql & " AND [WTN_コード無し発注照会].[作成日時] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
    xSql = xSql & " AND [WTN_コード無し発注照会].[更新対象フラグ] = 1 "
	
	'SQL実行
    Select Case cfIsExistData_Param(xSql, xParameterList, "afLockMasterTable[N_入出荷予定伝票HF](meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Exit Function
	End Select
	
	xParameterList.Clear()
    
    '◆N_入出荷予定伝票MFのロック
    'SQL文
    xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM [N_入出荷予定伝票MF] WITH (ROWLOCK, UPDLOCK)"
	xSql = xSql & " INNER JOIN [WTN_コード無し発注照会]"
	xSql = xSql & " ON [WTN_コード無し発注照会].[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND [WTN_コード無し発注照会].[伝票作成時納品日] = [N_入出荷予定伝票MF].[伝票作成時納品日]"
	xSql = xSql & " AND [WTN_コード無し発注照会].[行番号] = [N_入出荷予定伝票MF].[行番号]"
	xSql = xSql & " WHERE [N_入出荷予定伝票MF].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	xSql = xSql & " AND [WTN_コード無し発注照会].[SESSIONID] = ?"
    xSql = xSql & " AND [WTN_コード無し発注照会].[作成日時] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
    xSql = xSql & " AND [WTN_コード無し発注照会].[更新対象フラグ] = 1 "
	
	'SQL実行
    Select Case cfIsExistData_Param(xSql, xParameterList, "afLockMasterTable[N_入出荷予定伝票MF](meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Exit Function
	End Select
    
    Set xParameterList = Nothing
    
    afLockMasterTable = True
    
End Function



Function afUpdateWork_UpdateErrFlg()
'************************************************************************
'*  関数名      : Function afUpdateWork_UpdateErrFlg
'*  機能概要    : 他ユーザにより更新が行われているデータを更新エラーにする
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_UpdateErrFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_コード無し発注照会] SET"
	xSql = xSql & " [更新エラーフラグ] = 1"
	xSql = xSql & " WHERE [WTN_コード無し発注照会].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_コード無し発注照会].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_コード無し発注照会].[更新対象フラグ] = 1"
	
	xSql = xSql & " AND ( EXISTS"
	'--未締データ
	xSql = xSql & " (SELECT *"
	xSql = xSql & " FROM [N_発注F] WITH(NOLOCK)"
	xSql = xSql & " WHERE [N_発注F].[仕入先発注ID] = [WTN_コード無し発注照会].[仕入先発注ID]"
	xSql = xSql & " AND ([N_発注F].[締フラグ] = 1 OR [N_発注F].[更新日付] > ?)"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'ワーク作成日時, varchar(19)
	xSql = xSql & " )"
	
	xSql = xSql & " OR EXISTS"
	'--締済データ
	xSql = xSql & " (SELECT *"
	xSql = xSql & " FROM [N_入出荷予定伝票MF] WITH(NOLOCK)"
	xSql = xSql & " WHERE [N_入出荷予定伝票MF].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	xSql = xSql & " AND [N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号] = [WTN_コード無し発注照会].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND [N_入出荷予定伝票MF].[伝票作成時納品日] = [WTN_コード無し発注照会].[伝票作成時納品日]"
	xSql = xSql & " AND [N_入出荷予定伝票MF].[行番号] = [WTN_コード無し発注照会].[行番号]"
	xSql = xSql & " AND [N_入出荷予定伝票MF].[更新日付] > ?)"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'ワーク作成日時, varchar(19)
	xSql = xSql & " )"
	
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_UpdateErrFlg(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_UpdateErrFlg = True
	
End Function


Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	
	
	afUpdateTable = False
	
	'◆未締データの更新(N_発注F)
	If Not afUpdateShokuzaiCD_HacchuF() Then
	    Exit Function
	End If
	
	'◆締済データの更新(N_入出荷予定伝票HF/MF)
	'--発注元仕入先食材CD,単位CD(N_入出荷予定伝票MF)
	If Not afUpdateShokuzaiCD_NyuShukkaMF() Then
	    Exit Function
	End If
	'--食材コード無し明細存在フラグ(N_入出荷予定伝票HF)
	If Not afUpdateShokuzaiCDNullDataFlg_NyuShukkaHF() Then
	    Exit Function
	End If
	
	
	afUpdateTable = True
	
End Function

Function afUpdateShokuzaiCD_HacchuF()
'************************************************************************
'*  関数名      : Function afUpdateShokuzaiCD_HacchuF
'*  機能概要    : [N_発注F].[発注元仕入先食材CD]の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : [食材名称][規格][入数][企業食材CD]はNullにする
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateShokuzaiCD_HacchuF = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [N_発注F] SET"
	xSql = xSql & " [発注元仕入先食材CD] = [WTN_コード無し発注照会].[食材CD]"
	xSql = xSql & ",[食材名称] = Null"
	xSql = xSql & ",[規格] = Null"
	xSql = xSql & ",[入数] = Null"
	xSql = xSql & ",[企業食材CD] = Null"
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)	'システム日付, varchar(19)
	xSql = xSql & " FROM [N_発注F]"
	xSql = xSql & " INNER JOIN [WTN_コード無し発注照会]"
	xSql = xSql & " ON [WTN_コード無し発注照会].[仕入先発注ID] = [N_発注F].[仕入先発注ID]"
	xSql = xSql & " WHERE [WTN_コード無し発注照会].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_コード無し発注照会].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_コード無し発注照会].[更新対象フラグ] = 1"
	xSql = xSql & " AND [WTN_コード無し発注照会].[更新エラーフラグ] = 0"
	
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateShokuzaiCD_HacchuF(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		'[L_ﾛｸﾞ]の出力
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing
		Exit Function
	End If
	
	'[L_ﾛｸﾞ]の出力
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
    
	Set xParameterList = Nothing
	
	afUpdateShokuzaiCD_HacchuF = True
	
End Function

Function afUpdateShokuzaiCD_NyuShukkaMF()
'************************************************************************
'*  関数名      : Function afUpdateShokuzaiCD_NyuShukkaMF
'*  機能概要    : [N_入出荷予定伝票MF].[発注元仕入先食材CD],[単位CD]の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateShokuzaiCD_NyuShukkaMF = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [N_入出荷予定伝票MF] SET"
	xSql = xSql & " [発注元仕入先食材CD] = [WTN_コード無し発注照会].[食材CD]"
	xSql = xSql & ",[単位CD] = [WTN_コード無し発注照会].[単位CD_マスタ]"
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)	'システム日付, varchar(19)
	xSql = xSql & " FROM [N_入出荷予定伝票MF]"
	xSql = xSql & " INNER JOIN [WTN_コード無し発注照会]"
	xSql = xSql & " ON [WTN_コード無し発注照会].[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND [WTN_コード無し発注照会].[伝票作成時納品日] = [N_入出荷予定伝票MF].[伝票作成時納品日]"
	xSql = xSql & " AND [WTN_コード無し発注照会].[行番号] = [N_入出荷予定伝票MF].[行番号]"
	xSql = xSql & " WHERE [N_入出荷予定伝票MF].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	xSql = xSql & " AND [WTN_コード無し発注照会].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_コード無し発注照会].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_コード無し発注照会].[更新対象フラグ] = 1"
	xSql = xSql & " AND [WTN_コード無し発注照会].[更新エラーフラグ] = 0"
	
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateShokuzaiCD_NyuShukkaMF(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		'[L_ﾛｸﾞ]の出力
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing
		Exit Function
	End If
	
	'[L_ﾛｸﾞ]の出力
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
	
	Set xParameterList = Nothing
	
	afUpdateShokuzaiCD_NyuShukkaMF = True
	
End Function

Function afUpdateShokuzaiCDNullDataFlg_NyuShukkaHF()
'************************************************************************
'*  関数名      : Function afUpdateShokuzaiCDNullDataFlg_NyuShukkaHF
'*  機能概要    : [N_入出荷予定伝票HF].[食材コード無し明細存在フラグ]の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateShokuzaiCDNullDataFlg_NyuShukkaHF = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [N_入出荷予定伝票HF] SET"
	xSql = xSql & " [食材コード無し明細存在フラグ] = 0"
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)	'システム日付, varchar(19)
	xSql = xSql & " FROM [N_入出荷予定伝票HF]"
	
	'====Where====
	xSql = xSql & " WHERE [N_入出荷予定伝票HF].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	
	xSql = xSql & " AND EXISTS("
	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM [WTN_コード無し発注照会]"
	xSql = xSql & " WHERE [WTN_コード無し発注照会].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_コード無し発注照会].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_コード無し発注照会].[更新対象フラグ] = 1"
	xSql = xSql & " AND [WTN_コード無し発注照会].[更新エラーフラグ] = 0"
	xSql = xSql & " AND [WTN_コード無し発注照会].[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND [WTN_コード無し発注照会].[伝票作成時納品日] = [N_入出荷予定伝票HF].[伝票作成時納品日]"
	xSql = xSql & " )"
	
	xSql = xSql & " AND NOT EXISTS("
	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM [N_入出荷予定伝票MF]"
	xSql = xSql & " WHERE [N_入出荷予定伝票MF].[発注元仕入先CD] = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND [N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND [N_入出荷予定伝票MF].[伝票作成時納品日] = [N_入出荷予定伝票HF].[伝票作成時納品日]"
	xSql = xSql & " AND IsNull([N_入出荷予定伝票MF].[発注元仕入先食材CD],'') = ''"
	xSql = xSql & " )"
	
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateShokuzaiCDNullDataFlg_NyuShukkaHF(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		'[L_ﾛｸﾞ]の出力
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing
		Exit Function
	End If
	
	'[L_ﾛｸﾞ]の出力
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
	
	Set xParameterList = Nothing
	
	afUpdateShokuzaiCDNullDataFlg_NyuShukkaHF = True
	
End Function

Function afGetWorkDataList_UpdateError()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_UpdateError
'*  機能概要    : エラー表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList_UpdateError = False
	
	Set xParameterList = New ParameterList
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [表示順_明細]"		            '0
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"		'1
	xSql = xSql & ",[発注元受信伝票番号]"		    '2
	xSql = xSql & ",[企業食材CD]"			        '3
	xSql = xSql & ",[食材CD]"			            '4
	xSql = xSql & ",[食材名称]"			            '5
	xSql = xSql & ",[規格]"			                '6
	xSql = xSql & ",[入数]"	                        '7
	xSql = xSql & ",[発注数量]"	                    '8
	xSql = xSql & ",[単位名称]"	                    '9
	xSql = xSql & ",[納品先表示名称]"	            '10
	xSql = xSql & ",[発注先仕入先名称]"	            '11
	xSql = xSql & ",[納品日]"	                    '12
	
	xSql = xSql & " FROM [WTN_コード無し発注照会] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [更新エラーフラグ] = 1"
	xSql = xSql & " ORDER BY [表示順_明細]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngErrDataCount, aparrRecordTbl, "afGetWorkDataList_UpdateError(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    'エラーデータ無し
		Erase aparrRecordTbl
	Case Else
		'エラーデータ有り
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList_UpdateError = True
	
End Function

Sub asCreateHtml_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiUpdate()
'*  機能概要    : 確認処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 更新エラー明細html出力関数はdefault_htmlに記載
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xIdx
	Dim xMaxPage

%>
<%'更新処理結果を出力 
    Call asCreateHtml_ResultMessage_Layer(MSG_INF003)
%>
<%'更新不可明細があれば一覧表示
If aplngErrDataCount > 0 Then
%>
<div id="divResult_MeisaiUpdate">
	<div class="forMessage">
        発注入力情報変更済みのため更新できません。
    </div>
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_MeisaiSearch_TableHeader()
	
	For xIdx = 0 To aplngErrDataCount - 1
		Call asCreateHtml_MeisaiSearch_TableField(P_CON_MEISAI_TYPE_UPDATE, xIdx)
	Next
	%>
	</table>
</div>
<%
End If
%>
<input type="hidden" id="hidMeisaiAjaxResult"	value="0" />
<input type="hidden" id="hidMeisaiType"	        value="<% = P_CON_MEISAI_TYPE_UPDATE %>" />

<%
End Sub

%>
