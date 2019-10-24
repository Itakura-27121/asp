<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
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
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../tmr270/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : title_ajax_vbs.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	'■変数宣言
	Dim xintKensaku			'検索処理結果
	
	Dim apintTitleCode      'タイトルコード
	Dim apstrTitleRyaku		'タイトル略称
	Dim apstrTitle1			'タイトル１
	Dim apstrTitle2  		'タイトル２
	Dim apintMode       	'処理ﾓｰﾄﾞ
	
	Dim apstrSysDate        'システム日付
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xTempCnt
	Dim xIdx
	Dim xMessage            'エラーメッセージ
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName    = cfRequestToCStr("strLogName")
	apintTitleCode  = cfRequestToCInt("intTitleCode", 0)
	apstrTitleRyaku = cfRequestToCStrWithBASP("strTitleRyaku", objBASP)
	apstrTitle1     = cfRequestToCStrWithBASP("strTitle1", objBASP)
	apstrTitle2     = cfRequestToCStrWithBASP("strTitle2", objBASP)
	apintMode       = cfRequestToCInt("intMode", 0)
	Set objBASP = Nothing
On Error GoTo 0
	
	'---------------------------------------------
	' セッションチェック
	'---------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If	
	
	'---------------------------------------------
	' DB接続
	'---------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If	
    
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
		
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case xintKensaku
	Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
		Response.Write("err")	
	Case P_CON_MEISAI_KENSAKU_SUCCESS	'処理成功
		Response.Write("success")
	Case P_CON_ERR_INSERT
	    Response.Write("Insert_Err")
	Case P_CON_ERR_UPDATE
	    Response.Write("Update_Err")
	End Select
	
'************************************************************************
'*  関数名　　: Sub asMain()
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.4.24 新規作成 by 原田
'************************************************************************
Sub asMain()
    xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
    apstrSysDate	= cfSetDatetime()			'ｼｽﾃﾑ日付
    
    '登録・更新前の存在チェック
    If Not afTourok_Kousin_Check(apintMode) Then Exit Sub    
    
    '▼▼▼トランザクション開始▼▼▼
	objConn.BeginTrans
	
    Select Case apintMode
    Case P_CON_TITLE_INSERT    '登録
        If Not afTitle_Insert() Then 
            objConn.RollbackTrans
            Exit Sub
        End If
    Case P_CON_TITLE_DELETE    '削除
        If Not afTitle_Delete() Then
            objConn.RollbackTrans
            Exit Sub
        End If
    Case P_CON_TITLE_UPDATE    '更新
        If Not afTitle_Update() Then
            objConn.RollbackTrans
            Exit Sub
        End If
    End Select
    
    objConn.CommitTrans
	'▲▲▲トランザクション終了▲▲▲
	
	xintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
End Sub

function afTourok_Kousin_Check(xFlag)
'************************************************************************
'*  関数名      : afTourok_Kousin_Check
'*  機能概要    : 登録・更新・削除前チェック
'*  引数        : xFlug(1:登録、2:更新、3:削除)
'*  戻り値      : True:成功 False:失敗
'*  備考        : cfMkArraySearchData_Param
'*				: (SQL_NG、 SQL_DATA_NONE、 SQL_SUCCESS)
'*  更新履歴　　: Rev 14.4.24 新規作成 by 原田
'************************************************************************	

	afTourok_Kousin_Check = false

	Set xParameterList = New ParameterList
	
   '明細
   	xSql = ""
   	xSql = xSql & "SELECT "
   	xSql = xSql & "		 企業CD "
   	xSql = xSql & "FROM M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ "
	xSql = xSql & "WHERE 企業CD = ? "
	xSql = xSql & "AND   ﾀｲﾄﾙCD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTitleCode, 4, 0)            'ﾀｲﾄﾙCD…Numeric(4, 0)
	
	xintKensaku =  cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTemp, "afTourok_Kousin_Check(meisaiTouroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	
		'登録
		If xFlag = P_CON_TITLE_INSERT Then
			If xintKensaku = SQL_SUCCESS Then
				xintKensaku = P_CON_ERR_INSERT
				Set xParameterList = Nothing 
				Exit Function			
			End If
		'更新
		ElseIf xFlag = P_CON_TITLE_UPDATE Then
			If xintKensaku = SQL_DATA_NONE Then
			    xintKensaku = P_CON_ERR_UPDATE
				Set xParameterList = Nothing 
				Exit Function			
			End If
		End If
		
    afTourok_Kousin_Check = true
	Set xParameterList = Nothing    
    
End function

'************************************************************************
'*  関数名　　: Sub afTitle_Insert()
'*  機能概要　: タイトル登録処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.4.24 新規作成 by 原田
'************************************************************************
Function afTitle_Insert()
    afTitle_Insert = false
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " INSERT INTO M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ ("
	xSql = xSql & "     企業CD, "
	xSql = xSql & "     ﾀｲﾄﾙCD, "
	xSql = xSql & "     ﾀｲﾄﾙ略称, "
	xSql = xSql & "     ﾀｲﾄﾙ1, "
	xSql = xSql & "     ﾀｲﾄﾙ2, "
	xSql = xSql & "     ﾕｰｻﾞID, "
	xSql = xSql & "     更新日付) "
	xSql = xSql & " VALUES ( "
	xSql = xSql & "     ?,"
	xSql = xSql & "     ?,"
	xSql = xSql & "     ?,"
	xSql = xSql & "     ?,"
	xSql = xSql & "     ?,"
	xSql = xSql & "     ?,"
	xSql = xSql & "     ?)"	
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTitleCode, 4, 0)            'ﾀｲﾄﾙCD…Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrTitleRyaku, 30)             'ﾀｲﾄﾙ略称…varchar(30)
	Call xParameterList.AddVarchar(apstrTitle1, 60)                 'ﾀｲﾄﾙ1…varchar(60)
	Call xParameterList.AddVarchar(apstrTitle2, 60)                 'ﾀｲﾄﾙ2…varchar(60)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'ﾕｰｻﾞID…varchar(8)
	Call xParameterList.AddVarchar(apstrSysDate, 19)	            'ｼｽﾃﾑ日付…varchar(19)

    If Not(cfExecSql_Param(xSql, xParameterList, xTempCnt, "afTitle_Insert(title_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then		
        call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing   		
		xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		exit function
	End If
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xTempCnt)
	Set xParameterList = Nothing    
	afTitle_Insert = true
End Function

'************************************************************************
'*  関数名　　: Sub afTitle_Delete()
'*  機能概要　: タイトル削除処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.4.24 新規作成 by 原田
'************************************************************************
Function afTitle_Delete()
    afTitle_Delete = false
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " DELETE FROM M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ "
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & "   AND ﾀｲﾄﾙCD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTitleCode, 4, 0)            'ﾀｲﾄﾙCD…Numeric(4, 0)

    If Not(cfExecSql_Param(xSql, xParameterList, xTempCnt, "afTitle_Delete(title_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then		
        call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xTempCnt)
		Set xParameterList = Nothing   		
		xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		exit function
	End If
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xTempCnt)
	Set xParameterList = Nothing    
	afTitle_Delete = true
End Function

'************************************************************************
'*  関数名　　: Sub afTitle_Update()
'*  機能概要　: タイトル更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.4.24 新規作成 by 原田
'************************************************************************
Function afTitle_Update()
    afTitle_Update = false
	Set xParameterList = New ParameterList	
	
	xSql = ""
   	xSql = xSql & "UPDATE M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ "
   	xSql = xSql & "SET "
   	xSql = xSql & "      ﾀｲﾄﾙ略称 = ? "
   	xSql = xSql & "     ,ﾀｲﾄﾙ1 = ? "
   	xSql = xSql & "     ,ﾀｲﾄﾙ2 = ? "
   	xSql = xSql & "     ,ﾕｰｻﾞID = ? "
   	xSql = xSql & "     ,更新日付 = ? "
   	xSql = xSql & " WHERE 企業CD = ? "
   	xSql = xSql & "   AND ﾀｲﾄﾙCD = ? "  	
	Call xParameterList.AddVarchar(apstrTitleRyaku, 30)             'ﾀｲﾄﾙ略称…varchar(30)
	Call xParameterList.AddVarchar(apstrTitle1, 60)                 'ﾀｲﾄﾙ1…varchar(60)
	Call xParameterList.AddVarchar(apstrTitle2, 60)                 'ﾀｲﾄﾙ2…varchar(60)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'ﾕｰｻﾞID…varchar(8)
	Call xParameterList.AddVarchar(apstrSysDate, 19)	            'ｼｽﾃﾑ日付…varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTitleCode, 4, 0)            'ﾀｲﾄﾙCD…Numeric(4, 0)

    If Not(cfExecSql_Param(xSql, xParameterList, xTempCnt, "afTitle_Update(title_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then		
        call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing   		
		xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		exit function
	End If
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xTempCnt)
	Set xParameterList = Nothing    
	afTitle_Update = true
End Function
%>
