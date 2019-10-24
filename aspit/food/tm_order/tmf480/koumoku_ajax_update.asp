<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf480/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : koumoku_ajax_update.asp
'*  機能概要    : 表示項目設定、更新ajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
	'■変数宣言
	Dim apResult        '処理結果
	Dim apstrId
	Dim apstrOrder
	Dim apstrKotei
	Dim apstrHyoji
	Dim apstrFormat
	Dim apstrMode       '処理ﾓｰﾄﾞ（true:ﾃﾞﾌｫﾙﾄ設定により設定削除　false:設定済により削除挿入)
	Dim apintMode2      '処理ﾓｰﾄﾞ（1:画面設定更新処理　2:ﾀﾞｳﾝﾛｰﾄﾞ設定更新処理)
	
	'■値取得	
	apstrLogName        = cfRequestToCStr("strLogName")
	apstrDateTime       = cfRequestToCStr("strDateTime")
	apstrId             = Split(cfRequestToCStr("strId"),",")
	apstrOrder          = Split(cfRequestToCStr("strOrder"),",")
	apstrKotei          = Split(cfRequestToCStr("strKotei"),",")
	apstrHyoji          = Split(cfRequestToCStr("strHyoji"),",")
	apstrFormat         = Split(cfRequestToCStr("strFormat"),",")
	apstrMode           = cfRequestToCStr("strMode")
	apintMode2          = cfRequestToCLng("intMode2", 0)

	'--------------------------------------------------
	' ユーザー操作履歴出力
	'--------------------------------------------------
	Select Case apintMode2
		Case 1
            Call csCollectOperationLog("表示項目設定更新")
		Case 2
            Call csCollectOperationLog("ダウンロード出力項目設定更新")
	End Select
		
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' 更新処理
	'--------------------------------------------------
	' 画面設定更新
	If apintMode2 = 1 Then
    	Call asUpdate()
    Else
    ' ﾀﾞｳﾝﾛｰﾄﾞ設定更新
        Call asUpdate2()
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apResult
    Case P_CON_RESULT_SUCCESS
        '検索成功
        Response.Write("success")
	Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        'エラー（リトライ可能）
		Response.Write("timeout")
	Case Else
		'エラー発生
		Response.Write("err")
	End Select
%>

<%	
Sub asUpdate()
'************************************************************************
'*  関数名      : Sub asUpdate()
'*  機能概要    : 画面表示設定更新処理（delete,insert)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xTempCnt 
    Dim xResultCode
    
    '▼▼トランザクションの開始▼▼
    objConn.begintrans
    
    '■DELETE
    Set xParameterList = New ParameterList
	xSql = " DELETE FROM "
	xSql = xSql & " [M_企業食材一覧表示項目設定]"
	xSql = xSql & " WHERE [M_企業食材一覧表示項目設定].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	xSql = xSql & "  AND  [M_企業食材一覧表示項目設定].[表示対象区分] IN (0,1)"
	
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "asUpdate_Delete(koumoku_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	        apResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
	        apResult = P_CON_RESULT_ERROR
        End If
	    objConn.RollbackTrans
	    Exit Sub
    End Select
	
    '●設定項目がある場合のみ実行
    If apstrMode <> "True" Then
        '■INSERT
	    For xIdx = 1 To UBound(apstrId)
	        Set xParameterList = New ParameterList
            xSql = ""
            xSql = "INSERT INTO [M_企業食材一覧表示項目設定] ( "
            xSql = xSql & "  企業CD "
            xSql = xSql & " ,項目ID "
            xSql = xSql & " ,表示順 "
            xSql = xSql & " ,表示固定区分 "
            xSql = xSql & " ,表示対象区分 "
            xSql = xSql & " ,ﾕｰｻﾞID "
            xSql = xSql & " ,更新日付) "
            
    	    xSql = xSql & " VALUES ("
            xSql = xSql & " ? "
                Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)  
            xSql = xSql & ",? "
                Call xParameterList.AddNumeric(apstrId(xIdx),3,0)       '項目ID…Numeric(3, 0)             
            xSql = xSql & ",? "  
                Call xParameterList.AddNumeric(apstrOrder(xIdx),3,0)    '表示順…Numeric(3, 0)
            xSql = xSql & ",? "
                Call xParameterList.AddNumeric(apstrKotei(xIdx),1,0)    '表示固定項目…Numeric(1, 0)
            xSql = xSql & ",1 "                                         '表示対象区分…1
            xSql = xSql & ",? "
                Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)    
            xSql = xSql & ",? )"
                Call xParameterList.AddVarchar(apstrDateTime,19)	    '更新日付…Varchar(19)
          
	        'SQL実行
            xResultCode = cfExecuteSql_CPT(xSql,xParameterList,xTempCnt,"asUpdate(koumoku_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
		            apResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
		            apResult = P_CON_RESULT_ERROR
                End If
	            Set xParameterList = Nothing  
		        objConn.RollbackTrans
		        Exit Sub
            End Select
	        Set xParameterList = Nothing  	
        Next
    End If
    
    apResult = P_CON_RESULT_SUCCESS
	objConn.committrans
	'▲▲コミット▲▲
	       	
End Sub
%>

<%	
Sub asUpdate2()
'************************************************************************
'*  関数名      : Sub asUpdate2()
'*  機能概要    : ﾀﾞｳﾝﾛｰﾄﾞ表示設定更新処理（delete,insert)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xTempCnt 
    Dim xResultCode
    
    '▼▼トランザクションの開始▼▼
    objConn.begintrans
    
    '■DELETE
    Set xParameterList = New ParameterList
	xSql = " DELETE FROM "
	xSql = xSql & " [M_企業食材一覧表示項目設定]"
	xSql = xSql & " WHERE [M_企業食材一覧表示項目設定].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	xSql = xSql & "  AND  [M_企業食材一覧表示項目設定].[表示対象区分] IN (0,2)"
	
	'SQL実行	
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "asUpdate_Delete2(koumoku_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	        apResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
	        apResult = P_CON_RESULT_ERROR
        End If
	    objConn.RollbackTrans
	    Exit Sub
    End Select
	
    '●設定項目がある場合のみ実行
    If apstrMode <> "True" Then
        '■INSERT
	    For xIdx = 0 To UBound(apstrId)
	        Set xParameterList = New ParameterList
            xSql = ""
            xSql = "INSERT INTO [M_企業食材一覧表示項目設定] ( "
            xSql = xSql & "  企業CD "
            xSql = xSql & " ,項目ID "
            xSql = xSql & " ,表示順 "
            xSql = xSql & " ,表示対象区分 "
            xSql = xSql & " ,出力ﾌｫｰﾏｯﾄ "
            xSql = xSql & " ,ﾕｰｻﾞID "
            xSql = xSql & " ,更新日付) "
            
    	    xSql = xSql & " VALUES ("
            xSql = xSql & " ? "
                Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)  
            xSql = xSql & ",? "
                Call xParameterList.AddNumeric(apstrId(xIdx),3,0)       '項目ID…Numeric(3, 0)             
            xSql = xSql & ",? "  
                Call xParameterList.AddNumeric(apstrOrder(xIdx),3,0)    '表示順…Numeric(3, 0)
            xSql = xSql & ",2"                                          '表示対象区分…2
            xSql = xSql & ",? "
                Call xParameterList.AddNumeric(apstrFormat(xIdx),1,0)   '出力ﾌｫｰﾏｯﾄ…Numeric(1, 0)
            xSql = xSql & ",? "
                Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)    
            xSql = xSql & ",? )"
                Call xParameterList.AddVarchar(apstrDateTime,19)	    '更新日付…Varchar(19)
          
	        'SQL実行
            xResultCode = cfExecuteSql_CPT(xSql,xParameterList,xTempCnt,"asUpdate2(koumoku_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
	                apResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
	                apResult = P_CON_RESULT_ERROR
                End If
	            objConn.RollbackTrans
	            Exit Sub
            End Select
	        Set xParameterList = Nothing  	
        Next
    End If
    
    apResult = P_CON_RESULT_SUCCESS
	objConn.committrans
	'▲▲コミット▲▲
	       	
End Sub
%>

