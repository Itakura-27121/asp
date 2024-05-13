<%@ Language=VBScript %>
<% Option Explicit %>
<!-- download_save_Ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../tsf230/common_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名	: download_save_Ajax.asp
'*  版数		: 001
'*  機能概要	: ダウンロード検索条件を上書き保存する
'*  備考		:
'*				: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*				: Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 阿部
'************************************************************************
	Dim xTempCnt
	Dim xTempTbl()
	Dim xStatus
	Dim xPath
	Dim xFileName
	Dim xPatternCd
	Dim xParameterList
	Dim xSessionId	
	Dim xCreateDate
	Dim xLogonKigyoCd
	Dim xLogonUserId
	Dim xintResultCode
	'パラメータ取得
	xSessionId			= Session.SessionID
	xCreateDate			= Trim(CStr(Request("strCreateDate")))
	xPatternCd			= Cint(Request("intPatternCd"))
	xLogonKigyoCd		= Session("wk_ComCd")
	xLogonUserId		= Session("LogonID")
	xintResultCode		= G_CON_RESULT_CODE_SUCCESSFUL
	'DB接続
	If Not (cfConnectDatabase) Then
		xStatus = 999
		'HTML作成
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"			
	End If		

	'検索条件更新処理開始

	objConn.BeginTrans

	'検索条件削除
	If Not(afDeletePatternSearchData) Then
		xintResultCode = G_CON_RESULT_CODE_NG
		objConn.RollbackTrans
	Else
		'検索条件登録
		If Not(afInsertPatternSearchData(xPatternCd)) Then
			xintResultCode = G_CON_RESULT_CODE_NG
			objConn.RollbackTrans
		Else
			objConn.CommitTrans	
		End If
	End If
		



	'検索条件更新処理終了

	'DB接続解除
	Call cfCloseDatabase	
	
	'HTML作成
	Response.Clear()
    Call asCreateJSON()

%>


<%
Function afDeletePatternSearchData()
'************************************************************************
'*	関数名			: Function afDeletePatternInfoData
'*	機能概要		: M_会計連携DLﾊﾟﾀｰﾝ抽出条件の削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
    Dim xParameterList
    Dim xRcdCount
    Dim xIdx
    	
	afDeletePatternSearchData = False


    Set xParameterList = New ParameterList
    xStr = " DELETE FROM M_会計連携DLﾊﾟﾀｰﾝ抽出条件 WHERE ﾊﾟﾀｰﾝCD = ? AND 企業CD = ?"
    Call xParameterList.AddNumeric(xPatternCd,5,0)       'パターンCD
	Call xParameterList.AddNumeric(xLogonKigyoCd,8,0)       '企業CD
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternSearchData(download_save_Ajax.asp)", Session("PROCID"), apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    
    xStr = " DELETE FROM M_会計連携DLﾊﾟﾀｰﾝ対象仕入先 WHERE ﾊﾟﾀｰﾝCD = ? AND 企業CD = ?"
 
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternSearchData(download_save_Ajax.asp)", Session("PROCID"), apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    
    xStr = " DELETE FROM M_会計連携DLﾊﾟﾀｰﾝ対象FC企業 WHERE ﾊﾟﾀｰﾝCD = ? AND 企業CD = ?"
   
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternSearchData(download_save_Ajax.asp)", Session("PROCID"), apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    
    xStr = " DELETE FROM M_会計連携DLﾊﾟﾀｰﾝ対象店舗 WHERE ﾊﾟﾀｰﾝCD = ? AND 企業CD = ?"
     
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternSearchData(download_save_Ajax.asp)", Session("PROCID"), apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    
    Set xParameterList = Nothing  

	afDeletePatternSearchData = True
	
End Function

Function afInsertPatternSearchData(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternSearchData
'*	機能概要		: パターン検索条件設定のマスタ登録
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*					: Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 阿部
'************************************************************************
	Dim xUpdateDate
	Dim xParameterList
	Dim xRcdCount
	
	afInsertPatternSearchData = False
	
	xUpdateDate = cfSetDatetime()
	
	'M_会計連携DLﾊﾟﾀｰﾝ抽出条件
	Set xParameterList = New ParameterList
	xStr =  " INSERT INTO M_会計連携DLﾊﾟﾀｰﾝ抽出条件 ("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[経費区分]"
	xStr = xStr & ",[対象仕入先選択区分]"
	xStr = xStr & ",[対象FC企業選択区分]"
	xStr = xStr & ",[対象店舗選択区分]"
    xStr = xStr & ",[事業者区分]"
    xStr = xStr & ",[事業者登録番号有]"
    xStr = xStr & ",[事業者登録番号無]"
    xStr = xStr & ",[請求書システム承認済データ抽出]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",?"
	xStr = xStr & ",[経費区分]"
	xStr = xStr & ",[対象仕入先選択区分]"
	xStr = xStr & ",[対象FC企業選択区分]"
	xStr = xStr & ",[対象店舗選択区分]"
    xStr = xStr & ",[事業者区分]"
    xStr = xStr & ",[事業者登録番号有]"
    xStr = xStr & ",[事業者登録番号無]"
    xStr = xStr & ",[請求書システム承認済データ抽出]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_会計連携DL抽出条件 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddNumeric(xLogonKigyoCd,8,0)			'企業CD
	Call xParameterList.AddVarchar(xLogonUserId,8)				'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(xUpdateDate,19)				'更新日付
	Call xParameterList.AddVarchar(xSessionId,20)				'SESSIONID
	Call xParameterList.AddVarchar(xCreateDate,19)				'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(download_save_Ajax.asp)", Session("PROCID"), apblnDegugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    xParameterList.Clear
	
	'M_会計連携DLﾊﾟﾀｰﾝ対象仕入先
	xStr = " INSERT INTO M_会計連携DLﾊﾟﾀｰﾝ対象仕入先("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[選択仕入先CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",?"
	xStr = xStr & ",[選択仕入先CD]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_会計連携DL対象仕入先 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddNumeric(xLogonKigyoCd,8,0)			'企業CD
	Call xParameterList.AddVarchar(xLogonUserId,8)				'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(xUpdateDate,19)				'更新日付
	Call xParameterList.AddVarchar(xSessionId,20)				'SESSIONID
	Call xParameterList.AddVarchar(xCreateDate,19)				'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(download_save_Ajax.asp)", Session("PROCID"), apblnDegugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    xParameterList.Clear
	
	'M_会計連携DLﾊﾟﾀｰﾝ対象FC企業
	xStr = " INSERT INTO M_会計連携DLﾊﾟﾀｰﾝ対象FC企業("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",?"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_会計連携DL対象FC企業 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddNumeric(xLogonKigyoCd,8,0)			'企業CD
	Call xParameterList.AddVarchar(xLogonUserId,8)				'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(xUpdateDate,19)				'更新日付
	Call xParameterList.AddVarchar(xSessionId,20)				'SESSIONID
	Call xParameterList.AddVarchar(xCreateDate,19)				'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(download_save_Ajax.asp)", Session("PROCID"), apblnDegugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    xParameterList.Clear
	
	'M_会計連携DLﾊﾟﾀｰﾝ対象店舗
	xStr = " INSERT INTO M_会計連携DLﾊﾟﾀｰﾝ対象店舗("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",?"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_会計連携DL対象店舗 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddNumeric(xLogonKigyoCd,8,0)			'企業CD
	Call xParameterList.AddVarchar(xLogonUserId,8)				'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(xUpdateDate,19)				'更新日付
	Call xParameterList.AddVarchar(xSessionId,20)				'SESSIONID
	Call xParameterList.AddVarchar(xCreateDate,19)				'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(download_save_Ajax.asp)", Session("PROCID"), apblnDegugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    xParameterList.Clear
	

    Set xParameterList = Nothing  
  
	afInsertPatternSearchData = True		
	
	
End Function

Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : DLパターンの検索条件を出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.6.18 新規作成 by 末永
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"			: <%= xintResultCode %>

}
<%
End Sub
%>
