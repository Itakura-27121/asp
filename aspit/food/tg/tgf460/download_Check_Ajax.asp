<%@ Language=VBScript %>
<% Option Explicit %>
<!-- report_ExcludeSetting_Ajax.asp -->
<%
Response.Charset = "Shift_JIS"
SESSION("PROCID") = Request("strSessionProcID")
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
<!--#INCLUDE FILE="../tgf460/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tgf460/const.asp"-->
<%
'************************************************************************
'*  ファイル名		: download_Check_Ajax.asp
'*  機能概要		: ダウンロードの処理状況を読み込む
'*  備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
Dim xStatus
Dim xPath
Dim xFileName
Dim xOverWriteSearchConfig	
Dim xPatternCd
	'パラメータ取得
	apstrSessionId			= Trim(CStr(Request("strSessionID")))
	apstrCreateDate			= Trim(CStr(Request("strCreateDate")))
	xOverWriteSearchConfig	= Cint(Request("intOverWriteConfig"))
	xPatternCd				= Cint(Request("intPatternCd"))
	
	'処理率情報取得
	xStr = ""
	xStr = xStr & "SELECT"
	xStr = xStr & " 処理率"
	xStr = xStr & ",ﾌｧｲﾙ名"
	xStr = xStr & ",保存先ﾊﾟｽ"
	xStr = xStr & " FROM WT_処理状況2"
	xStr = xStr & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xStr = xStr & " AND 作成日時 = '" & apstrCreateDate & "'"
	
	Select Case cfMkArraySearchData(xStr, xTempCnt, xTempTbl, True)
	Case SQL_NG
		xStatus = 999
	Case SQL_DATA_NONE
		xStatus = 999
	Case Else
		'SQL_SUCCESS
		xStatus = CInt(xTempTbl(0, 0))
		If xStatus = 100 Then
			xFileName = Trim(CStr(xTempTbl(1, 0)))
			xPath = Trim(CStr(xTempTbl(2, 0)))
			If Right(xPath,1) = "\" Then
				xPath = Left(xPath,InstrRev(xPath, "\") - 1)
			End If
			
			xPath = Mid(xPath, InstrRev(xPath, "\") + 1)
		End If
	End Select

	'検索条件更新処理
	If xOverWriteSearchConfig = 1 Then
		If Not (cfConnectDatabase) Then
			
		End If	
		objConn.BeginTrans

		'検索条件削除
		If Not(afDeletePatternSearchData) Then
			objConn.RollbackTrans
		End If
		
		'検索条件登録
		If Not(afInsertPatternSearchData(xPatternCd)) Then
			objConn.RollbackTrans
		End If

		objConn.CommitTrans
		'DB接続解除
		Call cfCloseDatabase		
	End If
		
	'HTML作成
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="download_Check_Status" value="<% = xTempTbl(0, 0) %>">
<% If xStatus = 100 Then %>
<a href="/tempcab/<% = xPath %>/<% = xFileName %>">
<%= Trim(CStr(xTempTbl(1, 0)))%>
</a>
<% End If %>

<%
Function afDeletePatternSearchData()
'************************************************************************
'*	関数名			: Function afDeletePatternInfoData
'*	機能概要		: M_在庫DLﾊﾟﾀｰﾝ_検索条件_*の削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
    Dim xParameterList
    Dim xRcdCount
    Dim xIdx
    	
	afDeletePatternSearchData = False


    Set xParameterList = New ParameterList
    xStr = " DELETE FROM M_在庫DL_検索条件					WHERE ﾊﾟﾀｰﾝCD = ?"
    xStr = xStr & " DELETE FROM M_在庫DL_検索条件_選択メニューグループ  WHERE ﾊﾟﾀｰﾝCD = ?"
    xStr = xStr & " DELETE FROM M_在庫DL_検索条件_選択メニュー部門      WHERE ﾊﾟﾀｰﾝCD = ?"
    xStr = xStr & " DELETE FROM M_在庫DL_検索条件_選択メニュー分類      WHERE ﾊﾟﾀｰﾝCD = ?"
    xStr = xStr & " DELETE FROM M_在庫DL_検索条件_選択科目   WHERE ﾊﾟﾀｰﾝCD = ?" 
    xStr = xStr & " DELETE FROM M_在庫DL_検索条件_選択業態   WHERE ﾊﾟﾀｰﾝCD = ?"
    xStr = xStr & " DELETE FROM M_在庫DL_検索条件_選択大分類 WHERE ﾊﾟﾀｰﾝCD = ?"
    xStr = xStr & " DELETE FROM M_在庫DL_検索条件_選択地区   WHERE ﾊﾟﾀｰﾝCD = ?"
    xStr = xStr & " DELETE FROM M_在庫DL_検索条件_選択中分類 WHERE ﾊﾟﾀｰﾝCD = ?"
    xStr = xStr & " DELETE FROM M_在庫DL_検索条件_選択店舗   WHERE ﾊﾟﾀｰﾝCD = ?"
    xStr = xStr & " DELETE FROM M_在庫DL_検索条件_選択部門   WHERE ﾊﾟﾀｰﾝCD = ?"
    xStr = xStr & " DELETE FROM M_在庫DL_検索条件_入力コード WHERE ﾊﾟﾀｰﾝCD = ?"
    For xIdx = 0 To 11   
	    Call xParameterList.AddNumeric(xPatternCd,5,0)       'パターンCD
	Next              
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternSearchData(download_Check_Ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing  

	afDeletePatternSearchData = True
	
End Function
 %>
