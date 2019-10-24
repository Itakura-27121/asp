<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf170/const.asp"-->
<!--#INCLUDE FILE="../tsf170/default_vbs.asp"-->
<!--#INCLUDE FILE="../tsf170/meisai_vbs.asp"-->

<%
'************************************************************************
'*  ファイル名  : koumokuSelect_regist_ajax.asp
'*  機能概要    : 出力項目登録(ajax処理)
'*  備考        : 
'*  更新履歴    : Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'************************************************************************
	'■変数宣言
	Dim apintKoumokuSelectCnt		'全出力項目リスト件数
	Dim objBASP
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	apstrSessionId			= Session.SessionID
	apstrCreateDate			= cfRequestToCStrWithBASP("hidDate",objBASP)
	apstrServerName			= cfGetServerName()
	apstrLogName			= cfRequestToCStr("strLogName")
	apintPatternCd			= cfRequestToCLng("selDownLoadPattern",0)
	apintKoumokuSelectCnt	= cfRequestToCLng("hidKoumokuSelectCnt",0)
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.Status = "error"
		Response.End
	End If
		
	'--------------------------------------------------
	' 出力項目取得処理
	'--------------------------------------------------
	If Not afInsertDownloadShosaiWork() Then
		Response.Status = "error"
		Response.End
	End If
	
Function afInsertDownloadShosaiWork()
'************************************************************************
'*  関数名      : Function afInsertDownloadShosaiWork
'*  機能概要    : 選択出力項目、集計対象更新処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	Dim xIsFirst
	Dim xRcdCount
	afInsertDownloadShosaiWork = False
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Exit Function
	End If

	Set xParameterList = New ParameterList

	'WS_仕入実績DLﾊﾟﾀｰﾝ詳細に登録
	xIsFirst = True

	For xIdx = 0 To apintKoumokuSelectCnt
		If Request("chkOutputTarget_" & xIdx) = "1" Then
			xSql = ""
			xSql = xSql & " INSERT INTO WS_仕入実績DLﾊﾟﾀｰﾝ詳細 ("
			xSql = xSql & " [SESSIONID]"
			xSql = xSql & ",[作成日時]"
			xSql = xSql & ",[サーバー名]"
			xSql = xSql & ",[項目CD]"
			xSql = xSql & ",[ﾍｯﾀﾞ項目名]"
			xSql = xSql & ",[対象View項目名]"
			xSql = xSql & ",[項目型]"
			xSql = xSql & ",[ｼｽﾃﾑ項目型]"
			xSql = xSql & ",[固定出力区分]"
			xSql = xSql & ",[固定出力内容]"
			xSql = xSql & ",[出力桁数]"
			xSql = xSql & ",[出力小数点桁数]"
			xSql = xSql & ",[出力ﾌｫｰﾏｯﾄ]"
			xSql = xSql & ",[ﾌｫｰﾏｯﾄ形式区分]"
			xSql = xSql & ",[変換区分]"
			xSql = xSql & ",[集計対象]"
			xSql = xSql & ",[端数処理表示ﾌﾗｸﾞ]"
			xSql = xSql & ",[端数処理桁数]"
			xSql = xSql & ",[端数処理区分]"
			xSql = xSql & ",[本部単価項目ﾌﾗｸﾞ]"
			xSql = xSql & ",[自社管理項目ﾌﾗｸﾞ]"
			xSql = xSql & ",[納品先項目ﾌﾗｸﾞ]"	
			xSql = xSql & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分])"
			xSql = xSql & " SELECT "
			xSql = xSql & " ?"
			Call xParameterList.AddVarchar(apstrSessionId,20)			'SESSIONID
			xSql = xSql & ",?"
			Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時	
			xSql = xSql & ",?"
			Call xParameterList.AddVarchar(apstrServerName,20)			'サーバー名	
			xSql = xSql & ",[項目CD]"
			xSql = xSql & ",[ﾍｯﾀﾞ項目名]"
			xSql = xSql & ",[対象View項目名]"
			xSql = xSql & ",[M_仕入実績DLﾊﾟﾀｰﾝ詳細].[項目型]"
			xSql = xSql & ",[M_仕入実績DLﾊﾟﾀｰﾝ詳細].[項目型]"
			xSql = xSql & ",[固定出力区分]"
			xSql = xSql & ",[固定出力内容]"
			xSql = xSql & ",[出力桁数]"
			xSql = xSql & ",[出力小数点桁数]"
			xSql = xSql & ",[出力ﾌｫｰﾏｯﾄ]"
			xSql = xSql & ",ISNULL(CONVERT(int,[M_DL項目設定].[項目型]),99)"
			xSql = xSql & ",[変換区分]"
			If Request("chkSummaryTarget_" & xIdx) = "1" Then
				xSql = xSql & ",CASE WHEN [ﾍｯﾀﾞﾃﾞｰﾀ区分] <> 0 THEN [集計対象ﾌﾗｸﾞ] ELSE 1 END"
			Else
				xSql = xSql & ",CASE WHEN [ﾍｯﾀﾞﾃﾞｰﾀ区分] <> 0 THEN [集計対象ﾌﾗｸﾞ] ELSE 0 END"
			End If
			xSql = xSql & ",[端数処理表示ﾌﾗｸﾞ]"
			xSql = xSql & ",[端数処理桁数]"
			xSql = xSql & ",[端数処理区分]"
			xSql = xSql & ",[本部単価項目ﾌﾗｸﾞ]"
			xSql = xSql & ",[自社管理項目ﾌﾗｸﾞ]"
			xSql = xSql & ",[納品先項目ﾌﾗｸﾞ]"	
			xSql = xSql & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
			xSql = xSql & " FROM"
			xSql = xSql & " [M_仕入実績DLﾊﾟﾀｰﾝ詳細]"
			xSql = xSql & " LEFT JOIN [M_仕入実績DLﾊﾟﾀｰﾝ]"
			xSql = xSql & " ON [M_仕入実績DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = [M_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD]"
			xSql = xSql & " LEFT JOIN [M_DL項目設定]"
			xSql = xSql & " ON [M_DL項目設定].[ﾃｰﾌﾞﾙ名] = [M_仕入実績DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]"
			xSql = xSql & " AND [M_DL項目設定].[項目名] = [M_仕入実績DLﾊﾟﾀｰﾝ詳細].[対象View項目名]"
			xSql = xSql & " WHERE [M_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD] = ?"
			Call xParameterList.AddNumeric(apintPatternCd,5,0)			'パターンCD
			xSql = xSql & " AND ([項目CD] = ?"
			Call xParameterList.AddNumeric(Request("hidKoumokuCd_" & xIdx),4,0) '項目CD
			'初回はﾍｯﾀﾞﾃﾞｰﾀ区分が明細でないレコードもInsertする
			If xIsFirst Then
				xSql = xSql & " OR [ﾍｯﾀﾞﾃﾞｰﾀ区分] <> 0)"
				xIsFirst = False
			Else
				xSql = xSql & ")"
			End If

			'INSERT実行
			If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertDownloadShosaiWork(koumokuSelect_regist_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = MSG_ERR001	    
				Set xParameterList = Nothing
				Exit Function
			End If
			xParameterList.Clear()
		End If
	Next 

	xSql = "UPDATE [WS_仕入実績DLﾊﾟﾀｰﾝ詳細] SET"
	xSql = xSql & " [項目CD] = TMP.項目順"
	xSql = xSql & ",[wk項目順] = TMP.項目順"
	xSql = xSql & " FROM"
	xSql = xSql & " ("
	xSql = xSql & "SELECT"
	xSql = xSql & " RANK() OVER (ORDER BY [項目CD]) 項目順"
	xSql = xSql & ",[SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[項目CD]"
	xSql = xSql & ",[wk項目順]"
	xSql = xSql & ",[サーバー名]"
	xSql = xSql & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
	xSql = xSql & " FROM [WS_仕入実績DLﾊﾟﾀｰﾝ詳細]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [サーバー名] = ?"
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[SESSIONID] = TMP.[SESSIONID]"
	xSql = xSql & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[作成日時] = TMP.[作成日時]"
	xSql = xSql & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[項目CD] = TMP.[項目CD]"
	xSql = xSql & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[wk項目順] = TMP.[wk項目順]"
	xSql = xSql & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[サーバー名] = TMP.[サーバー名]"
	xSql = xSql & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞﾃﾞｰﾀ区分] = TMP.[ﾍｯﾀﾞﾃﾞｰﾀ区分] "
	
	Call xParameterList.AddVarchar(apstrSessionId,20)				'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)				'作成日時	
	Call xParameterList.AddVarchar(apstrServername,20)			'サーバー名		

	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWorkPatternDetailList(koumokuSelect_regist_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If
    Set xParameterList = Nothing  

'	
	afInsertDownloadShosaiWork = True
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
End Function

%>

