<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  版数            : 001
'*  機能概要        : 明細画面を表示
'*  備考            :
'*  更新履歴        : 2006/09/28 Ver 001 版数を001とする  by 山村
'*           　　	: 2009/06/19 Ver 002 JANコード出力に対応 by 鈴木
'*                  : 2010/04/19 Rev 10.4.19 SVF化対応 by 田坂
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = DATA_STYLESHEET %>">
<title>バーコード印刷</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
Response.Buffer = TRUE 

'ActiveReport用変数（必ずグローバル）
Dim rptServer
Dim fName
Dim bHeaderAdded

Dim aplngKigyoCd		'企業CD
Dim aplngTenpoCd		'店舗CD
Dim apstrSystemDate		'System日付(作成日時)
Dim apstrOutPutTbl		'出力対象Table
Dim apstrOutPutCd		'出力対象CD
Dim apstrOutPutNm		'出力対象NM
Dim apstrSearchTenpoNm1		'店舗CD
Dim apstrSearchTenpoNm2		'店舗CD
	
	'メイン
	Call asMain
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTempRequest
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'Request変数取得
	'システム日付
	apstrSystemDate = cfSetDatetime()
	'引継企業CD
	aplngKigyoCd = Session("WK_ComCD")
	
	aplngTenpoCd = Request("selTenpoList")
	if aplngTenpoCd="" then
		aplngTenpoCd=Session("Wk_BrcCd")
	end if
	
	xTempRequest = Split(Request("selTable"),",")
	
	apstrOutPutTbl = xTempRequest(0)
	apstrOutPutCd = xTempRequest(1)
	apstrOutPutNm = xTempRequest(2)
	apstrSearchTenpoNm1 = xTempRequest(3)
	apstrSearchTenpoNm2 = xTempRequest(4)

	'DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(200)
		Exit Sub
	End If
	
	' 操作監視履歴(開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False,apstrSystemDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆
	
	'ワーク作成
	If Not(afCreateWkData) Then
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False,apstrSystemDate)
		End If
		Call cfCloseDatabase
		Exit Sub
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆
	
	'DB接続解除
	Call cfCloseDatabase
	
	'レポート表示
	If Not(afOpenRpt) Then
		if PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(True,apstrSystemDate)
		End If
		Exit Sub
	End If

End Sub



Function afCreateWkData
'************************************************************************
'*  関数名      : Function afCreateWkData()
'*  版数        : 001
'*  機能概要    : レポート発行用のワーク作成
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2007/11/28 Ver 001 版数を001とする  by 山村
'*              : 2009/06/19 Ver 002 2重クリックエラー防止処理追加 by 鈴木
'*  　　　　    : 2010/04/19 Rev 10.4.19 SVF化対応 by 田坂
'************************************************************************
Dim xSql			    'SQL文
Dim xTempData		    '一時値
Dim xTempData2		    '一時値
Dim xKijunbi            '基準日
Dim xstrReqSelTenpoCSV  '店舗データCSV

On Error Resume Next
	
	afCreateWkData = False	
	
	xTempData2=0
	xTempData=0

    '店舗CSV取得
	If Not cfGetTenpoCSV(Session("wk_ComCD"), Session("LogonId"), 1, Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, False, Request("hidKjunbi"), False) Then
		Call csOutputLogTxt(err.number, "afCreateWkData(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
		Call asDisplayMsg(4)
		Exit Function
	End If
	
'************************* add-start Ver002 By 鈴木 JANコード出力に対応
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM SVW_ﾊﾞｰｺｰﾄﾞ印刷"
	xSql = xSql & " WHERE SESSIONID = '" & session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSystemDate & "'"
	objConn.EXECUTE xSql,xTempData
	If Err<>0 Then
		call csOutputLogTxt(err.number, "afCreateWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asDisplayMsg(4)
		Exit Function
	End If
'************************* add-start Ver002 By 鈴木 JANコード出力に対応

	xSql = "INSERT INTO SVW_ﾊﾞｰｺｰﾄﾞ印刷 ("
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",BarCode_CD"
	xSql = xSql & ",BarCode_NM)"
	xSql = xSql & " SELECT"
	xSql = xSql & " '" & session.SessionID & "'"
	xSql = xSql & ",'" & apstrSystemDate & "'"
	xSql = xSql & "," & apstrOutPutTbl & ".企業CD"
	xSql = xSql & "," & apstrOutPutTbl & "." & apstrSearchTenpoNm1
	xSql = xSql & ",M_店舗.店舗名称"
	xSql = xSql & "," & apstrOutPutTbl & "." & apstrOutPutCd
	xSql = xSql & "," & apstrOutPutTbl & "." & apstrOutPutNm
	xSql = xSql & " FROM " & apstrOutPutTbl
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql & " ON " & apstrOutPutTbl & ".企業CD=M_店舗.企業CD"
	xSql = xSql & " AND " & apstrOutPutTbl & "." & apstrSearchTenpoNm1 & "=M_店舗.店舗CD"
	xSql = xSql & " WHERE " & apstrOutPutTbl & ".企業CD=" & aplngKigyoCd
	if LEFT(aplngTenpoCd,8)<>"NOSELECT" then
		xSql = xSql &   " AND " & apstrOutPutTbl & "." & apstrSearchTenpoNm1 & " in (" & aplngTenpoCd & ")"
	Else
	    '閉店店舗対応
		xSql = xSql &   " AND " & apstrOutPutTbl & "." & apstrSearchTenpoNm1 & " in (" & xstrReqSelTenpoCSV & ")"
	end if
	if Trim(Request("txtCdFrom"))<>"" then
		xSql = xSql &   " AND " & apstrOutPutTbl & "." & apstrOutPutCd & " >= '" & Trim(Request("txtCdFrom")) & "'"
	end if
	if Trim(Request("txtCdTo"))<>"" then
		xSql = xSql &   " AND " & apstrOutPutTbl & "." & apstrOutPutCd & " <= '" & Trim(Request("txtCdTo")) & "'"
	end if
	if Trim(Request("txtNm"))<>"" then
		xSql = xSql &   " AND " & apstrOutPutTbl & "." & apstrOutPutNm & " Like '%" & Trim(Request("txtNm")) & "%'"
	end if
	
	objConn.EXECUTE xSql,xTempData
	If err<>0 Then
		call csOutputLogTxt(err.number, "afCreateWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asDisplayMsg(4)
		Exit Function
	End If
	
	if apstrSearchTenpoNm2<>"" AND LEFT(aplngTenpoCd,8)<>"NOSELECT" then
		xSql = "INSERT INTO SVW_ﾊﾞｰｺｰﾄﾞ印刷 ("
		xSql = xSql & " SESSIONID"
		xSql = xSql & ",作成日時"
		xSql = xSql & ",企業CD"
		xSql = xSql & ",店舗CD"
		xSql = xSql & ",店舗名称"
		xSql = xSql & ",BarCode_CD"
		xSql = xSql & ",BarCode_NM)"
		xSql = xSql & " SELECT"
		xSql = xSql & " '" & session.SessionID & "'"
		xSql = xSql & ",'" & apstrSystemDate & "'"
		xSql = xSql & "," & apstrOutPutTbl & ".企業CD"
		xSql = xSql & "," & apstrOutPutTbl & "." & apstrSearchTenpoNm2
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & "," & apstrOutPutTbl & "." & apstrOutPutCd
		xSql = xSql & "," & apstrOutPutTbl & "." & apstrOutPutNm
		xSql = xSql & " FROM " & apstrOutPutTbl
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & " ON " & apstrOutPutTbl & ".企業CD=M_店舗.企業CD"
		xSql = xSql & " AND " & apstrOutPutTbl & "." & apstrSearchTenpoNm2 & "=M_店舗.店舗CD"
		xSql = xSql & " LEFT JOIN (SELECT * FROM SVW_ﾊﾞｰｺｰﾄﾞ印刷 WHERE SESSIONID='" & session.SessionID & "' AND 作成日時 = '" & apstrSystemDate & "') SVW_ﾊﾞｰｺｰﾄﾞ印刷"
		xSql = xSql & " ON " & apstrOutPutTbl & ".企業CD=SVW_ﾊﾞｰｺｰﾄﾞ印刷.企業CD"
		xSql = xSql & " AND " & apstrOutPutTbl & "." & apstrSearchTenpoNm2 & "=SVW_ﾊﾞｰｺｰﾄﾞ印刷.店舗CD"
		xSql = xSql & " AND " & apstrOutPutTbl & "." & apstrOutPutCd & "=SVW_ﾊﾞｰｺｰﾄﾞ印刷.BarCode_CD"
		xSql = xSql & " WHERE " & apstrOutPutTbl & ".企業CD=" & aplngKigyoCd
		xSql = xSql & " AND " & apstrOutPutTbl & "." & apstrSearchTenpoNm2 & " in (" & aplngTenpoCd & ")"
		if Trim(Request("txtCdFrom"))<>"" then
			xSql = xSql &   " AND " & apstrOutPutTbl & "." & apstrOutPutCd & " >= '" & Trim(Request("txtCdFrom")) & "'"
		end if
		if Trim(Request("txtCdTo"))<>"" then
			xSql = xSql &   " AND " & apstrOutPutTbl & "." & apstrOutPutCd & " <= '" & Trim(Request("txtCdTo")) & "'"
		end if
		if Trim(Request("txtNm"))<>"" then
			xSql = xSql &   " AND " & apstrOutPutTbl & "." & apstrOutPutNm & " Like '%" & Trim(Request("txtNm")) & "%'"
		end if
		xSql = xSql & " AND SVW_ﾊﾞｰｺｰﾄﾞ印刷.企業CD IS NULL"
	    
		objConn.EXECUTE xSql,xTempData2
		If err<>0 Then
    		call csOutputLogTxt(err.number, "afCreateWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDisplayMsg(4)
			Exit Function
		End If
	end if

	If xTempData2+xTempData=0 Then
		Call asDisplayMsg(0)
		Exit Function
	End If
	
	afCreateWkData = True
	
End Function

Function afOpenRpt()
'************************************************************************
'*  関数名      : Function afOpenRpt()
'*  版数        : 001
'*  機能概要    : レポート表示
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/09/28 Ver 001 版数を001とする  by 山村
'*              : 2009/06/19 Ver 002 JANコード出力に対応 by 鈴木
'*              : 2010/04/19 Rev 10.4.19 SVF化対応 by 田坂
'************************************************************************
Dim xSql
Dim xobjSvf				'帳票エンジン

On Error Resume Next
	
	afOpenRpt = False
	
	xSql = ""
	xSql = xSql & "SELECT *"
'************************* add-start Ver002 By 鈴木 JANコード出力に対応
	xSql = xSql & "     , Right('0000' + Convert(Varchar,店舗CD), 4) AS BarCode_店舗CD"
	xSql = xSql & "     , CASE WHEN Len(BarCode_CD) = 8 AND IsNumeric(BarCode_CD) = 1"
	xSql = xSql & "            THEN 1"
	xSql = xSql & "            ELSE 0"
	xSql = xSql & "        END AS JAN8フラグ"
	xSql = xSql & "     , CASE WHEN Len(BarCode_CD) = 8 AND IsNumeric(BarCode_CD) = 1"
	xSql = xSql & "            THEN Left(BarCode_CD, 7)"
	xSql = xSql & "            ELSE '1234567'"
	xSql = xSql & "        END AS JAN8コード"
	xSql = xSql & "     , CASE WHEN Len(BarCode_CD) = 13 AND IsNumeric(BarCode_CD) = 1"
	xSql = xSql & "            THEN 1"
	xSql = xSql & "            ELSE 0"
	xSql = xSql & "        END AS JAN13フラグ"
	xSql = xSql & "     , CASE WHEN Len(BarCode_CD) = 13 AND IsNumeric(BarCode_CD) = 1"
	xSql = xSql & "            THEN Left(BarCode_CD,12)"
	xSql = xSql & "            ELSE '123456789012'"
	xSql = xSql & "        END AS JAN13コード"
'************************* add-end   Ver002 By 鈴木
	xSql = xSql & "  FROM SVW_ﾊﾞｰｺｰﾄﾞ印刷"
	xSql = xSql & " WHERE SESSIONID = '" & CStr(Session.SessionID) & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSystemDate & "'"
	xSql = xSql & " ORDER BY 企業CD,店舗CD,BarCode_CD"
	
	'帳票出力
	'★★★★ここから★★★★★
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	'レイアウトファイル名
	If CInt(Request("hidBarCodeKbn")) = 0 Then
		'CODE128
		xobjSvf.pLayoutFileName = "gwr160_1.xml"
	Else
		'JANコード
		xobjSvf.pLayoutFileName = "gwr160_2.xml"
	End If

	'データ抽出SQL
	xobjSvf.pSql = xSql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
%>
<script language="javascript">
<!--
	parent.fraCommand.asEnablePreviewButton();
//-->
</script>
<%
	
	If fName<>"" Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(True,apstrSystemDate)
		End If
		
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
		bHeaderAdded = True
		
	Else '失敗
		Call SendRunReportError()
	End If
	
	Set rptServer = Nothing
	
	Call CloseAndCleanup()
	'★★★★ここまで★★★★★
	
	afOpenRpt = True
	
End Function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/11/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	Select Case apintMsgCd
	Case 0
		apstrMsg = "検索データはありませんでした"
	Case 1,2,3,4,5
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	Case 200
		apstrMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
	End Select
	
%>
<body onload="parent.fraCommand.asEnablePreviewButton();">
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End Sub
%>

