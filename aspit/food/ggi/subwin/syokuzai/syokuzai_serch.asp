<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: syokuzai_serch.asp
'*  機能概要　　　: ﾌﾚｰﾑ分割
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/13 Rev 1.0.0 版数を001とする
'*  　　　　　　　: 2005/04/28 Rev 5.4.28 配送センター対応  by toho大森
'*                : 2010/06/01 Rev 10.6.1 単価設定機能追加対応 by宮本
'*                : Rev 13.7.23 初版登録(検索条件追加対応) by森川
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<!-- Revision 13.7.23 -->

<%
	'メイン
	Call asMain

Sub asMain()
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xblnKeihiKeijyo
	Dim xFraHeadHeight
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'経費科目在庫計上区分を取得
	xSql = ""
	xSql = xSql & "SELECT 経費科目在庫計上区分"
	xSql = xSql & "  FROM M_在庫コントロール "
	xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")
	xSql = xSql & "   AND 経費科目在庫計上区分 = 1"
	xblnKeihiKeijyo = (cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True) = SQL_SUCCESS)
	
	'ヘッダフレームの高さ設定
	Select Case SESSION("PROCID")
		Case "GGF060"
			xFraHeadHeight = 155
		Case Else
			xFraHeadHeight = 205
	End Select
	If xblnKeihiKeijyo = False Then
		xFraHeadHeight = xFraHeadHeight + 25
	End If
	
	'HTML文作成
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>食材検索</title>
<!-- Revision 5.8.26 -->
</head>
<frameset frameborder="YES" border="0" rows="<%=xFraHeadHeight%>,*,70"> 
	<frame name="fraHed" scrolling="auto" src="hed.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%>&amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>&amp;cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>&amp;cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>">
	<frame name="fraBody"  src="body.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%> &amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%> &amp;cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%> &amp;cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%> &amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%>   &amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>   &amp;cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>   &amp;cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%>   &amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>">
</frameset>
</html>
<%
End Sub

%>