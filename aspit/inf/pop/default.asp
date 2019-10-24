<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../portal/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../food/common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : ASPITからのお知らせ
'*  備考            :
'*  更新履歴        : 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
'*  更新履歴        : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'************************************************************************
%>
<!-- Revision 11.1.26 -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>投稿先選択</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "inf"
	'メイン
	Call asMain
	
Sub asMain()
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub

Dim xSize
select case CStr(Request("hidToukoutaishou"))
case "2" '利用者選択
	xSize = "100px"
case "3" '企業選択
'	xSize = "115px"
	
	xSize = "125px"
	
case "4" 'ﾒﾆｭｰ選択
'	xSize = "110px"

	xSize = "120px"

case "5" 'ﾕｰｻﾞ選択
	xSize = "130px"
end select
%>

<frameset rows="<%=xSize%>,*" frameborder="0" border="0" framespacing="1"> 
	<frame name="fraKensaku" src="kensaku.asp?hidSessionId=<%=Request("hidSessionId")%>&hidCreateDate=<%=Request("hidCreateDate")%>&hidToukoutaishou=<%=Request("hidToukoutaishou")%>&hidProc=<%=Request("hidProc")%>"
	scrolling="no" noresize>
	<frame name="fraMeisai" src="../null.asp" scrolling="no">
</frameset>
<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>
</noframes>
</html>

<%
end sub
%>
