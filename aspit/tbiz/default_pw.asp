<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'*  更新履歴　    : 2009/05/11 Rev 9.5.11 ｾﾐﾅｰ案内追加  by 大庭
'*  更新履歴　	  : 2009/10/23 Rev 9.10.23	コメント追加	by Seike
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="description" content="トーホービジネスサービスは、外部精度管理に基づいた「残留農薬検査」「微生物検査」を始め、食品表示に関するコンプライアンス監査、工場及びバックヤード・厨房の衛生点検まで『食の安全・安心』を幅広くお手伝い致します。" />
<meta name="keywords" content="株式会社トーホー,株式会社トーホービジネスサービス,生産性向上,品質管理,品質保証,トーホー,コンプライアンス監査,食の安全,食の安心,衛生検査,細菌検査,残留農薬" />
<meta name="author" content="株式会社トーホービジネスサービス" />
<meta name="copyright" content="copyright (c) 2008 株式会社トーホービジネスサービス" />
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<title>株式会社トーホービジネスサービス：品質管理代行サービス</title>
</head>
<!-- Revisoin 9.10.23 -->
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

	<frameset rows="130,*,20" BORDER="0" frameborder="0"  framespacing="0" rows="*">
  		<frame name="fraTop" src="top.asp?hidID=<%=request("id")%>&hidRef=<%=request.ServerVariables("HTTP_REFERER")%>" scrolling="no" marginheight="0px" marginwidth="5px" noresize>
		<frameset cols="200,*" BORDER="0" frameborder="0">
			<frame name="fraMenu" src="menu.asp?hidID=<%=request("id")%>" target="main" marginheight="5px" marginwidth="5px" scrolling="auto" noresize>
  			<frame name="fraContent" src="service/pw_change.asp?hidOpenFlg=1" marginheight="5px" marginwidth="5px" noresize>
  		</frameset>
  		<frame name="fraBottom" src="bottom.asp" scrolling="no" marginheight="0px" marginwidth="5px" noresize>
	</frameset>
</html>
