<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="ghf320common.asp"-->
<%
'************************************************************************
'*  ファイル名　	: kensaku_alret.asp
'*  版数　　　　	: 001
'*  機能概要　　	: 検索部表示(アラート検索用)
'*  備考　　　　	:
'*  更新履歴		: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ZAIKO_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>
<title>項目説明</title>
<body>
<table width="100%" border="1" bordercolor="<% = ZAIKO_TABLE_BORDERCOLOR %>" bordercolordark="<% = ZAIKO_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ZAIKO_TABLE_BORDERCOLORLIGHT %>">
	<%	if Request("hidKubun") = "0" then	%>
	<tr height="25px"><td align="left" bgcolor="<%=ZAIKO_TABLE_TITLE%>">
	<font color="white">&nbsp;&nbsp;<strong>■ 「％指定」 とは</strong></font></td></tr>
	<tr height="25px"><td align="left" bgcolor="<%=ZAIKO_TABLE_FIELD%>">
	マスタに設定された出荷可能期間または賞味期間に応じて、出荷可能期限または賞味期限の期限切れデータを％指定で抽出するときに使用します。<br>
	※条件選択で「出荷可能期限」を選択した場合、<br>
	&nbsp;&nbsp;&nbsp;賞味期限から出荷可能期間を考慮した日付で検索します。
<!--	例）<br>
	　《食材マスタ》
	　　食材Ａ　出荷可能期間：180日　賞味期間：365日
	　　食材Ｂ　出荷可能期間： 30日	 賞味期間： 60日
	　　食材Ｃ　出荷可能期間：  5日　賞味期間：  7日
	　《指定条件》
	　　指定日：
	指定日　　食材　出庫可能期限　賞味期限　抽出有無 -->
	</td></tr>
	<%	else	%>
	<tr height="25px"><td align="left" bgcolor="<%=ZAIKO_TABLE_TITLE%>">
	<font color="white">&nbsp;&nbsp;<strong>■ 「期間指定」 とは</strong></font></td></tr>
	<tr height="25px"><td align="left" bgcolor="<%=ZAIKO_TABLE_FIELD%>">
	指定された条件(出荷可能期限または賞味期限)の、指定期間内に出荷期限切れまたは賞味期限切れとなるデータを抽出するときに使用します。<br>
	※条件選択で「出荷可能期限」を選択した場合、<br>
	&nbsp;&nbsp;&nbsp;賞味期限から出荷可能期間を考慮した日付で検索します。
	</td></tr>
<%	end if	%>
</table>
</body>
</html>
