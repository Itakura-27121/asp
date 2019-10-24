<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<title>単価時間設定(特殊)</title>
<body>
	<center>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" >
	<tr align="left">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">時間帯の設定</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			各時間帯の開始時間を設定してください<br>
			(例)２２：００～５：００　深夜時間帯(単価時間帯２)<br>
			　　単価１　５：００    単価２  ２２：００</td></tr>
	<tr align="left">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">深夜区分</font>
			<input type="checkbox"></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			対象の時間帯を深夜時間に設定します</td></tr>
	<tr align="left">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">労基ボタン</font>
			<input type="button" name="btnShinya" value="労基" style="height:20px;width:40px"></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			労働基準法に準じて時間帯,UP率を設定します<br>
			２２：００～５：００　深夜時間帯(深夜単価２５％ＵＰ)<br>
			残業単価(２５％ＵＰ)</td></tr>
	<tr align="left">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">複写ボタン</font>
			<input type="button" name="btnShinya" value="複写" style="height:20px;width:40px"></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			基本(平日)の設定を複写します</td></tr>
	<tr align="left">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">基本単価UP設定</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			設定した曜日(日付)の基本単価のＵＰ率(額)を設定します<br>
			(例)　基本単価　１，０００円　(日祝)UP額 １００円の場合<br>
			      日祝の基本単価 １，１００円<br>
			    ※単価時間帯２が２５％ＵＰの場合 単価時間帯２の単価＝１，３７５円</td></tr>
	<tr align="left">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">率</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			従業員マスタの基本単価に対するUP率(%)です<br>
			(例)　基本単価　１，０００円　UP率 ２５%     単価時間帯の単価 １，２５０円</td></tr>
	<tr align="left">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">額</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			従業員マスタの基本単価に対するUP金額です<br>
			(例)　基本単価　１，０００円　UP額 １００円     単価時間帯の単価 １，１００円</td></tr>
	<tr align="left">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">特定単価適用</font>
			<input type="checkbox" id=checkbox1 name=checkbox2></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			従業員毎に設定している単価1～4に対してもUP率、UP額を適用する設定<br>
			<font color="red">※従業員毎に適用するかどうかを設定することも可能(従業員マスタ)</font></td></tr>
	<tr align="left">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">各パターン設定</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			基本と同じ設定であれば、特殊設定は必要ありません<br>
			(例)　月～土は基本，日祝のみ特殊の場合　基本と日祝のみ設定してください</td></tr>
	<tr align="left">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap><font color="white">勤怠応援区分</font>
			<input type="checkbox" id=checkbox1 name=checkbox2></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			※複数店舗に応援に行った場合の応援データの自動生成<br>
			最新応援ﾃﾞｰﾀ優先：最新の勤怠ﾃﾞｰﾀを元に作成<br>
			全休憩：移動時間は休憩時間とします<br>
			前店応援：移動時間は移動前の店舗の応援時間に含みます<br>
			後店応援：移動時間は移動後の店舗の応援時間に含みます</td></tr>
	</table><br>
 		<input type=button name="btnClose" onclick="window.close();" value="閉じる">
	</center>
	
</BODY>
</HTML>

