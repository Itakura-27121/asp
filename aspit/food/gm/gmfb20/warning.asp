<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : warning.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/10/14 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>データ削除　注意事項</title>
</head>

<BODY bottomMargin=5px topMargin=5px rightMargin=5px leftMargin=5px>
	<table width="100%" height="80%" border="1">
	<tr height="100%">
		<td width="100%" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font color="black">このプログラムは誤って登録した食材、登録はしたが全く実績がない食材等を削除するためのプログラムです。</font><br><br>
			<!--<b>≪削除可能条件≫<br>
			&nbsp;・食材(企業)－食材(業者)が1対1であること<br>
			&nbsp;・取扱終了日を過ぎていること<br>
			&nbsp;・実績データがないこと</b><br>-->
			<font color="red"><b>≪注意事項≫<br>
			&nbsp;・実績のある食材に関しては削除できません。<br>
			&nbsp;・仕入先様の食材マスタも削除いたしますので、仕入先様の承認を得た上で行ってください。<br>
			&nbsp;・企業食材単位で削除いたしますので、同一企業食材に複数の食材を関連付けている場合は注意してください。<br>
			&nbsp;・削除したデータは復元できませんので、使用の際には十分に注意して頂きますようお願い致します。</b></font><br><br>
		</td></tr>
	</table>
<center>
	<input type="button" value="閉じる" onclick="parent.window.close();">
</center>	
</BODY>
</HTML>
