<%@ Language=VBScript %><% Option Explicit %><%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<!--#INCLUDE FILE="../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　	: bottom_p.asp
'*  版数　　　　	: 001
'*  機能概要　　	: フッダー部表示
'*  備考　　　　　  : PocketFoods様専用メニュー画面
'*  更新履歴　　  　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<style type="text/css"><!--td,th {font-size:10pt; FONT-FAMILY:'HG創英角ﾎﾟｯﾌﾟ体,ＭＳ Ｐゴシック'}--></style>
</HEAD>
<%
Dim apHelpTelNo
	
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call asSearchTelNo

sub asSearchTelNo
'************************************************************************
'*  関数名		　	: asSearchTelNo
'*  版数　　　　	: 001
'*  機能概要　　	: ﾍﾙﾌﾟﾃﾞｨｽｸお問い合わせ番号検索
'*  備考　　　　　  : 
'*  更新履歴　　  　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
Dim xSql

	xSql = "select 問合せ番号 from M_ﾍﾙﾌﾟﾃﾞｽｸ情報"
	
	select case  cfGetSearchData(xSql,apHelpTelNo,true)
	case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "asSearchTelNo(bottom_p.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		call asErrHtml(99)
		exit sub	
	case SQL_DATA_NONE 'データ無し
		call asErrHtml(0)
		exit sub	
	case SQL_SUCCESS  '成功
	end select

%>

<BODY bgcolor=green>
<table border="0" cellpadding="0" cellspacing="0" width="100%" height="100%">
<tr width="100%" height="100%">
	<td width="20%" align="left" valign=middle nowrap>
		<strong><font color="white" style='FONT-FAMILY:ＭＳ Ｐゴシック;'>ASPITヘルプデスク<br>
							お問合せ番号：<%=apHelpTelNo%></font></strong>
	</td>
	<td width="60%" align="center" valign=middle nowrap>
			<font color="white" style="font-size:18pt" >ＰＯＣＫＥＴＳ　ＦＯＯＤＳ</font>&nbsp;&nbsp;
			<font color="white" style="font-size:16pt" >CO.LTD</font>
	</td>
	<td width="20%" align="center" valign="top"></td>
</tr>
</table>
</BODY>
</HTML>
<%
end sub
%>
<%
sub asErrHtml(xMsgCd)
'************************************************************************
'*  関数名　　: asErrHtml() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: xMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case xMsgCd
	case 0
		apstrMsg = "ヘルプデスク情報マスタにデータがありませんでした(管理者に問い合わせてください)"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
%>

<body bgcolor=PaleGoldenrod >
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red" style='FONT-FAMILY:ＭＳ Ｐゴシック;font-size:10pt''>
				<strong><%=apstrMsg%></strong>
			</font>
			</center>
		</td>
	</tr>
	</table>
</body>
	
</html>
<% 

End sub
%>