<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面表示
'*  備考　　　　　:
'*  更新履歴　	  : 2009/11/4 Rev 9.11.4 新規作成  by Seike
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">

<%
	'■メイン■
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	'HTML作成
	call asEditHTML

end sub
%>

<%
Sub asEditHTML
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/4 Rev 9.11.4 新規作成  by Seike
'************************************************************************
Dim xIdx
%>
<center>
	<body>
		<form action="meisai.asp?hidShokaiflg=0" method="post" name="frmSearch" target="fraMeisai">
			<table height="30px" >
				<tr>
					<td>
						&nbsp;
					</td>
				</tr>
			</table>
			<table class="tblTitle">
				<tr>
					<td nowrap class="tdHead font01" width="100px" align="center">
						条件
					</td>
					<td nowrap class="tdData">
						&nbsp;
						<input type="radio" name="radioKensaku" value="0" checked>必須項目設定
						<%'■企業本部にのみ表示■%>
						<%if Session("WK_ComType") = 3 then%>
						&nbsp;
						<input type="radio" name="radioKensaku" value="1">公開制御設定
						<%end if%>
						&nbsp;
						<input type="radio" name="radioKensaku" value="2">DLパターン設定
						&nbsp;
					</td>
				</tr>
			</table>
		</form>
	</body>
</center>
</html>
<%
end sub
%>