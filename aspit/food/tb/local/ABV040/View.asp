<%@ Language=VBScript %>
<% Option Explicit %>
<!-- View.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include_core.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名　: View.asp
'*  機能概要　　: タイムレコーダー：タイムレコーダーHTML
'*  備考　　　　: ※動作確認用HTML
'*  更新履歴　　: Rev 12.2.28  新規作成 by 神田
'*  　　　　　　: Rev 14.11.25 HTTP500エラー対応(include見直し) by 江崎
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<link rel="StyleSheet" type="text/css" href="<% = TB_CSS %>">
<style type="text/css">
.left {
	float: left;
}
</style>
<title>タイムレコーダー(ABV040)確認版</title>
</head>
<body>


<div class="divMain">
	<div>
		<table width="90%" height="50px">
		<tr>
			<td width="90%" height="50px" align="center" valign="middle">
				<span class="forMessage">未実装です。以下テスト用</span>
			</td>
		</tr>
		</table>
	</div>
	
	<div class="clearFix">


<div class="left" style="border: 5px solid red">
<form method="POST" action="localTimeRecorder.asp" name="">
	<input type="hidden" name="RequestXml" value="SelectShain" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="3232" maxlength="8" />
	<br />
	店舗CD
	<input type="text" name="TenpoCode" value="1111" maxlength="4"/>
	<br />
	本日日付
	<input type="text" name="Today" value="<%= Left(cfSetDateTime(),10) %>" maxlength="10"/>
	<br />
	従業員CD
	<input type="text" name="JugyouinCode" value="" maxlength="8"/>
	<br />
	前日判定フラグ
	<input type="text" name="ZenjitsuHanteiFlag" value="0" maxlength="1"/>
	<br />
	<input type="submit" value="SelectShain要求" name="">
</form>	
</div>

<div class="left" style="border: 5px solid red">
<form method="POST" action="localTimeRecorder.asp" name="">
	<input type="hidden" name="RequestXml" value="ShukkinList" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="3232" maxlength="8" />
	<br />
	店舗CD
	<input type="text" name="TenpoCode" value="1001" maxlength="4"/>
	<br />
	本日日付
	<input type="text" name="Today" value="<%= Left(cfSetDateTime(),10) %>" maxlength="10"/>
	<br />
	<input type="submit" value="ShukkinList要求" name="">
</form>	
</div>

<div class="left" style="border: 5px solid blue">
<form method="POST" action="localTimeRecorder.asp" name="">
	<input type="hidden" name="RequestXml" value="ShiftList" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="3232" maxlength="8" />
	<br />
	店舗CD
	<input type="text" name="TenpoCode" value="1001" maxlength="4"/>
	<br />
	本日日付
	<input type="text" name="Today" value="<%= Left(cfSetDateTime(),10) %>" maxlength="10"/>
	<br />
	<input type="submit" value="ShiftList要求" name="">
</form>	
</div>

<div class="left" style="border: 5px solid green">
<form method="POST" action="localTimeRecorder.asp" name="">
	<input type="hidden" name="RequestXml" value="SaveMShainPassWord" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="3232" maxlength="8" />
	<br />
	社員CD
	<input type="text" name="JugyouinCode" value="10000001" maxlength="8" />
	<br />
	パスワード
	<input type="text" name="PassWord" value="" maxlength="8"/>
	<br />
	ユーザID
	<input type="text" name="UserID" value="kanda" maxlength="5"/>
	<br />
	<input type="submit" value="SaveMShainPassWord要求" name="">
</form>	
</div>


	</div>

</div>

</body>
</html>
