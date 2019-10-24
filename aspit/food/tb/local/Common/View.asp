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
'*  機能概要　　: ローカル(共通)：ローカルHTML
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
<title>ローカル(共通)確認版</title>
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
<div class="left" style="border: 5px solid blue">
<form method="POST" action="localCommon.asp" name="form1">
	<input type="hidden" name="RequestXml" value="AspitConfig" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="44600000" maxlength="8" />
	<br />
	店舗CD
	<input type="text" name="TenpoCode" value="2222" maxlength="4"/>
	<br />
	識別ID
	<input type="text" name="AuthenticationId" value="" maxlength="128" />
	<br />
	<input type="submit" value="自動ログイン要求" name="submit1">
</form>	
</div>

<div class="left" style="border: 5px solid red">
<form method="POST" action="localCommon.asp" name="form2">
	<input type="hidden" name="RequestXml" value="AspitConfig" />
	<input type="hidden" name="RequestCode" value="1" />
	企業CD
	<input type="text" name="KigyoCode" value="44600000" maxlength="8" />
	<br />
	ユーザID
	<input type="text" name="UserId" value="44602222" maxlength="8" />
	<br />
	パスワード
	<input type="text" name="Password" value="99999999" maxlength="8" />
	<br />
	<input type="submit" value="ユーザログオン要求" name="submit2">
</form>	
</div>

<div class="left" style="border: 5px solid blue">
<form method="POST" action="localCommon.asp" name="form3">
	<input type="hidden" name="RequestXml" value="MKigyo" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="44600000" maxlength="8" />
	<br />
	<input type="submit" value="MKigyo要求" name="submit3">
</form>	
</div>

<div class="left" style="border: 5px solid red">
<form method="POST" action="localCommon.asp" name="form4">
	<input type="hidden" name="RequestXml" value="MTempo" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="44600000" maxlength="8" />
	<br />
	店舗CD
	<input type="text" name="TenpoCode" value="2222" maxlength="4"/>
	<br />
	<input type="submit" value="MTempo要求" name="submit4">
</form>	
</div>

<div class="left" style="border: 5px solid blue">
<form method="POST" action="localCommon.asp" name="form5">
	<input type="hidden" name="RequestXml" value="MShain" />
	<input type="hidden" name="RequestCode" value="1" />
	企業CD
	<input type="text" name="KigyoCode" value="3232" maxlength="8" />
	<br />
	店舗CD
	<input type="text" name="TenpoCode" value="1001" maxlength="4"/>
	<br />
	最新日付
	<input type="text" name="LastUpdateTime" value="<%=cfSetDateTime()%>" maxlength="19"/>
	<br />
	<input type="submit" value="MShainList要求" name="submit5">
</form>	
</div>

<div class="left" style="border: 5px solid red">
<form method="POST" action="localCommon.asp" name="form6">
	<input type="hidden" name="RequestXml" value="MKintaiKihon" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="3232" maxlength="8" />
	<br />
	店舗CD
	<input type="text" name="TenpoCode" value="1001" maxlength="4"/>
	<br />
	<input type="submit" value="MKintaiKihon要求" name="submit6">
</form>	
</div>

<div class="left" style="border: 5px solid blue">
<form method="POST" action="localCommon.asp" name="form7">
	<input type="hidden" name="RequestXml" value="MTimeRecorder" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="3232" maxlength="8" />
	<br />
	店舗CD
	<input type="text" name="TenpoCode" value="1001" maxlength="4"/>
	<br />
	<input type="submit" value="MTimeRecorder要求" name="submit7">
</form>	
</div>

<div class="left" style="border: 5px solid red">
<form method="POST" action="localCommon.asp" name="form8">
	<input type="hidden" name="RequestXml" value="MJomon" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="3232" maxlength="8" />
	<br />
	<input type="submit" value="MJomon要求" name="submit8">
</form>	
</div>

<div class="left" style="border: 5px solid green">
<form method="POST" action="localCommon.asp" name="form9">
	<input type="hidden" name="RequestXml" value="BTimeRecorder" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="3232" maxlength="8" />
	<br />
	社員CD
	<input type="text" name="ShainCode" value="10000001" maxlength="8" />
	<br />
	年月日
	<input type="text" name="Nengappi" value="<%= Left(cfSetDateTime(),10)%>" maxlength="10"/>
	<br />
	打刻日時
	<input type="text" name="DakokuNichiji" value="<%= cfSetDateTime()%>" maxlength="19"/>
	<br />
	打刻区分
	<input type="text" name="DakokuKubun" value="0" maxlength="2"/>
	<br />
	入力店舗CD
	<input type="text" name="InputTenpoCode" value="1111" maxlength="4"/>
	<br />
	まるめ時刻
	<input type="text" name="MarumeTime" value="<%= Left(cfSetDateTime(),10)%>" maxlength="5"/>
	<br />
	カウント
	<input type="text" name="CountValue" value="0" maxlength="5"/>
	<br />
	ユーザID
	<input type="text" name="UserId" value="kanda" maxlength="5"/>
	<br />
	更新日付
	<input type="text" name="UpdateDate" value="<%= cfSetDateTime()%>" maxlength="19"/>
	<br />
	<input type="submit" value="BTimeRecorder要求" name="submit9">
</form>	
</div>


	</div>

</div>

</body>
</html>
