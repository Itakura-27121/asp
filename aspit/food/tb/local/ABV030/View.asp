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
'*	ファイル名		: View.asp
'*	機能概要		: 静紋登録：静紋登録HTML
'*	備考			: ※動作確認用HTML
'*	更新履歴		: Rev 12.3.27  新規作成 by 神田
'*  　　　　　　    : Rev 14.11.25 HTTP500エラー対応(include見直し) by 江崎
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
<title>静紋登録(ABV030)確認版</title>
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
<form method="POST" action="localJomonRecord.asp" name="form0">
	<input type="hidden" name="RequestXml" value="ChangePassWord" />
	<input type="hidden" name="RequestCode" value="0" />
	変換前パスワード
	<input type="text" name="PassWord" value="" maxlength="8" />
	<br />
	<input type="submit" value="ChangePassWord要求" name="submit0">
</form>	
</div>

<div class="left" style="border: 5px solid blue">
<form method="POST" action="localJomonRecord.asp" name="form1">
	<input type="hidden" name="RequestXml" value="SelectMShainMJomon" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="3232" maxlength="8" />
	<br />
	店舗CD
	<input type="text" name="TenpoCode" value="2222" maxlength="4"/>
	<br />
	勤怠基本マスタ取得用企業CD
	<input type="text" name="FcKigyoCode" value="2322" />
	<br />
	社員CD
	<input type="text" name="JugyouinCode" value="" maxlength="8" />
	<br />
	<input type="submit" value="SelectMShainMJomon要求" name="submit1">
</form>	
</div>

<div class="left" style="border: 5px solid blue">
<form method="POST" action="localJomonRecord.asp" name="form1_1">
	<input type="hidden" name="RequestXml" value="SelectMShainName" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="3232" maxlength="8" />
	<br />
	社員CD
	<input type="text" name="JugyouinCode" value="" maxlength="8" />
	<br />
	<input type="submit" value="SelectMShainName要求" name="submit1_1">
</form>	
</div>

<div class="left" style="border: 5px solid red">
<form method="POST" action="localJomonRecord.asp" name="form2">
	<input type="hidden" name="RequestXml" value="SaveMJomon" />
	<input type="hidden" name="RequestCode" value="0" />
	企業CD
	<input type="text" name="KigyoCode" value="3232" maxlength="8" />
	<br />
	社員CD
	<input type="text" name="JugyouinCode" value="3" maxlength="8"/>
	<br />
	KeyCD
	<input type="text" name="KeyCode" value="0" />
	<br />
	静紋CD
	<input type="text" name="JomonCode" value="" />
	<br />
	ユーザID
	<input type="text" name="UserID" value="" />
	<br />
	登録フラグ[True or False]
	<input type="text" name="InsertFlag" value="False" />
	<br />
	<input type="submit" value="SaveMJomon要求" name="submit2">
</form>	
</div>



	</div>

</div>

</body>
</html>
