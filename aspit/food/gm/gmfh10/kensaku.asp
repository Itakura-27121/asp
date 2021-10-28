<%@ Language=VBScript %>
<% Option Explicit %>
<%
'****************************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 取扱商品ﾏｽﾀの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/09 Ver 001 版数を001とする  by 神田
'****************************************************************************************
%>
<%
'****************************************************************************************
' INCLUDE 
'****************************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

// 業者企業食材設定ﾗｼﾞｵﾎﾞﾀﾝｸﾘｯｸ時
function asjChangeSetteiKbn(apintSel)
{
	document.frmSearch.hidSetteiKbn.value = apintSel;
}


//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.selToriToYear", _
					"document.frmSearch.selToriToMonth", _
					"document.frmSearch.selToriToDay","Youbi" %>
	return true;
}


-->
</script>
</head>

<%
	Dim aplngKigyoCd		'引継企業CD
	Dim aplngYear_First		'取扱日始め
	Dim aplngYear_Last		'取扱日終わり
	Dim apintIdx			'カウンタ
	Dim apstrYear		'ｼｽﾃﾑ日付(年)
		
	'メイン
	Call asMain


Sub asMain()
	
	'ログイン情報から企業CDを変数に格納
	aplngKigyoCd = Session("wk_ComCD")
	'ｼｽﾃﾑ日付(年)を取得
	apstrYear  = Year(Dateadd("m",-1,(Dateadd("d",1,Date()))))
	
%>
<center>
<body onload="document.frmSearch.selHyoujiKensuList.focus();afGetYoubi();">
	<table>
	<tr>
	<td align="center">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<tr><td>
		<table width="380px" border="1" cellspacing="1" cellpadding="2" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" 
			bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
			
			<!--表示件数・入力リセット表示-->
			<tr>
				<td nowrap width="140px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">表示件数</font>
				</td>
				<td nowrap width="150px" bgcolor="<%=MASTER_TABLE_FIELD%>">
					<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="HEIGHT: 20px; WIDTH:45px">
					<%For apintIdx=5 To 25 Step 5%>
						<%If apintIdx=10 Then%>
							<option value="<%=apintIdx%>" selected><%=apintIdx%></option>
						<%Else%>
							<option value="<%=apintIdx%>"><%=apintIdx%></option>
						<%End If%>
					<%Next%>
					</select>件
				</td>	
				<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>" width="90px">
					<input type="button" value="入力リセット" style="HEIGHT:20px; WIDTH:80px" id="reset1" name="btnReset"
						onclick="reset();">
				</td>
			</tr>
			
			<!-- 業者食材コード -->
			<tr>
				<td WIDTH="140px" HEIGHT=26px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">業者食材コード</font>
				</td>
				<td NOWRAP WIDTH="240px" HEIGHT="20px" bgcolor="<%=MASTER_TABLE_FIELD%>" COLSPAN="2">
					<input type="text" name="txtSyokuzaiCodeFrom" maxlength="13" style="WIDTH:100px"></input>
					～
					<input type="text" name="txtSyokuzaiCodeTo" maxlength="13" style="WIDTH:100px"></input>
				</td>
			</tr>

			<!-- 業者食材名称 -->
			<tr>
				<td WIDTH="140px" HEIGHT=26px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">業者食材名称</font>
				</td>
				<td NOWRAP WIDTH="240px" HEIGHT="20px" bgcolor="<%=MASTER_TABLE_FIELD%>" COLSPAN="2">
					＊<input type="text" name="txtSyokuzaiName" style="WIDTH:70%">＊</input>
				</td>
			</tr>
			
			<!--取扱日表示-->
			<tr>
				<td width='25%' bgcolor='<%=MASTER_TABLE_TITLE%>'>
					<font color='white'>取扱日</font>
				</td>
				<td noWrap bgcolor='<%=MASTER_TABLE_FIELD%>' colspan=3>
					<select size='1' name='selToriToYear' style='HEIGHT: 20px; WIDTH: 55px' onchange="afGetYoubi();">
						<option value='' selected></option>
						<%For apintIdx = (apstrYear - 2) To (apstrYear + 2) %>
							<option value='<%=apintIdx%>'><%=apintIdx%></option>
						<%Next%>
					</select>
					年
					<select size='1' name='selToriToMonth' style='HEIGHT: 20px; WIDTH: 40px' onchange="afGetYoubi();">
						<option value='' selected></option>
						<%For apintIdx = 1 To 12%>
							<option value='<%=apintIdx%>'><%=apintIdx%></option>
						<%Next%>
					</select>月
					<select size='1' name='selToriToDay' style='HEIGHT: 20px; WIDTH: 40px' onchange="afGetYoubi();">
						<option value='' selected></option>
						<%For apintIdx = 1 To 31%>
							<option value='<%=apintIdx%>'><%=apintIdx%></option>
						<%Next%>
					</select>日
					<font id="Youbi"></font>
				</td>
			</tr>

			<!-- 業者企業食材設定 -->
			<tr>
				<td WIDTH="140px" HEIGHT=26px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">業者企業食材設定</font>
				</td>
				<td NOWRAP WIDTH="240px" HEIGHT="20px" bgcolor="<%=MASTER_TABLE_FIELD%>" COLSPAN="2">
					<input type="radio" name="rdoSetteiKbn" value="0" onChange="asjChangeSetteiKbn(0);" checked>全て</input>
					<input type="radio" name="rdoSetteiKbn" value="1" onChange="asjChangeSetteiKbn(1);">設定済分</input>
					<input type="radio" name="rdoSetteiKbn" value="2" onChange="asjChangeSetteiKbn(2);">未設定分</input>
				</td>
			</tr>
			<!--hidden項目-->
			<input type="hidden" name="hidGyoshaCd"		value="<%=aplngKigyoCd%>">	<%'業者CD%>
			<input type="hidden" name="hidSetteiKbn"	value="0">					<%'業者企業食材設定%>
		</table>
	</form>
    </table>
</body>
</center>
</html>

<%
End Sub
%>
