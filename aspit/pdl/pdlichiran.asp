<%@ Language=VBScript %>
<% Option Explicit %>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<%
Const ReadDirectory = "..\PDL\"
Dim aglngKekka
Dim agstrTblData()
Dim apintindex
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL

%>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ダウンロード</title>
<link REL="stylesheet" TYPE="text/css" HREF="../ichiran.css">
</head>
<base target>
<script language="javascript">
<!--
	function afBacktoMenu()
	{
		document.frmBack.submit();
	}
-->
</script>
<body style="margin:0px;">
<form method="post" target="_self" name="frmBack" action="../../<%= PORTAL_TOP_URL%>"></form>
<table cellspacing="0" cellpadding="0" border="0" width="750">
	<tr><td>
	<%select case Session("ComType")
	case 1%>
	<img Src="../image/header/PDL-ASPIT.gif" WIDTH="776" HEIGHT="55">
	<%case 4%>
	<img Src="../image/header/PDL-KIGYO.gif" WIDTH="776" HEIGHT="55">
	<%case 3%>
	<img Src="../image/header/PDL-KIGYO.gif" WIDTH="776" HEIGHT="55">
	<%case 2%>
	<img Src="../image/header/PDL-TORI.gif" WIDTH="776" HEIGHT="55">
	<%end select%>
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<tr><td>
	&nbsp;<span style="cursor:hand"><img Src="../image/button/top-go.gif" onclick="afBacktoMenu();" WIDTH="85" HEIGHT="27"></span>
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
<%
	xStr ="Select 名称,機能概要,ﾌｧｲﾙ名称,利用区分 from M_ﾎﾟｰﾀﾙﾀﾞｳﾝﾛｰﾄﾞ where 利用区分 = " & Session("ComType") & " or 利用区分 = 0"

	select case cfMkArraySearchData(xStr,aglngKekka,agstrTblData,true)
	case SQL_NG
	'データベースエラー%>
			<tr align="center" valign="middle">
				<td NOWRAP align="center">
					<center>
					<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>
					</center></td></tr>
			</table>
		</body>
		</html>
		<%
	case else
		%>
			<tr><td>
					<table border="0" align="left" cellpadding="3" width="100%">
						<tr bgcolor="#ffcc00">
							<th width="30%">ファイル名称</th>
							<th width="55%">機能概要</th>
							<th width="15%">&nbsp;</th>				
						</tr>
						<%for apintindex = 0 to ubound(agstrTblData,2)%>
							<tr bgcolor="#ffe4b5">
								<td align="left"><%=agstrTblData(0,apintindex)%></td>
								<td align="left"><%=agstrTblData(1,apintindex)%></td>
								<td align="center"><a href="<%=agstrTblData(2,apintindex)%>">ダウンロード</a></td>
							</tr>
						<%next%>
					</table>
			</td></tr>
			</table>
		</center>
		</td></tr></table>
		<%
		if request("hidPhase") <> "" then
			DIM FileNm			'ダウンロード対象ファイル名
			dim objBASP
			dim Buffer
			Dim FSO				'FileSystemObject
			Dim apFlg
				
			FileNm = request("FileNM")


			Set FSO = CreateObject("Scripting.FileSystemObject")
			if not FSO.FileExists(ReadDirectory & FileNm) then
				%>
				<script LANGUAGE="javascript">
				<!--
					alert("指定のフォルダにファイルが存在しません");
				-->
				</script>
				<%
				apFlg = 1
			end if

		end if
	
	end select%>
	</body>
	</html>