<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="common/const.asp"-->
<%
'************************************************************************
'*  ファイル名　  : top.asp
'*  版数　　　　　: 001
'*  機能概要　　　: トップ画面を表示
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<meta http-equiv="Pragma" CONTENT="no-cache">
	<meta http-equiv="Expires" CONTENT="-1">
<link rel="StyleSheet" type="text/css" href="../TBiz/common/ss_tbiz.css">
<script Language="JavaScript">
<!--
history.forward();
-->
</script>
</head>
<body>

<table bgcolor="red" width="100%" height="15px"><tr><td></td></tr></table>

<table width="100%">
<tr>
	<td>
		<table width="100%" height="45px">
			<tr>
				<td>
					<img src="../TBiz/image/topTBizlogo.gif" WIDTH="306px" HEIGHT="39px" 
					<% if trim(request("hidID")) <> "" then%>
					onclick="javascript:window.top.location.href='default.asp?id=<%=request("hidID")%>'"
					<% else %>
					onclick="javascript:window.top.location.href='default.asp'"
					<% end if %>
					alt="生産性向上をトータルにサポートするトーホービジネスサービス" style="cursor: pointer">
				</td>
				<td align="right" WIDTH="60">
						<img src="../TBiz/image/topTohologo.gif" WIDTH="57" HEIGHT="29" alt="tohoグループ" style="cursor: pointer"
						 onclick="javascript:w=window.open('<%=GCON_TOHOGROUP_URL%>','','status=1,toolbar=1,scrollbars=1,width=850,location=1,menubar=1,directories=1,resizable=1');w.focus();">
				</td>
			</tr>
		</table>
	</td>
	<td rowspan=3>
		<table width="100%">
			<tr>
				<td align="right" rowspan="3">
					<img src="image/topPhoto.jpg" WIDTH="165" HEIGHT="100"
					 alt="トーホービジネスサービス:品質管理代行サービス">
				</td>
			</tr>
		</table>
	</td></tr>
<tr>
	<td>
		<table bgcolor="red" width="100%" height="0px"><tr><td></td></tr></table>
	</td>
</tr>
<tr>
	<td>
		<table>
			<tr>
				
				<td align="right"  valign="Top" rowspan="3">
					<img src="image/toptitle.gif" WIDTH="237" HEIGHT="36" alt="トーホービジネスサービス:品質管理代行サービス">
				</td>
				<td>
					<font color="dimgray">
					外部精度管理に基づいた「残留農薬検査」「微生物検査」を始め、
					食品表示に関するコンプライアンス監査、工場及びバックヤード・厨房の衛生点検まで
					『食の安全・安心』を幅広くお手伝い致します。
					</font>
				</td>
			</tr>
		</table>
	</td>
</tr>	
</table>	
<input type="hidden" name="hidRef" value="<%=request("hidRef")%>">

</body>
</html>