<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名	    : search.asp
'*  版数			: 001
'*  機能概要		: 検索条件表示
'*  備考			:
'*  更新履歴　　	: 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//表示件数セット
function asSetCookie(jKensu){
	csSetCookie("DefaultKensu",jKensu);
}


//-->
</script>

<%
	Call csSetCookie
	Call csGetCookie
	
	Dim apstrEigyoTantoTbl()		' 営業担当者配列
	Dim aplngEigyoTantoCnt
	Dim aplngEigyoTantoResult
	Dim aglngEigyoTantoCd
	Dim i

	Dim apdateDafault	'初期表示年月
	Dim apintHyoujiKensu
	dim apWkTime 
	
	'apWkTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	apWkTime = Request("hidWkTime")
	
	Call Main
   

Sub Main()
'************************************************************************
'*  関数名		: Main
'*  版数		: 001
'*  機能概要	: ﾒｲﾝ処理
'*  備考		:
'*  更新履歴　  : 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	dim xDaynow 

	xDaynow = format(dateadd("m",-1,date),"yyyy/mm")
	apdateDafault = xDaynow
	apintHyoujiKensu = Request("selHyoujiKensuList")
	
	call afGetEigyoTanto
	
	'HTML表示
	Call asEditHTML
	
End Sub

Sub asEditHTML()
'************************************************************************
'*  関数名		: asEditHTML
'*  版数		: 001
'*  機能概要	: HTML表示
'*  備考		:
'*  更新履歴　  : 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
'************************************************************************
	Dim xIdx
%>	
<body >
	<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
	<table width="100%" height="100%">
	<tr>
		<td align="center" valign="middle">
			<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">

			<tr height="23px">
				<td NOWRAP bgcolor="<% = GD_TABLE_TITLE %>" >
					<font color="white">請求年月</font></td>
					
				<td noWrap bgcolor="<% = GD_TABLE_FIELD %>">
					<%'年Fromセット%>
					<select name="selYear" style="HEIGHT: 20px; WIDTH: 55px">
					<%
					For xIdx = CInt(left(apdateDafault,4))-1 To CInt(left(apdateDafault,4))+1
						If xIdx = CInt(left(apdateDafault,4)) Then	%>
							<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%	Else%>
							<option value="<%=xIdx%>"><%=xIdx%></option><%
						End If			
					Next
					%>
					</select>年
					<%'月Fromセット%>
					<select name="selMonth" style="HEIGHT: 20px; WIDTH: 40px">
					<%
					For xIdx = 1 To 12
						If xIdx = CInt(right(apdateDafault,2)) Then%>
							<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
					<%	Else%>
							<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option><%
						End If			
					Next 
					%>
					</select>月</td>
			</tr>

			


		
		<div id="areaEigyoTanto" style="display:block;">
		
			<tr>
			<td nowrap width="30%" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">営業担当者</font>
			</td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">

				<select name="selEigyoTanto" style="width:120px;">
					<option value="ALL" selected>全て</option>
					<option value="NONE" >未設定</option>
<%	For i = 0 To aplngEigyoTantoCnt-1 %>
<%		If CStr(apstrEigyoTantoTbl(0, i)) = CStr(aglngEigyoTantoCd) Then %>
					<option value="<%=apstrEigyoTantoTbl(0, i)%>" selected><%=apstrEigyoTantoTbl(1, i)%></option>
<%		Else %>
					<option value="<%=apstrEigyoTantoTbl(0, i)%>"><%=apstrEigyoTantoTbl(1, i)%></option>
<%		End If %>
<%	Next %>
				</select>	
			
			
		</table>
		</div>
		</td></tr>
		

			</table>

			
			
		</td>
	</tr>
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidWkTime" value="<%=apWkTime%>">
	<input type="hidden" name="hidCommandPhase" value="<%=Request("hidWkTime")%>">
	</table>
	</center>
	</form>
</body>
</html>
<%
End sub
%>
<%
Function afGetEigyoTanto()
'************************************************************************
'*  関数名　　: function afGetEigyoTanto() 
'*  版数　　　: 001
'*  機能概要　: 営業担当者情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: 2011/09/13 Rev 11.9.13 新規作成（企業時、営業担当者項目の追加）　by 酒匂
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xTempResult
	
	afGetEigyoTanto = False
	
on error resume next
	
	xSql = "select 担当者CD, 担当者氏名 from M_営業担当者 "
	xSql = xSql & " order by 優先順位 "
	aplngEigyoTantoResult = cfMkArraySearchData(xSql, aplngEigyoTantoCnt, apstrEigyoTantoTbl, true)
	Select Case aplngEigyoTantoResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			
		Case Else
			Call csOutputLogtxt(aplngEigyoTantoResult, Err.Description & "：" & xSql, "Error", "gdf010")
			Exit Function
	End Select

	afGetEigyoTanto = True
	Exit Function
End Function
%>
<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
'************************************************************************
Dim xMsg

	Select Case pErr
	Case 1
		xMsg = "請求コントロールマスタが登録されていません"
	Case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=xMsg%></strong></font>
				</center>
			</td>
		</tr>
	</table>
</body>
</html>
<%
End Sub
%>
