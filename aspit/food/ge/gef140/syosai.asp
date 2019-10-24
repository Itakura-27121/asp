<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<%
'************************************************************************
'*  ファイル名　  : syosai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 詳細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/04/08 Ver 001 版数を001とする  by 林田
'************************************************************************	
		 
	Dim aglngRow				'選択行
	Dim agintSentakuDate		'選択条件年月日
	Dim agstrSentakuName		'選択条件従業員
	Dim agstrTimeTbl()			'ﾀｲﾑﾃｰﾌﾞﾙ(開始時間～)
	Dim agstrStartTime			'ｼﾌﾄ基本.開始時間
	Dim agintKensaku			'検索条件
	Dim agintStartIdx			'ｽﾀｰﾄｲﾝﾃﾞｯｸｽ
	
	Const IDX_TIME=24			'12時間表示
	Const IDX_MAX=96			'12時間表示

	'メイン
	call asMain
	
sub asMain()
	Dim i
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngRow         = Request("Row")
	agintSentakuDate = Request("selDate")
	agstrSentakuName = Request("selCd") & ":" & Request("selName")
	agstrStartTime   = Request("selKaishi")
	agintKensaku     = Request("intKensaku")

	
	call asCreateTbl
	
	call MakeHTML
	
End sub
%>

<%
Sub MakeHTML()
'************************************************************************
'*  関数名　　: MakeHTML
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/08 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim i
Dim apintIndex
Dim apstrTime
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
<title>シフト入力画面</title>

</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 


//入力データを隣ウインドウに渡す
function SendData(xRow){
 var xColFrom=Number(frmSyosai.selHourFrom.value)+Number(frmSyosai.selMinFrom.value);
 var xColTo=Number(frmSyosai.selHourTo.value)+Number(frmSyosai.selMinTo.value)-1;

	if (xColTo<0){ 
		xColTo=95;}
			
	if (xColFrom>xColTo){
		ajSetColor(xRow,xColFrom,95);
		ajSetColor(xRow,0,xColTo);}
	else{
		ajSetColor(xRow,xColFrom,xColTo);}
		
	parent.close();

}

function ajSetColor(xRow,xTimeFrom,xTimeTo)
{
	<%=Request("cgstrProc") %>
}

//-->
</script>

<body>
<table WIDTH="230px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" 
	bordercolor="<% = GE_TABLE_BORDERCOLOR %>" 
	bordercolordark="<% = GE_TABLE_BORDERCOLORDARK %>" 
	bordercolorlight="<% = GE_TABLE_BORDERCOLORLIGHT %>">
<form action="meisai.asp" method="post" name="frmSyosai" target="fraMeisai" onsubmit="return false">
<tr HEIGHT="24px">
	<td noWrap width="65px" bgcolor="<% = GE_TABLE_TITLE %>" ALIGN="center">
	<font color="white">日付</font></td>
	<td noWrap width="165px" bgcolor="<% = GE_TABLE_FIELD %>">
	<%=agintSentakuDate%></td></tr>
<tr HEIGHT="24px">
	<td noWrap width="65px" bgcolor="<% = GE_TABLE_TITLE %>" ALIGN="center">
	<font color="white">名称</font></td>
	<td noWrap width="165px" bgcolor="<% = GE_TABLE_FIELD %>">
	<%=agstrSentakuName%></td></tr>
<tr HEIGHT="46px">
	<td noWrap bgcolor="<% = GE_TABLE_TITLE %>" ALIGN="center">
	<font color="white">時間</font></td>
	<td noWrap bgcolor="<% = GE_TABLE_FIELD %>" colspan=2>
	
	<select name="selHourFrom" style="WIDTH:40px">
	<%for apintIndex=0 to ubound(agstrTimeTbl) step 4
		if agstrStartTime = left(agstrTimeTbl(apintIndex),2) then%>
			<option value="<%=apintIndex%>" selected><%=cint(left(agstrTimeTbl(apintIndex),2))%></option>
		<%else%>
			<option value="<%=apintIndex%>"><%=cint(left(agstrTimeTbl(apintIndex),2))%></option>
		<%end if
	next%></select>時
	
	<select name="selMinFrom" style="WIDTH:40px">
	<%for i=0 to 45 step 15%>
			<option value="<%=i/15%>"><%= right("0" & i,2)%></option>
	<%next%>
	</select>分～<br>
	
	<select name="selHourTo" style="WIDTH:40px">
	<%for apintIndex=0 to ubound(agstrTimeTbl) step 4
		if agstrStartTime = left(agstrTimeTbl(apintIndex),2) then%>
			<option value="<%=apintIndex%>" selected><%=cint(left(agstrTimeTbl(apintIndex),2))%></option>
		<%else%>
			<option value="<%=apintIndex%>"><%=cint(left(agstrTimeTbl(apintIndex),2))%></option>
		<%end if
	next%></select>時
	
		<select name="selMinTo" style="WIDTH:40px">
	<%for i=0 to 45 step 15%>
			<option value="<%=i/15%>"><%= right("0" & i,2)%></option>
	<%next%>
		</select>分
	</td></tr>

</table><br>
<table WIDTH="237px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td ALIGN="center">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" 
			onclick="SendData('<%=aglngRow%>');" id=button5 name=button5>
	</td>
	<td ALIGN="center">
		<input type="button" value="キャンセル" style="HEIGHT: 25px; WIDTH: 110px" 
			onclick="parent.close();" id=button5 name=button5>
	</td>
</tr>
</table>
</form>
</body></html>
<%
End Sub
%>

<%
sub asCreateTbl()
'************************************************************************
'*  関数名　　: asCreateTbl
'*  版数　　　: 001
'*  機能概要　: ﾀｲﾑﾃｰﾌﾞﾙ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/08 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apstrTempTime
	Dim apintIndex
	Dim apintCounter
	Dim apintCounter2

	apstrTempTime = agstrStartTime

	'ﾃｰﾌﾞﾙMAX件数宣言
	Redim agstrTimeTbl(IDX_MAX-1)

	apintIndex = 0
	for apintCounter = 0 to IDX_TIME-1
		for apintCounter2 = 0 to 45 step 15
			agstrTimeTbl(apintIndex) = right("0" & apstrTempTime,2) & right("0" & apintCounter2,2)
			apintIndex = apintIndex + 1
		next
		if apstrTempTime = 23 then
			apstrTempTime = 0
		else
			apstrTempTime = cint(apstrTempTime) + 1
		end if
	next
 
End Sub
%>
