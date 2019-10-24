<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : copy.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 複写画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/02/13 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head><meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft FrontPage 4.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<%
'変数宣言
Dim agstrDataTbl()		'検索結果保存配列
Dim agintDataCnt		'検索結果件数
Dim agstrUserId			'ﾕｰｻﾞID
Dim aglngKigyoCd		'企業CD
Dim aglngShiire			'仕入先CD
Dim agintPhase			'フェイズ（0:検索,1:改ページ,2:選択分 3:未選択分 9:全件 99:更新）

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/02/16 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	aglngKigyoCd = Session("wk_ComCD")
	agstrUserId  = Session("LogonID")

	aglngShiire  = Request("hidKeyCd")

	if Request("hidPhase")="9" or Request("hidPhase")="8" then
		call afUpdate()
	else
		if Not (afGetData()) then
			exit sub
		end if
		call asCreateJava
		'HTML作成
		call asMakeHTML
	end if
	
End Sub
%>


<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/02/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 

	afGetData= false
	
	if aglngShiire="0" then
		xSql = " SELECT M_企業.企業略称"
		xSql = xSql & ",WM_企業買掛設定.区分,WM_企業買掛設定.日数,WM_企業買掛設定.日付"
		xSql = xSql & " FROM M_企業"
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_買掛ｺﾝﾄﾛｰﾙ WHERE 仕入先CD=0) WM_企業買掛設定"
		xSql = xSql & " ON M_企業.企業CD=WM_企業買掛設定.企業CD"  
		xSql = xSql & " WHERE M_企業.企業CD=" & aglngKigyoCd 
	else
		xSql = " SELECT M_企業仕入先.仕入先略称"
		xSql = xSql & ",IsNull(M_買掛ｺﾝﾄﾛｰﾙ.区分,WM_企業買掛設定.区分)"
		xSql = xSql & ",IsNull(M_買掛ｺﾝﾄﾛｰﾙ.日数,WM_企業買掛設定.日数)"
		xSql = xSql & ",IsNull(M_買掛ｺﾝﾄﾛｰﾙ.日付,WM_企業買掛設定.日付)"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " LEFT JOIN M_買掛ｺﾝﾄﾛｰﾙ"
		xSql = xSql & " ON M_企業仕入先.企業CD=M_買掛ｺﾝﾄﾛｰﾙ.企業CD"  
		xSql = xSql & " AND M_企業仕入先.仕入先CD=M_買掛ｺﾝﾄﾛｰﾙ.仕入先CD"  
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_買掛ｺﾝﾄﾛｰﾙ WHERE 仕入先CD=0) WM_企業買掛設定"
		xSql = xSql & " ON M_企業仕入先.企業CD=WM_企業買掛設定.企業CD"  
		xSql = xSql & " WHERE M_企業仕入先.企業CD=" & aglngKigyoCd 
		xSql = xSql & " AND M_企業仕入先.仕入先CD=" & aglngShiire 
	end if
	
	select case cfMkArraySearchData(xSql,agintDataCnt,agstrDataTbl,false)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select
	
	afGetData= true
	
End function
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: afUpdate() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/02/17 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 
Dim xCheck()
Dim xTemp
Dim xDaySpan
Dim xDate

on error resume next

	afUpdate= false
	
	objConn.Begintrans
	
	xSql = " DELETE FROM M_買掛ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd & " AND 仕入先CD=" & aglngShiire
	objConn.execute xSql
	
	if err<>0 then
		objConn.Rollbacktrans
		call asDisplayMsg(99)
		exit function
	end if
	
	if Request("hidPhase")="9" then
		xSql = " SELECT 区分,日数,日付 FROM M_買掛ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd & " AND 仕入先CD=0" 
		select case cfMkArraySearchData(xSql,xTemp,xCheck,false)
		case SQL_NG
			call asDisplayMsg(99)	
			exit function	
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			redim preserve xCheck(2,0)
			xCheck(0,0)="0"
			xCheck(1,0)=""
			xCheck(2,0)=""
		case else
			if isNull(xCheck(1,0)) then
				xCheck(1,0)=""
			end if
		end select
	
		if Request("selDay")="" then
			xDate=""
		else
			xDate=Request("selYear") & "/" & cfZeroFmt(Request("selMonth"),2) & "/" & cfZeroFmt(Request("selDay"),2)
		end if
		xDaySpan=Request("selDaySpan")
		if not(cstr(xCheck(0,0))=Request("rdoSettei") and cstr(xCheck(1,0))=xDaySpan and cstr(xCheck(2,0))=xDate) then
			if not(Request("rdoSettei")="0" and clng(aglngShiire)=0) then
				if xDaySpan="" then
					xDaySpan="null"
				end if
				xSql = " INSERT INTO M_買掛ｺﾝﾄﾛｰﾙ (企業CD,仕入先CD,区分,ﾕｰｻﾞID,更新日付,日数,日付) "
				xSql = xSql & " VALUES (" & aglngKigyoCd & "," & aglngShiire & "," & Request("rdoSettei") 
				xSql = xSql & ",'" & agstrUserId & "','" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
				xSql = xSql & "," & xDaySpan & ",'" & xDate & "')"
			
				objConn.execute xSql
				if err<>0 then
					objConn.Rollbacktrans
					call asDisplayMsg(99)
					exit function
				end if
			end if
		end if
	end if
	
	objConn.committrans
	call asDisplayMsg(9)
	
	afUpdate= true
	
End function
%>

<%
Sub asCreateJava()
'************************************************************************
'*  関数名　　: Sub asCreateJava() 
'*  版数　　　: 001
'*  機能概要　: Java作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/02/17 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx 
%>
<!--HTML本文開始-->
<script Language="JavaScript">
<!--

var xjHtml_0;
var xjHtml_1;
var xjHtml_2;

	xjHtml_0="買掛締日以前は修正不可"
	xjHtml_1="<select name='selDayspan' size='1'>";
	<% for xIdx=1 to 31 %>
	xjHtml_1=xjHtml_1+"<option value='<%=xIdx%>'><%=xIdx%></option>" 
	<% next%>
	xjHtml_1=xjHtml_1+"</select>日以前は修正不可" 
	xjHtml_2="<select name='selYear' size='1'>";
	<% for xIdx=DatePart("yyyy",now)-1 to DatePart("yyyy",now) %>
	xjHtml_2=xjHtml_2+"<option value='<%=xIdx%>'><%=xIdx%></option>" 
	<% next%>
	xjHtml_2=xjHtml_2+"</select>年" 
	xjHtml_2=xjHtml_2+"<select name='selMonth' size='1'>";
	<% for xIdx=1 to 12 %>
	xjHtml_2=xjHtml_2+"<option value='<%=xIdx%>'><%=xIdx%></option>" 
	<% next%>
	xjHtml_2=xjHtml_2+"</select>月" 
	xjHtml_2=xjHtml_2+"<select name='selDay' size='1'>";
	<% for xIdx=1 to 31 %>
	xjHtml_2=xjHtml_2+"<option value='<%=xIdx%>'><%=xIdx%></option>" 
	<% next%>
	xjHtml_2=xjHtml_2+"</select>日以前は修正不可" 
	
function ajSetHTML(pjPhase)
{
	switch (pjPhase){
	case 1:
		idSyosai.innerHTML=xjHtml_1;
		frmUpdate.selDayspan.value=frmUpdate.hidDaySpan.value;
		break;
	case 2:
		idSyosai.innerHTML=xjHtml_2;
		frmUpdate.selYear.value=frmUpdate.hidYear.value;
		frmUpdate.selMonth.value=frmUpdate.hidMonth.value;
		frmUpdate.selDay.value=frmUpdate.hidDay.value;
		break;
	default:
		idSyosai.innerHTML=xjHtml_0;
		break;
	}
}

//-->
</script>
<%
end Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 企業側起動時HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xCheck(2)
Dim xDefYear
Dim xDefMonth
Dim xDefDay
Dim xDefDaySpan

	erase xCheck
	select case agstrDataTbl(1,0)
	case "1"
		xCheck(1)="checked"
	case "2"
		xCheck(2)="checked"
	case else
		xCheck(0)="checked"
	end select

	if agstrDataTbl(2,0)="" or isNull(agstrDataTbl(2,0)) then
		xDefDaySpan=1
	else
		xDefDaySpan=agstrDataTbl(2,0)
	end if
	if agstrDataTbl(3,0)="" or isNull(agstrDataTbl(3,0)) then
		xDefYear=DatePart("yyyy",DateAdd("d",-1,now))
		xDefMonth=DatePart("m",DateAdd("d",-1,now))
		xDefDay=DatePart("d",DateAdd("d",-1,now))
	else
		xDefYear=DatePart("yyyy",agstrDataTbl(3,0))
		xDefMonth=DatePart("m",agstrDataTbl(3,0))
		xDefDay=DatePart("d",agstrDataTbl(3,0))
	end if

%>
<!--HTML本文開始-->
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajSubmit()
{
	if (frmUpdate.rdoSettei[2].checked==true){
<% csChkDate "frmUpdate.selYear","frmUpdate.selMonth","frmUpdate.selDay" %>
	}
	frmUpdate.submit();
}
//-->
</script>

<body onload="ajSetHTML(<%=agstrDataTbl(1,0)%>);">

	<table height="100%" width="100%" align="center">
		<tr><td>
		<form action="update.asp" method="POST" name="frmUpdate" target="_self" onsubmit="return false">
		<!--検索条件-->
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>" height="10px">
			<td width="200px" nowrap>
				<font color="white">名称</font></td>
			<td width="230px" nowrap>
				<font color="white">制御方法</font></td>
			<td width="270px" nowrap>
				<font color="white">詳細設定</font></td>
			<td width="50px" nowrap rowspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>" align="center" valign="center">
				<input type="button" name="btnCopy" value="更新" onclick="ajSubmit();"><br>		
				<input type="button" name="btnDel" value="削除" onclick="frmUpdate.hidPhase.value=8;frmUpdate.submit();">		
				<input type="hidden" name="hidKeyCd" value="<%=aglngShiire%>">
				<input type="hidden" name="hidPhase" value="9">
				<input type="hidden" name="hidYear" value="<%=xDefYear%>">
				<input type="hidden" name="hidMonth" value="<%=xDefMonth%>">
				<input type="hidden" name="hidDay" value="<%=xDefDay%>">
				<input type="hidden" name="hidDaySpan" value="<%=xDefDaySpan%>">
				</td></tr>
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px">
			<td NOWRAP ><%=agstrDataTbl(0,0)%></td>
			<td NOWRAP>
				<input type="radio" name="rdoSettei" value="0" <%=xCheck(0)%> onclick="ajSetHTML(0);">買掛締日
				<input type="radio" name="rdoSettei" value="1" <%=xCheck(1)%> onclick="ajSetHTML(1);">日数指定
				<input type="radio" name="rdoSettei" value="2" <%=xCheck(2)%> onclick="ajSetHTML(2);">日付指定</td>
			<td NOWRAP id="idSyosai"></td></tr>
		</table>
		</form></td></tr>
	</table>	
		
</body>
</html>
<%

End Sub
%>


<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg
Dim xOnload

	select case pMsgCd
	case "9"
		xMsg = "更新が終了しました"
		xOnload = "parent.fraMeisai.frmMeisai.hidRcdNumber.value=parent.fraMeisai.frmMeisai.hidRcdNumber.value-parent.fraMeisai.frmMeisai.selKensu.value;parent.fraMeisai.frmMeisai.hidKensakuHoukou.value=1;parent.fraMeisai.frmMeisai.submit();"
	case "99"
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		xOnload = ""
	end select	
	
%>
	
<body onload="<%=xOnload%>">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font>
			</center></td></tr>
	</table>
</body>
</html>
<% 

End sub
%>


