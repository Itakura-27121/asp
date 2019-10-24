<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************	

	Const HYOUJI_KENSU = 10			'表示件数			 
	
	Dim agintPhase				'フェイズ
	Dim aglngRecNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim agstrKigyoCd			'企業コード
	Dim agstrTenpoCd			'店舗CD
	Dim agstrYoyakuDateFrom			'予約日付From
	Dim agstrYoyakuDateTo			'予約日付To
	Dim agstrYoyakuNumFrom			'予約番号From
	Dim agstrYoyakuNumTo			'予約番号To
	Dim agstrYoyakuNm				'予約名
	Dim agstrYoyakuTel				'予約TEL
	Dim agstrHyojiTbl()
	Dim agstrTableTbl()
	
	Dim xTemp
	
	'メイン
	call asMain
	
sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub

	agintPhase = Request("hidPhase")						'フェイズ
	agstrKigyoCd = Session("wk_ComCD")						'企業コード
	agstrTenpoCd = Request("selTenpoList")					'店舗CD
	agstrYoyakuDateFrom = Request("hidYoyakuDateFrom")		'予約日付From
	agstrYoyakuDateTo = Request("hidYoyakuDateTo")			'予約日付To
	agstrYoyakuNumFrom = Request("txtYoyakuNumFrom")		'予約番号From
	agstrYoyakuNumTo = Request("txtYoyakuNumTo")			'予約番号To
	agstrYoyakuNm = Request("txtName")						'予約名
	agstrYoyakuTel = Request("txtTel")						'予約TEL

	if cstr(agintPhase) = "999" then
	'起動時のnull画面表示%>
		<HTML><HEAD>
		<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<LINK rel="StyleSheet" type="text/css" href="../../common/ss_gi.css">
		<SCRIPT Language="JavaScript">
		<!--
		history.forward();
		function CloseWindow(){}
		-->
		</SCRIPT></HEAD><BODY></BODY></HTML><%
		exit sub
	end if
	
	if afGetData()=false then exit sub
	
	call MakeHTML
	
End sub
%>

<%
Function afGetData
'************************************************************************
'*  関数名　　: afGetData
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim apstrYoyakuNum
dim apstrTempTbl()
dim i
dim j

on error resume next

	afGetData = false

	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if
	
	xStr = "SELECT I_予約.店舗CD,I_予約.来店日,I_予約.予約番号,M_受付担当者.氏名,I_予約.人数,"
	xStr = xStr & "I_予約.来店時間,I_予約.利用時間,"
	xStr = xStr & "I_予約.部屋CD,M_部屋.部屋名称,I_予約.[ﾃｰﾌﾞﾙ№],I_予約.予算,I_予約.予算確定,I_予約.ｺﾒﾝﾄ,"
	xStr = xStr & "I_予約.氏名,I_予約.電話番号,I_予約.顧客CD,M_店舗.店舗名称,I_顧客.会社名,I_顧客.電話番号,I_顧客.氏名 "
	xStr = xStr & "FROM I_予約 INNER JOIN M_受付担当者 "
	xStr = xStr & "ON I_予約.担当者CD = M_受付担当者.担当者CD AND I_予約.店舗CD = M_受付担当者.店舗CD "
	xStr = xStr & "AND I_予約.企業CD = M_受付担当者.企業CD "
	xStr = xStr & "INNER JOIN M_部屋 "
	xStr = xStr & "ON I_予約.企業CD = M_部屋.企業CD AND I_予約.店舗CD = M_部屋.店舗CD "
	xStr = xStr & "AND I_予約.部屋CD = M_部屋.部屋CD "
	xStr = xStr & "INNER JOIN M_店舗 "
	xStr = xStr & "ON I_予約.企業CD = M_店舗.企業CD AND I_予約.店舗CD = M_店舗.店舗CD "
	xStr = xStr & "LEFT JOIN I_顧客 "
	xStr = xStr & "ON I_予約.企業CD = I_顧客.企業CD AND I_予約.顧客CD = I_顧客.顧客CD "
	xStr = xStr & "WHERE I_予約.企業CD = " & agstrKigyoCd & " "
	if agstrTenpoCd <> "0" and agstrTenpoCd <> "" then
		xStr = xStr & "AND I_予約.店舗CD = " & agstrTenpoCd & " "
	end if
	if agstrYoyakuDateFrom <> "0000/00/00" and agstrYoyakuDateFrom <> "" then
		xStr = xStr & "AND I_予約.来店日 >= '" & agstrYoyakuDateFrom & "' "
	end if
	if agstrYoyakuDateTo <> "0000/00/00" and agstrYoyakuDateTo <> "" then
		xStr = xStr & "AND I_予約.来店日 <= '" & agstrYoyakuDateTo & "' "
	end if
	if agstrYoyakuNumFrom <> "0" and agstrYoyakuNumFrom <> "" then
		xStr = xStr & "AND I_予約.予約番号 >= " & agstrYoyakuNumFrom & " "
	end if
	if agstrYoyakuNumTo <> "0" and agstrYoyakuNumTo <> "" then
		xStr = xStr & "AND I_予約.予約番号 <= " & agstrYoyakuNumTo & " "
	end if
	if agstrYoyakuNm <> "" then
		xStr = xStr & "AND I_予約.氏名 like '%" & agstrYoyakuNm & "%' "
	end if
	if agstrYoyakuTel <> "" then
		xStr = xStr & "AND I_予約.電話番号 like '%" & agstrYoyakuTel & "%' "
	end if
	xStr = xStr & "ORDER BY I_予約.店舗CD,I_予約.来店日,I_予約.予約番号"
	
	aglngRecNum = Request("hidRecNum")

	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),HYOUJI_KENSU,aglngRecNum,aglngTotalData,agstrHyojiTbl,false)
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDisplayMsg(1)
		call cfCloseDatabase		'DB接続解除
		exit function
	case SQL_NG
		'エラー
		call asDisplayMsg(99)
		call cfCloseDatabase		'DB接続解除
		exit function
	end select

	'予約テーブルの検索
	redim agstrTableTbl(ubound(agstrHyojiTbl,2),1,29)
	for i=0 to ubound(agstrHyojiTbl,2)
		xStr = "SELECT M_部屋.部屋名称,I_ﾃｰﾌﾞﾙ予約.[ﾃｰﾌﾞﾙ№] FROM I_ﾃｰﾌﾞﾙ予約 "
		xStr = xStr & "INNER JOIN M_部屋 "
		xStr = xStr & "ON I_ﾃｰﾌﾞﾙ予約.企業CD = M_部屋.企業CD AND I_ﾃｰﾌﾞﾙ予約.店舗CD = M_部屋.店舗CD "
		xStr = xStr & "AND I_ﾃｰﾌﾞﾙ予約.部屋CD = M_部屋.部屋CD "
		xStr = xStr & "WHERE I_ﾃｰﾌﾞﾙ予約.企業CD = " & agstrKigyoCd & " "
		xStr = xStr & "AND I_ﾃｰﾌﾞﾙ予約.店舗CD = " & agstrHyojiTbl(0,i) & " "
		xStr = xStr & "AND I_ﾃｰﾌﾞﾙ予約.来店日 = '" & agstrHyojiTbl(1,i) & "' "
		xStr = xStr & "AND (I_ﾃｰﾌﾞﾙ予約.予約番号0900 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号0930 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1000 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1030 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1100 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1130 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1200 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1230 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1300 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1330 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1400 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1430 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1500 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1530 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1600 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1630 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1700 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1730 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1800 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1830 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1900 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1930 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2000 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2030 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2100 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2130 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2200 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2230 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2300 = " &  agstrHyojiTbl(2,i) & " "
		xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2330 = " &  agstrHyojiTbl(2,i) & ") "
		xStr = xStr & "ORDER BY I_ﾃｰﾌﾞﾙ予約.部屋CD,[ﾃｰﾌﾞﾙ№]"
		select case cfMkArraySearchData(xStr,xTemp,apstrTempTbl,false)
		case SQL_SUCCESS
			for j=0 to ubound(apstrTempTbl,2)
				agstrTableTbl(i,0,j) = apstrTempTbl(0,j)
				agstrTableTbl(i,1,j) = apstrTempTbl(1,j)
			next
		case SQL_DATA_NONE
			call asDisplayMsg(2)
			call cfCloseDatabase		'DB接続解除
			exit function
		case SQL_NG
		'エラー
			call asDisplayMsg(99)
			call cfCloseDatabase		'DB接続解除
			exit function
		end select
	next

	call cfCloseDatabase		'DB接続解除
	afGetData = true
End Function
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
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim i
Dim j 
Dim k
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 
//起動時処理
function LoadSyori(){

}
var subWin;
//予約入力起動
function Yoyaku(xTenpoCd,xYoyakuDay,xYoyakuNm){
	var url;
	var option;
	url = '../gif060/default.asp?selTenpoList=' + xTenpoCd + '&hidYoyakuDate=' + xYoyakuDay + '&txtYoyakuNum=' + xYoyakuNm + '&gif090=1'
	option = 'width=770,height=500,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
	
	subWin = window.open(url,'subWindow',option)	
}
function CloseWindow(){
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}
//改ページ
function ChgPage(){
	frmChgPage.submit();
}
//-->
</script>
<body Onload="LoadSyori();">
<%
'ページ判定処理
select case agstrResultFlg
case BUTTON_NONE
'初回検索時,残りデータ無しの処理
case BUTTON_BACK
'最後のページのときの処理
	apblnNextBtn = ""
	apblnBackBtn = "<input type=button value='前のデータ' style='HEIGHT:24px; WIDTH:90px' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;ChgPage();'>"
case BUTTON_BOTH
'途中のページのときの処理
	apblnNextBtn = "<input type=button value='次のデータ' style='HEIGHT:24px; WIDTH:90px' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;ChgPage();'>"
	apblnBackBtn = "<input type=button value='前のデータ' style='HEIGHT:24px; WIDTH:90px' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;ChgPage();'>"
case BUTTON_NEXT
'最初のページのときの処理
	apblnNextBtn = "<input type=button value='次のデータ' style='HEIGHT:24px; WIDTH:90px' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;ChgPage();'>"
	apblnBackBtn = ""
end select
%>
<table width=100% height=100% align=center BORDER="0">
<tr><td align=center valign=top>
<table WIDTH=690px ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
	<tr>
		<td NOWRAP align=right height=20px valign=middle width="90px">
		<%=apblnBackBtn%></td>
		<td align=center>
		<table WIDTH=300px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2>
		<tr>
			<td width=100% height=20px align=center bgcolor=<%=GI_TABLE_TITLE%>>
			<font color=white>件数：</font>
			<font color=white><STRONG><% = aglngTotalData %></STRONG></font>
			<font color=white>件（<% = aglngRecNum/HYOUJI_KENSU+1%> / <% = (aglngTotalData+HYOUJI_KENSU-1)\HYOUJI_KENSU %>ページ）</FONT></td></tr></table></td>
		<td NOWRAP align=left height=20px valign=middle width="300px">
		<%=apblnNextBtn%></td>
		<form action="meisai.asp" method="post" name="frmChgPage" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
		<input type="hidden" name="hidPhase" value="1">
		<input type="hidden" name="selTenpoList" value="<% = agstrTenpoCd %>">
		<input type="hidden" name="hidYoyakuDateFrom" value="<% = agstrYoyakuDateFrom %>">
		<input type="hidden" name="hidYoyakuDateTo" value="<% = agstrYoyakuDateTo %>">
		<input type="hidden" name="txtYoyakuNumFrom" value="<% = agstrYoyakuNumFrom %>">
		<input type="hidden" name="txtYoyakuNumTo" value="<% = agstrYoyakuNumTo %>">
		<input type="hidden" name="txtName" value="<% = agstrYoyakuNm %>">
		<input type="hidden" name="txtTel" value="<% = agstrYoyakuTel %>">
</tr></table>
<table  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<tr HEIGHT="21px" bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<td noWrap width="150px">
	<font color="white">店舗名</font></td>
	<td noWrap width="75px">
	<font color="white">日付</font></td>
	<td noWrap width="60px">
	<font color="white">予約番号</font>
	<td noWrap width="125px">
	<font color="white">部屋-ﾃｰﾌﾞﾙ</font></td>
	<td noWrap width="95px">
	<font color="white">時間</font></td>
	<td noWrap width="35px">
	<font color="white">人数</font></td>
	<td noWrap width="95px">
	<font color="white">電話</font></td>
	<td noWrap width="120px">
	<font color="white">氏名</font></td>
	<td noWrap width="120px">
	<font color="white">会社</font></td>
	<td noWrap width="60px">
	<font color="white">顧客ｺｰﾄﾞ</font></td>
</tr>
<%for i=0 to ubound(agstrHyojiTbl,2)%>
	<tr HEIGHT="21px" bgcolor="<% = GI_TABLE_FIELD %>">
	<td noWrap ALIGN="left">
	<a href="Javascript:Yoyaku('<%= agstrHyojiTbl(0,i) %>','<%= agstrHyojiTbl(1,i) %>','<%= agstrHyojiTbl(2,i) %>');">
	<%= agstrHyojiTbl(16,i) %></a></td>
	<td noWrap ALIGN="center">
	<a href="Javascript:Yoyaku('<%= agstrHyojiTbl(0,i) %>','<%= agstrHyojiTbl(1,i) %>','<%= agstrHyojiTbl(2,i) %>');">
	<%= agstrHyojiTbl(1,i) %></a></td>
	<td noWrap ALIGN="right">
	<a href="Javascript:Yoyaku('<%= agstrHyojiTbl(0,i) %>','<%= agstrHyojiTbl(1,i) %>','<%= agstrHyojiTbl(2,i) %>');">
	<%= agstrHyojiTbl(2,i) %></a></td>
	<td noWrap ALIGN="left"><%
	xTemp = ""
	k = 0
	Do
		xTemp = xTemp & agstrTableTbl(i,0,k) & "-"
		Do
			xTemp = xTemp & agstrTableTbl(i,1,k) & ","
			k = k + 1
			if ubound(agstrTableTbl,3) < k then exit do
		Loop until cstr(agstrTableTbl(i,0,k-1)) <> cstr(agstrTableTbl(i,0,k))
		xTemp = left(xTemp,len(xTemp)-1) & "<br>"
		if ubound(agstrTableTbl,3) < k then exit do
	Loop until cstr(agstrTableTbl(i,0,k)) = ""
	xTemp = left(xTemp,len(xTemp)-4)
	%>
	<%= xTemp %></td>
	<td noWrap ALIGN="center"><%= agstrHyojiTbl(5,i) & "　" & agstrHyojiTbl(6,i)%>時間</td>
	<td noWrap ALIGN="right"><%= agstrHyojiTbl(4,i) %></td>
	<%if cstr(agstrHyojiTbl(14,i)) = "" then
		agstrHyojiTbl(14,i) = agstrHyojiTbl(18,i)
	end if%>
	<td noWrap ALIGN="left"><%= agstrHyojiTbl(14,i) %>　</td>
	<%if cstr(agstrHyojiTbl(13,i)) = "" then
		agstrHyojiTbl(13,i) = agstrHyojiTbl(19,i)
	end if%>
	<td noWrap ALIGN="left"><%= agstrHyojiTbl(13,i) %>　</td>
	<td noWrap ALIGN="left"><%= agstrHyojiTbl(17,i) %>　</td>
	<%if agstrHyojiTbl(15,i) = "0" then
		agstrHyojiTbl(15,i) = "　"
	end if%>
	<td noWrap ALIGN="right"><%= agstrHyojiTbl(15,i) %></td></tr>
<%next%>
</table>
</form>
</td></tr></table>
</body></html>
<%
End Sub
%>

<%
Sub asGoToErrorHTML(apErrorNum)
'************************************************************************
'*  関数名　　: Sub asGoToErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<%=apErrorNum%>"
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>



<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrMsg
Dim apFuncFlg

	apFuncFlg = 0
	
	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "テーブル予約データがありませんでした"
	case 99
		apstrMsg = "処理がタイムアウトになりました。時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GI_StyleSheet %>">
	<script Language="JavaScript">
	<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 
	function CloseWindow(){}
	//--></script></head>
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

