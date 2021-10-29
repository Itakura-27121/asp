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
'*  ファイル名　  : syosai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 詳細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ by 吉村
'************************************************************************	
	Const MAXTUIKA = 4			'新規追加ﾒﾆｭｰ最大数(0含む)
	
	Dim agintPhase				'フェイズ
	Dim agstrKigyoCd			'企業コード
	Dim agstrTenpoCd			'店舗CD
	Dim agstrYoyakuDate			'予約日付
	Dim agstrYoyakuNum			'予約番号
	Dim agstrHyojiTbl()
	Dim agstrTableTbl()
	
	Dim xTemp
	
	'メイン
	call asMain
	
sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub


	agintPhase = Request("hidPhase")				'フェイズ
	agstrKigyoCd = Session("wk_ComCD")				'企業コード
	agstrTenpoCd = Request("selTenpoList")			'店舗CD
	agstrYoyakuDate = Request("hidYoyakuDate")		'予約日付
	agstrYoyakuNum = Request("txtYoyakuNum")		'予約番号
	if cstr(agstrYoyakuNum) = "" then
		agstrYoyakuNum = "NONE"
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

	afGetData = false

	xStr = "SELECT M_受付担当者.氏名,I_予約.人数,I_予約.来店時間,I_予約.利用時間,"
	xStr = xStr & "I_予約.部屋CD,M_部屋.部屋名称,I_予約.[ﾃｰﾌﾞﾙ№],I_予約.予算,I_予約.予算確定,I_予約.ｺﾒﾝﾄ,"
	xStr = xStr & "I_予約.氏名,I_予約.電話番号,I_予約.顧客CD "
	xStr = xStr & "FROM I_予約 INNER JOIN M_受付担当者 "
	xStr = xStr & "ON I_予約.担当者CD = M_受付担当者.担当者CD AND I_予約.店舗CD = M_受付担当者.店舗CD "
	xStr = xStr & "AND I_予約.企業CD = M_受付担当者.企業CD "
	xStr = xStr & "INNER JOIN M_部屋 "
	xStr = xStr & "ON I_予約.企業CD = M_部屋.企業CD AND I_予約.店舗CD = M_部屋.店舗CD "
	xStr = xStr & "AND I_予約.部屋CD = M_部屋.部屋CD "
	xStr = xStr & "WHERE I_予約.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND I_予約.店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND I_予約.来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND I_予約.予約番号 = " & agstrYoyakuNum & " "
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,true)
	case SQL_SUCCESS

	case SQL_DATA_NONE
		call asGoToErrorHTML(2)
		exit function
	case SQL_NG
	'エラー
		call asGoToErrorHTML(99)
		exit function
	end select

	xStr = "SELECT M_部屋.部屋名称,I_ﾃｰﾌﾞﾙ予約.[ﾃｰﾌﾞﾙ№] FROM I_ﾃｰﾌﾞﾙ予約 "
	xStr = xStr & "INNER JOIN M_部屋 "
	xStr = xStr & "ON I_ﾃｰﾌﾞﾙ予約.企業CD = M_部屋.企業CD AND I_ﾃｰﾌﾞﾙ予約.店舗CD = M_部屋.店舗CD "
	xStr = xStr & "AND I_ﾃｰﾌﾞﾙ予約.部屋CD = M_部屋.部屋CD "
	xStr = xStr & "WHERE I_ﾃｰﾌﾞﾙ予約.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND I_ﾃｰﾌﾞﾙ予約.店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND I_ﾃｰﾌﾞﾙ予約.来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND (I_ﾃｰﾌﾞﾙ予約.予約番号0900 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号0930 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1000 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1030 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1100 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1130 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1200 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1230 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1300 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1330 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1400 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1430 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1500 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1530 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1600 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1630 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1700 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1730 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1800 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1830 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1900 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号1930 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2000 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2030 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2100 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2130 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2200 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2230 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2300 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_ﾃｰﾌﾞﾙ予約.予約番号2330 = " &  agstrYoyakuNum & ") "
	xStr = xStr & "ORDER BY I_ﾃｰﾌﾞﾙ予約.部屋CD,[ﾃｰﾌﾞﾙ№]"
	select case cfMkArraySearchData(xStr,xTemp,agstrTableTbl,true)
	case SQL_SUCCESS

	case SQL_DATA_NONE
		call asGoToErrorHTML(3)
		exit function
	case SQL_NG
	'エラー
		call asGoToErrorHTML(99)
		exit function
	end select
	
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
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ by 吉村
'************************************************************************
Dim i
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
	//明細画面起動
	parent.fraMeisai.location.href = "meisai.asp?selTenpoList=<%=agstrTenpoCd%>&hidYoyakuDate=<%=agstrYoyakuDate%>&txtYoyakuNum=<%=agstrYoyakuNum%>"
}
//更新
function MenuTouroku(){
	if(parent.fraMeisai.ChkTouroku()==false){return false;}
	if (confirm("更新しますか？")==false){return false;}
	parent.fraMeisai.frmChgPage.hidPhase.value = 1;
	parent.fraMeisai.frmChgPage.hidKensakuHoukou.value = 1;
	parent.fraTitle.KakuninFlg=false;
	parent.fraMeisai.frmChgPage.submit();
}
//登録終了後処理
function EndSyosai(){
	frmKoushin.BtnShinki.disabled = true;
	frmKoushin.BtnTouroku.disabled = true;
	Gokei.innerText = "　";
}
var subWinMenu;
//ﾒﾆｭｰ検索画面呼び出し
function asOpenSubWin(apbolNew,apstrProc){
	var url;
	var option;
	
	//追加数最大チェック
	if (xTuikaIdx >= <%=MAXTUIKA%>){
		alert("これ以上の新規追加はできません。改ページまたは更新後にもう一度行ってください　");
		return false;}
	url = parent.fraMeisai.frmChgPage.hidWkDate.value;
	url = 'subwin/menu_search.asp?agstrWkID=<%=SESSION.SessionID%>&agstrWkDate=' + url + '&selTenpoList=<%=agstrTenpoCd%>&cgbolNew=' + apbolNew + '&cgstrProc=' + apstrProc;
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
	
	subWinMenu = window.open(url,'subWinMenu',option)	
}
function CloseWindow(){
	if (subWinMenu==null){
		return true;
	}
	if (subWinMenu.closed){
		return true;
	}else{
		subWinMenu.close();
	}
}
//ﾒﾆｭｰ追加処理
var xTuikaIdx=-1;
var gTuikaMenuBumonCd = new Array();
var gTuikaMenuCd = new Array();
var gTuikaMenuNm = new Array();
var gTuikaTanka = new Array();
var gTuikaTankaNm = new Array();
var gTuikaSuryo = new Array();

function MenuTuika(xMenuCd,xMenuNm,xTanka,xTankaNm,xMenuBumonCd){
var xHTML="";
var i;
	//重複チェック
	for (i=0; i<=xTuikaIdx; i++){
		if(gTuikaMenuCd[i]==xMenuCd && gTuikaMenuBumonCd[i]==xMenuBumonCd){
			alert("このメニューはすでに追加済です　");
			return false;}
	}
	parent.fraTitle.KakuninFlg=true;
	xTuikaIdx = xTuikaIdx + 1;
	gTuikaMenuBumonCd[xTuikaIdx] = xMenuBumonCd;
	gTuikaMenuCd[xTuikaIdx] = xMenuCd;
	gTuikaMenuNm[xTuikaIdx] = xMenuNm;
	gTuikaTanka[xTuikaIdx] = xTanka;
	gTuikaTankaNm[xTuikaIdx] = xTankaNm;
	gTuikaSuryo[xTuikaIdx] = 0;
	
	for (i=0; i<=xTuikaIdx; i++){
		xHTML = xHTML + '<table WIDTH=470px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=0 '
		xHTML = xHTML + 'bordercolor=<% = GI_TABLE_BORDERCOLOR %> bordercolordark=<% = GI_TABLE_BORDERCOLORDARK %> '
		xHTML = xHTML + 'bordercolorlight=<% = GI_TABLE_BORDERCOLORLIGHT %>>'
		xHTML = xHTML + '<tr HEIGHT=24px bgcolor=<% = GI_TABLE_FIELD %>>'
		xHTML = xHTML + '<td noWrap width=230px ALIGN=left>' + gTuikaMenuNm[i] + '</td>'
		xHTML = xHTML + '<td noWrap width=70px><input name=txtTuikaSuryo' + i + ' style="HEIGHT:20px; WIDTH:70px; text-align:right"'
		xHTML = xHTML + 'maxlength=8 value=' + gTuikaSuryo[i] + ' onChange=TuikaKingakuKeisan(' + i + ');parent.fraTitle.KakuninFlg=true;></td>'
		xHTML = xHTML + '<td noWrap width=70px ALIGN=right>' + gTuikaTankaNm[i] + '</td>'
		xHTML = xHTML + '<td noWrap width=100px ALIGN=right><font id=TuikaKingaku' + i + '>0</font></td>'
		xHTML = xHTML + '<input type=hidden name=hidTuikaMenuBumonCd' + i + ' value=' + gTuikaMenuBumonCd[i] + '>'
		xHTML = xHTML + '<input type=hidden name=hidTuikaMenuCd' + i + ' value=' + gTuikaMenuCd[i] + '>'
		xHTML = xHTML + '<input type=hidden name=hidTuikaTanka' + i + ' value=' + gTuikaTanka[i] + '>'
		xHTML = xHTML + '<input type=hidden name=hidTuikaMenuNm' + i + ' value="' + gTuikaMenuNm[i] + '"></tr></table>'
	}				
	parent.fraMeisai.AddMenu.innerHTML = xHTML;
	parent.fraMeisai.frmChgPage.hidTuikaKensu.value = xTuikaIdx;
	for (i=0; i<xTuikaIdx; i++){
		parent.fraMeisai.TuikaKingakuKeisan(i);}
}
//-->
</script>
<body Onload="LoadSyori();">
<table WIDTH="235px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai" onsubmit="return false">
<input type="hidden" name="hidYoyakuDate">
<tr HEIGHT="22px">
	<td noWrap width="65px" bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">受付担当</font></td>
	<td noWrap width="170px" bgcolor="<% = GI_TABLE_FIELD %>">
	<% = agstrHyojiTbl(0,0) %>
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">人数</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	<% = agstrHyojiTbl(1,0) %>人
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">時間</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	<% = left(agstrHyojiTbl(2,0),2) %>時<% = right(agstrHyojiTbl(2,0),2) %>分～　
	<% = agstrHyojiTbl(3,0) %>時間
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">テーブル</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	<%xTemp = agstrTableTbl(0,0) & "-" & agstrTableTbl(1,0)
	for i=1 to ubound(agstrTableTbl,2)
		if agstrTableTbl(0,i) <> agstrTableTbl(0,i-1) then%>
			<% = xTemp %><br>
			<%xTemp = agstrTableTbl(0,i) & "-" & agstrTableTbl(1,i)
		else
			xTemp = xTemp & "," & agstrTableTbl(1,i)
		end if
	next%>
	<% = xTemp %>
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">予約区分</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">	
	団体
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">予算金額</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">	
	<% = agstrHyojiTbl(7,0) %>円/人　
	<%if cstr(agstrHyojiTbl(8,0)) = "0" then%>
		前後
	<%else%>
		確定
	<%end if%>
	</td></tr>
<tr HEIGHT="40px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">コメント</font></td>
	<td bgcolor="<% = GI_TABLE_FIELD %>" wrap>		
	<%= agstrHyojiTbl(9,0) %>　
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">ご予約名</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	<%= agstrHyojiTbl(10,0) %>　
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">電話番号</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">			
	<%= agstrHyojiTbl(11,0) %>　
	</td></tr>
</table><br>
<table WIDTH="235px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr><td ALIGN="center">
	<input type="button" name="BtnShinki" value="新規ﾒﾆｭｰ追加" style="HEIGHT: 25px; WIDTH: 100px" disabled
		onclick="asOpenSubWin(true,'parent.opener.MenuTuika(xMenuCd,xMenuNm,xTanka,xTankaNm,xMenuBumonCd)');">
	<input type="button" name="BtnTouroku" value="更新" style="HEIGHT: 25px; WIDTH: 100px" disabled
		onclick="MenuTouroku();">
</td></tr></table><br>
<table WIDTH="235px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
<tr HEIGHT="22px">
	<td WIDTH="100px" bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">現在の合計金額</font></td>
	<td WIDTH="135px" ALIGN="right" bgcolor="<% = GI_TABLE_FIELD %>">
	<font id="Gokei">　</font></td></tr>
</table>
</form>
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

