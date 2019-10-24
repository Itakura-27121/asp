<%@ Language=VBScript %><% Option Explicit %>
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
'*  機能概要　　　: 画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************


Dim agintError				'エラーCD
Dim agstrGyosyaCd			'業者CD
Dim agstrKigyoCd			'企業CD
Dim agstrHyojiTbl()			'表示用配列
Dim xTemp					'Temp変数
Dim i						'カウンタ
Dim j						'カウンタ
Dim k						'カウンタ
Dim agintHyojiKensu			'1ページの最大表示件数
Dim agstrHyojiResult		'改ページ判断フラグ
Dim aglngRecNum				'ページのレコードナンバー
Dim aglngRecCnt				'検索結果データ総数
Dim agblnChkHacchujimeFlg	'発注締時間正規性チェックフラグ

'メイン
call asMain
%>

<%	
Sub asMain()

	'null.aspを同時呼出するとエラーが起こる場合があるのでnull.aspを使用しない
	if Request("firstflg") = "1" then%>
		<HTML><HEAD>
		<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
		<SCRIPT Language="JavaScript">
		<!--
		history.forward();
		-->
		</SCRIPT></HEAD><BODY></BODY></HTML><%
		exit sub
	end if
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrGyosyaCd = Session("wk_ComCD")					'業者CD
	agstrKigyoCd = Request("hidKigyoCd")				'企業CD
	agintError = 0										'エラーコード(初期化)
	agintHyojiKensu = Request("hidHyojiKensu")			'1ページの最大表示件数
	aglngRecNum = Request("hidRecNum")					'ページのレコードナンバー
	agblnChkHacchujimeFlg = false
	select case Request("hidPhase")
	case "1"
	'データ更新
		'データ更新
		if afDataKoushin = false then 
			if agintError <> 0 then
				'エラー
				call asErrorHTML
				exit sub
			end if
			exit sub
		end if
		call asKoushinHTML(2,"")
		exit sub
	case "2"
	'データ更新後改ページ
		'データ更新
		if afDataKoushin = false then 
			if agintError <> 0 then
				'エラー
				call asErrorHTML
				exit sub
			end if
			exit sub
		end if
		if agblnChkHacchujimeFlg = true then
		'M_企業の発注締時間に存在しないデータがあるので対象データを削除したメッセージを出力
			call asKoushinHTML(4,"")
			exit sub
		end if
	case else
	'検索初回時
		
	end select
	'表示データ取得
	if afGetData = false then 
		'エラー
		call asErrorHTML
		exit sub
	end if
	'HTML出力
	call asMakeHTML	
End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************

	afGetData = false
	
	xStr = "SELECT 発注日,発注締時間 "
	xStr = xStr & "FROM M_発注締時間 "
	xStr = xStr & "WHERE 仕入先CD = " & agstrGyosyaCd & " "
	xStr = xStr & "AND 企業CD = " & agstrKigyoCd & " AND 発注曜日 = 0 "
	xStr = xStr & "ORDER BY 発注日"
	
	agstrHyojiResult = cfMkSearchTbl(xStr,Request("hidPageHoukou"),agintHyojiKensu,aglngRecNum,aglngRecCnt,agstrHyojiTbl,true)
	select case agstrHyojiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		'テーブルのタイトルだけ表示する
	case SQL_NG
	'エラー
		agintError = 97
		exit function
	end select

	afGetData = true
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xTempYoubi

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraUpdate.location.href="update.asp?hidKigyoCd=<%=agstrKigyoCd%>";
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
//修正
function DataSyusei(xNo,xDate,xHacchujime,xBtnFlg)
{
	parent.fraUpdate.location.href="update.asp?hidNo=" + xNo + "&hidKigyoCd=<%=agstrKigyoCd%>&hidDate=" + xDate + "&hidHacchujime=" + xHacchujime + "&hidPhase=1&hidBtnFlg=" + xBtnFlg;
}
//移動前チェック
function ChkKoushin()
{	
	if (parent.fraTitle.KakuninFlg==true){
		if (confirm("編集されています。更新しますか？")==false){
			//更新なしで改ページ
			parent.fraTitle.KakuninFlg=false;
			return true;
		}
		frmKoushin.hidPhase.value = 2;
		parent.fraTitle.KakuninFlg=false
		parent.fraMeisai_Top.PassTime();
		return true;
	}
	return true;
}
-->
</script>
</head>
<body OnLoad="CommandRedrawKoushinOK();">
<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai"><!--データ更新フォーム-->
<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td NOWRAP align="center" valign="top">
<%
	'改ページボタン表示判別
	select case agstrHyojiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'テーブルのタイトルだけ表示
		%>
		<input type="hidden" name="hidPageHoukou" value="0">
		<table align="center" border="0" cellPadding="0" cellSpacing="1" width="500px"><tr>
		<td width="100px">　</td>
		<td NOWRAP align="center">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px"><tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
			<font color="white">件数：</font>
			<font color="white"><strong>0</strong></font>
			<font color="white">
			件（1 / 1ページ）
			</font></td></tr></table>
		</td>	
		<td width="100px">　</td></tr>
		</table>
		<%
	case BUTTON_NONE
	'ボタン無し
		%>
		<input type="hidden" name="hidPageHoukou" value="0">
		<table align="center" border="0" cellPadding="0" cellSpacing="1" width="500px"><tr>
		<td width="100px">　</td>
		<td NOWRAP align="center">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px"><tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngRecCnt %></strong></font>
			<font color="white">
			件（<% = clng(aglngRecNum)/clng(agintHyojiKensu)+1%> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
			</font></td></tr></table>
		</td>	
		<td width="100px">　</td></tr>
		</table>
		<%
	case BUTTON_NEXT
	'次へボタン
		%>
		<input type="hidden" name="hidPageHoukou" value="1">
		<!-- ボタン表示(前へボタン使用不可) -->
		<table align="center" border="0" cellPadding="0" cellSpacing="1" width="500px"><tr>
		<td width="100px">　</td>
		<td NOWRAP align="center">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px"><tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngRecCnt %></strong></font>
			<font color="white">
			件（<% = clng(aglngRecNum)/clng(agintHyojiKensu)+1%> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
			</font></td></tr></table>
		</td>	
		<td width="100px" align="center"><input type="button" value="次のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 80px" onclick="if(ChkKoushin()){frmKoushin.submit();}"></td></tr>
		</table>
		<%
	case BUTTON_BACK
	'前へボタン
		%>
		<input type="hidden" name="hidPageHoukou" value="2">
		<!-- ボタン表示(次へボタン使用不可) -->
		<table align="center" border="0" cellPadding="0" cellSpacing="1" width="500px"><tr>
		<td width="100px" align="center"><input type="button" value="前のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 80px" onclick="if(ChkKoushin()){frmKoushin.submit();}"></td>
		<td NOWRAP align="center">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px"><tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngRecCnt %></strong></font>
			<font color="white">
			件（<% = clng(aglngRecNum)/clng(agintHyojiKensu)+1%> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
			</font></td></tr></table>
		</td>	
		<td width="100px">　</td></tr>
		</table>
		<%
	case BUTTON_BOTH
	'両ボタン
		%>
		<input type="hidden" name="hidPageHoukou">
		<!-- ボタン表示(ボタン全使用可) -->
		<table align="center" border="0" cellPadding="0" cellSpacing="1" width="500px"><tr>
		<td width="100px" align="center"><input type="button" value="前のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 80px" onclick="if(ChkKoushin()){frmKoushin.hidPageHoukou.value=2;
			frmKoushin.submit();}"></td>
		<td NOWRAP align="center">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px"><tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngRecCnt %></strong></font>
			<font color="white">
			件（<% = clng(aglngRecNum)/clng(agintHyojiKensu)+1%> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
			</font></td></tr></table>
		</td>	
		<td width="100px" align="center"><input type="button" value="次のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 80px" onclick="if(ChkKoushin()){frmKoushin.hidPageHoukou.value=1;
			frmKoushin.submit();}"></td></tr>
		</table>
		<%
	end select
%>
<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"><tr>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="270px" height="20px" align="center">
	<font color="white">発注日</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px" height="20px" align="center">
	<font color="white">発注締時間</font></td></tr>
<%if agstrHyojiResult<>SQL_DATA_NONE and agstrHyojiResult<>SQL_DATA_DEL then
'表示するデータがある場合
for i=0 to ubound(agstrHyojiTbl,2)%>
	<tr id="trGyo<%=i%>" bgcolor="<% = MASTER_TABLE_FIELD %>">
	<td height="20px" width="270px" align="center">
	<a HREF="javascript:DataSyusei('<%=i%>',frmKoushin.hidDate<%=i%>.value,frmKoushin.hidHacchujime<%=i%>.value,
	frmKoushin.hidKoushin<%=i%>.value);"><%
	xTempYoubi = "(" & weekdayname(weekday(agstrHyojiTbl(0,i)),true) & ")"
	xTemp = left(agstrHyojiTbl(0,i),4) & "年" & mid(agstrHyojiTbl(0,i),6,2) & "月" & right(agstrHyojiTbl(0,i),2) & "日"
	%>
	<font id="idDate<%=i%>"><% = xTemp & xTempYoubi%></font></a></td>
	<td height="20px" align="center">
	<font id="idHacchujime<%=i%>"><% = agstrHyojiTbl(1,i) %></font></td></tr>
	<%next
	end if%>
	</table>
	<div id="divTouroku"></div>
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidGyosyaCd" value="<% = agstrGyosyaCd %>">
	<input type="hidden" name="hidKigyoCd" value="<% = agstrKigyoCd %>">
	<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
	<input type="hidden" name="hidHyojiKensu" value="<% = agintHyojiKensu %>">
	<input type="hidden" name="hidSunday">
	<input type="hidden" name="hidMonday">
	<input type="hidden" name="hidTuesday">
	<input type="hidden" name="hidWednesday">
	<input type="hidden" name="hidThursday">
	<input type="hidden" name="hidFriday">
	<input type="hidden" name="hidSaturday">
	<input type="hidden" name="hidKitei">
	<div id="divhidTouroku"></div>
	<%if agstrHyojiResult<>SQL_DATA_NONE and agstrHyojiResult<>SQL_DATA_DEL then
	'表示するデータがある場合%>
	<input type="hidden" name="hidKensu" value="<% = i %>">
	<%for i=0 to ubound(agstrHyojiTbl,2)%>
	<input type="hidden" name="hidKoushin<%=i%>" value="0">
	<input type="hidden" name="hidDate<%=i%>" value="<% = agstrHyojiTbl(0,i) %>">
	<input type="hidden" name="hidHacchujime<%=i%>" value="<% = agstrHyojiTbl(1,i) %>">
<%next
end if%>
</form>
</table>
</td></tr></table>
</body>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化

//新規登録データ配列宣言
var DateArr = new Array();				//日付
var HacchujimeArr = new Array();		//発注締時間
var Html = new Array();					//HTML文
var KoushinFlg = new Array();			//更新ﾌﾗｸﾞ
var GyoNo = new Array();				//行番号
var Idx = -1;							//配列用インデックス
var xTempArr = new Array();
var xTemp='';

//行新規登録
function GyoTouroku(xDate,xHacchujime){
	//データ格納
	Idx = Idx + 1;
	DateArr[Idx] = xDate;
	HacchujimeArr[Idx] = xHacchujime;
	GyoNo[Idx] = 100 * (1+Idx);
	KoushinFlg[Idx] = 1;
	
	xTempArr = DateArr[Idx].split("/");
	xTemp = xTempArr[0] + '年' + xTempArr[1] + '月' + xTempArr[2] + '日';
	xDate = new Date(DateArr[Idx]);
	xTemp = xTemp + '(' + YoubiName(xDate.getDay()) + ')';
	Html[Idx] = '<tr bgcolor=<% = MASTER_TABLE_FIELD %>><td width=270px height=20px align=center>'
	Html[Idx] = Html[Idx] + '<A HREF=javascript:DataSyusei("' + GyoNo[Idx] + '","' + DateArr[Idx] + '","'
	Html[Idx] = Html[Idx] + HacchujimeArr[Idx] + '",1);>' + xTemp + '</A></td>'
	Html[Idx] = Html[Idx] + '<td width=100px height=20px align=center>' + HacchujimeArr[Idx] + '</td></tr>'

	//HTML作成
	HtmlSakusei();
	return;
}
//行新規登録修正
function GyoTourokuSyusei(xGyoNo,xDate,xHacchujime){
	var i;
	for(i=0; i<Idx+1; i++){
		if(xGyoNo == GyoNo[i]){
			//データ修正
			DateArr[i] = xDate;
			HacchujimeArr[i] = xHacchujime;
			KoushinFlg[i] = 1;
			
			xTempArr = DateArr[Idx].split("/");
			xTemp = xTempArr[0] + '年' + xTempArr[1] + '月' + xTempArr[2] + '日';
			xDate = new Date(DateArr[Idx]);
			xTemp = xTemp + '(' + YoubiName(xDate.getDay()) + ')';
			Html[i] = '<tr bgcolor=<% = MASTER_TABLE_FIELD %>><td width=270px height=20px align=center>'
			Html[i] = Html[i] + '<A HREF=javascript:DataSyusei("' + GyoNo[i] + '","' + DateArr[i] + '","'
			Html[i] = Html[i] + HacchujimeArr[i] + '",1);>' + xTemp + '</A></td>'
			Html[i] = Html[i] + '<td width=100px height=20px align=center>' + HacchujimeArr[i] + '</td></tr>'
			//HTML作成
			HtmlSakusei();
			return;}
	}
}
//新規登録行削除
function TourokuSakujo(xGyoNo){
	var i;
	for(i=0; i<Idx+1; i++){
		if(xGyoNo == GyoNo[i]){
			xTempArr = DateArr[Idx].split("/");
			xTemp = xTempArr[0] + '年' + xTempArr[1] + '月' + xTempArr[2] + '日';
			xDate = new Date(DateArr[Idx]);
			xTemp = xTemp + '(' + YoubiName(xDate.getDay()) + ')';
			Html[i] = '<tr bgcolor=Gray><td width=270px height=20px align=center>'
			Html[i] = Html[i] + '<A HREF=javascript:DataSyusei("' + GyoNo[i] + '","' + DateArr[i] + '","'
			Html[i] = Html[i] + HacchujimeArr[i] + '",2);>' + xTemp + '</A></td>'
			Html[i] = Html[i] + '<td width=100px height=20px align=center>' + HacchujimeArr[i] + '</td></tr>'
			KoushinFlg[i] = 2;
			//HTML作成
			HtmlSakusei();
			return;}
	}
	
}
//HTML作成
function HtmlSakusei(){
	var htmlhead;
	var htmlstr;
	var i;
	htmlhead = '<table BORDER=1 CELLSPACING=1 CELLPADDING=1 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> ';
	htmlhead = htmlhead + 'bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>';
	htmlstr = ""
	for(i=0; i<Idx+1; i++){
		htmlstr = htmlstr + Html[i]
	}
	htmlstr = htmlhead + htmlstr + '</table>'
	divTouroku.innerHTML= htmlstr;
	htmlstr = ""
	for(i=0; i<Idx+1; i++){
		htmlstr = htmlstr + '<input type=hidden name=hidDate' + GyoNo[i] + ' value=' + DateArr[i] + '>'
		htmlstr = htmlstr + '<input type=hidden name=hidHacchujime' + GyoNo[i] + ' value=' + HacchujimeArr[i] + '>'
		htmlstr = htmlstr + '<input type=hidden name=hidKoushin' + GyoNo[i] + ' value=' + KoushinFlg[i] + '>'
	}
	htmlstr = htmlstr + '<input type=hidden name=hidTourokuKensu value=' + Idx + '>'
	divhidTouroku.innerHTML= htmlstr;
}
//新規登録データ重複チェック
function JufukuChk(xDate,xDefDate){
	var i;
	if (xDate == xDefDate){
		return true;}
	for(i=0; i<Idx+1; i++){
		if (xDate == DateArr[i]){
			return false;}
	}
	return true;
}
function YoubiName(xNum){
	switch(xNum){
	case 0:return('日');break;
	case 1:return('月');break;
	case 2:return('火');break;
	case 3:return('水');break;
	case 4:return('木');break;
	case 5:return('金');break;
	case 6:return('土');break;
	default:return('　');break;
	}
}
-->
</script>
</html>
<%	
End sub
%>

<%
function afDataKoushin()
'************************************************************************
'*  関数名　　: function afDataKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim apintKensu			'更新データ数
dim apstrKoushinTime	'更新時間
dim aplngRecCnt			'更新件数
dim apstrWhatday(6)		'曜日配列
dim apstrChkTbl()		'発注締時間チェック配列

	afDataKoushin = false
	
	'データ登録＆更新
	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		exit function
	end if
	
	on error resume next
	
'	xStr = "SELECT 発注締時間1,発注締時間2,発注締時間3,発注締時間4 FROM M_企業 "
'	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd 
'	select case cfMkArraySearchData(xStr,xTemp,apstrChkTbl,false)	
'	case SQL_DATA_NONE
'		agintError = 95
'		exit function
'	case SQL_NG
	'エラー
'		agintError = 99
'		exit function
'	end select
	
	'トランザクション開始
	objConn.BeginTrans
	
	'更新時間取得
	apstrKoushinTime = cfSetDatetime()
	
	'曜日データを登録
	xStr = "DELETE FROM M_発注締時間 WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 仕入先CD = " & agstrGyosyaCd & " "
	xStr = xStr & "AND 発注曜日 <> 0" 
	objConn.execute xStr,aplngRecCnt
	'エラーチェック
	if err <> 0 then
		objConn.RollbackTrans
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call cfCloseDatabase	'DB接続解除
		call asKoushinHTML(1,"")
		exit function
	else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	apstrWhatday(0) = "hidSunday"
	apstrWhatday(1) = "hidMonday"
	apstrWhatday(2) = "hidTuesday"
	apstrWhatday(3) = "hidWednesday"
	apstrWhatday(4) = "hidThursday"
	apstrWhatday(5) = "hidFriday"
	apstrWhatday(6) = "hidSaturday"
	for i=0 to 6
		if Request(apstrWhatday(i)) <> "" then
			xStr = "INSERT INTO M_発注締時間(企業CD,仕入先CD,発注曜日,発注日,発注締時間,ﾕｰｻﾞID,更新日付) VALUES("
			xStr = xStr & agstrKigyoCd & "," & agstrGyosyaCd & "," & i+1 & ",'9999/99/99','"
			xStr = xStr & Request(apstrWhatday(i)) & "','"
			xStr = xStr & Session("LogonID") & "','" & apstrKoushinTime & "')"
			objConn.execute xStr,aplngRecCnt
		end if
		'エラーチェック
		if err <> 0 then
			objConn.RollbackTrans
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call cfCloseDatabase	'DB接続解除
			call asKoushinHTML(1,"")
			exit function
		else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	next
	
	'日付データを登録
	'更新分
	apintKensu = Request("hidKensu")
	if cstr(apintKensu) <> "" then
		for i=0 to cint(apintKensu) - 1	
			select case Request("hidKoushin" & i)
			case "0"
			'更新
				'発注締時間がM_企業に存在するかチェック
				xTemp = Request("hidHacchujime" & i)
'				for j=0 to 3
'					if cstr(xTemp) = cstr(apstrChkTbl(j,0)) then
						xStr = "UPDATE M_発注締時間 SET "
						xStr = xStr & "発注締時間 = '" & xTemp & "',"
						xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID") & "',"
						xStr = xStr & "更新日付 = '" & apstrKoushinTime & "' "
						xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " AND 仕入先CD = '" & agstrGyosyaCd & "' "
						xStr = xStr & "AND 発注曜日 = 0 "
						xStr = xStr & "AND 発注日 = '" & Request("hidDate" & i) & "' "
'						exit for
'					end if
'					if j=3 then
					'M_企業の発注締時間に存在しないデータは削除
'						agblnChkHacchujimeFlg = true
'						xStr = "DELETE FROM M_発注締時間 WHERE 企業CD = " & agstrKigyoCd & " "
'						xStr = xStr & "AND 仕入先CD = " & agstrGyosyaCd & " "
'						xStr = xStr & "AND 発注曜日 = 0 " 
'						xStr = xStr & "AND 発注締時間 = '" & xTemp & "' "
'					end if
'				next
			case "2"
			'削除
				xStr = "DELETE FROM M_発注締時間 WHERE 企業CD = " & agstrKigyoCd & " "
				xStr = xStr & "AND 仕入先CD = " & agstrGyosyaCd & " "
				xStr = xStr & "AND 発注曜日 = 0 " 
				xStr = xStr & "AND 発注日 = '" & Request("hidDate" & i) & "' "
			end select
			objConn.execute xStr,aplngRecCnt
			'エラーチェック
			if err <> 0 then
				objConn.RollbackTrans
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call cfCloseDatabase	'DB接続解除
				call asKoushinHTML(1,"")
				exit function
			else
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		next
	end if
	'新規登録分
	apintKensu = Request("hidTourokuKensu")
	if cstr(apintKensu) <> "-1" or cstr(apintKensu) <> "" then
		for i=100 to (apintKensu+1)*100 step 100
			select case Request("hidKoushin" & i)
			case "1"
			'登録
				'M_発注締時間をチェック(他ユーザからの同時期登録確認)
				xStr = "SELECT 企業CD FROM M_発注締時間 "
				xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " AND 仕入先CD = " & agstrGyosyaCd & " "
				xStr = xStr & "AND 発注曜日 = 0 " 
				xStr = xStr & "AND 発注日 = '" & Request("hidDate" & i) & "' "
				select case cfGetSearchData(xStr,xTemp,false)
				case SQL_SUCCESS
					objConn.RollbackTrans
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call cfCloseDatabase	'DB接続解除
					call asKoushinHTML(3,"")
					exit function
				case SQL_NG
				'エラー
					objConn.RollbackTrans
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call cfCloseDatabase	'DB接続解除
					agintError = 99
					exit function
				end select
				
				xStr = "INSERT INTO M_発注締時間(企業CD,仕入先CD,発注曜日,発注日,発注締時間,ﾕｰｻﾞID,更新日付) VALUES("
				xStr = xStr & agstrKigyoCd & "," & agstrGyosyaCd & ",0,'"
				xStr = xStr & Request("hidDate" & i) & "','" & Request("hidHacchujime" & i) & "','"
				xStr = xStr & Session("LogonID") & "','" & apstrKoushinTime & "')"
				objConn.execute xStr,aplngRecCnt
				'エラーチェック
				if err <> 0 then
					objConn.RollbackTrans
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call cfCloseDatabase	'DB接続解除
					call asKoushinHTML(1,"")
					exit function
				else
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
			case "2"
			'削除
			end select
		next
	end if
	
	xStr = "UPDATE M_企業仕入先 SET "
	xStr = xStr & "発注締時間 = '" & Request("hidKitei") & "',"
	xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID") & "',"
	xStr = xStr & "更新日付 = '" & apstrKoushinTime & "' "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " AND 仕入先CD = '" & agstrGyosyaCd & "' "
	objConn.execute xStr,aplngRecCnt
	'エラーチェック
	if err <> 0 then
		objConn.RollbackTrans
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call cfCloseDatabase	'DB接続解除
		call asKoushinHTML(1,"")
		exit function
	else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	objConn.CommitTrans
	call cfCloseDatabase	'DB接続解除

	afDataKoushin = true
End function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
Sub asKoushinHTML(apintErr,apstrShime)
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新不可HTML文作成
'*  引数　　　: apintErr HTML選択コード, apstrShime 締時刻
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp"
	parent.fraMeisai_Top.location.href="../null.asp"
	parent.fraUpdate.location.href="../null.asp"
}
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<%
select case apintErr 
case 1
'更新失敗
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>更新に失敗しました<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 2
'更新正常終了
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>更新が終了しました<br></strong></font><%
	if agblnChkHacchujimeFlg = true then%>
		<font color="red" ><strong>(企業に存在しない発注締時間データが存在したので削除されました)</strong></font><%
	end if%>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 3
'新規登録がすでにされていた時
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>他ユーザにより新規データがすでに登録されていました<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 4
'発注締時間データ正規性エラー
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>企業に存在しない発注締時間データが存在したので削除されました。<br>
	もう一度検索からやり直してください</strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 99
'表示データ無し
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="90%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red"><strong>検索データはありませんでした<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
end select
End Sub
%>