<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 表画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
Dim agstrPhase				'フェイズ
Dim agintError				'エラーCD
Dim agstrGyosyaCd			'業者CD
Dim agstrKigyoCd			'企業CD
Dim agstrDefKigyoCd			'初期表示企業CD
Dim agstrDefKigyoNm			'初期表示企業名
Dim agstrDefYoubi			'初期表示曜日
Dim agstrDefDate			'初期表示日付
Dim agstrDefHacchujime		'初期表示発注締
Dim agstrKigyoTbl()			'企業表示用配列
Dim agstrSyuseiNo			'修正行
Dim xTemp					'Temp変数
Dim xTempTbl()				'Tempﾃｰﾌﾞﾙ
Dim i						'カウンタ
Dim j						'カウンタ
Dim k						'カウンタ

'メイン
call asMain
%>

<%	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrGyosyaCd = Session("wk_ComCD")					'業者CD
	agstrKigyoCd = Request("hidKigyoCd")				'企業CD
	agintError = 0										'エラーコード(初期化)
	agstrPhase = Request("hidPhase")

	'既定発注締時間取得
	xStr = "SELECT 発注締時間 "
	xStr = xStr & "FROM M_企業仕入先 "
	xStr = xStr & "WHERE 仕入先CD = " & agstrGyosyaCd & " "
	xStr = xStr & "AND 企業CD = " & agstrKigyoCd 
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,true)	
	case SQL_SUCCESS
		if xTempTbl(0,0)="" or isnull(xTempTbl(0,0)) then
			xTemp = "00:00"
		else
			xTemp = xTempTbl(0,0)
		end if
	case SQL_DATA_NONE
		agintError = 94
		call asErrorHTML
		exit sub
	case SQL_NG
	'エラー
		agintError = 99
		call asErrorHTML
		exit sub
	end select
		
	select case agstrPhase
	case "1"
	'修正
		agstrDefDate				= Request("hidDate")			'初期表示日付
		agstrDefHacchujime			= Request("hidHacchujime")		'初期表示発注締時間
		agstrSyuseiNo				= Request("hidNo")				'修正行
	case "2"
	'更新前チェック
		agstrDefDate				= Request("hidDate")
		if cstr(Request("hidDate_before")) <> cstr(agstrDefDate) then
			'データ重複チェック
			if afChkData = false then 
				if agintError <> 0 then
					'エラー
					call asErrorHTML
					exit sub
				end if
				exit sub
			end if
		end if
		agstrSyuseiNo				= Request("hidGyoNo")	'修正行
		agstrDefDate				= "9999/99/99"	'初期表示日付
		agstrDefHacchujime			= xTemp			'初期表示発注締時間
	case else
	'新規登録時(初期表示)
		agstrDefDate				= "9999/99/99"	'初期表示日付
		agstrDefHacchujime			= xTemp			'初期表示発注締時間
		agstrSyuseiNo				= 9999			'修正行
	end select
	'表示データ取得
	if afGetData = false then 
		if agintError <> 0 then
			'エラー
			call asErrorHTML
			exit sub
		end if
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

	'M_企業からデータ取得
	xStr = "SELECT 企業CD,企業略称,発注締時間1,発注締時間2,発注締時間3,発注締時間4 FROM M_企業 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd 
	select case cfMkArraySearchData(xStr,xTemp,agstrKigyoTbl,true)	
	case SQL_DATA_NONE
		call asKoushinHTML(99,"")
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	
	afGetData = true
End function
%>

<%
function afChkData()
'************************************************************************
'*  関数名　　: function afChkData() 
'*  版数　　　: 001
'*  機能概要　: 重複データチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 志藤
'************************************************************************
	afChkData = false

	'M_発注締時間をチェック
	xStr = "SELECT 企業CD FROM M_発注締時間 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " AND 仕入先CD = " & agstrGyosyaCd & " "
	xStr = xStr & "AND 発注曜日 = 0 AND 発注日 = '" & agstrDefDate & "'"
	select case cfGetSearchData(xStr,xTemp,true)
	case SQL_SUCCESS
		call asKoushinHTML(1,"")
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	
	afChkData = true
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
dim xYear
dim xMonth
dim xDay
%>
<html><head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<% if agstrPhase = "2" then%>
<script Language="JavaScript">
<!--
var xGyoNo_Koushin=<%= agstrSyuseiNo %>;
//明細修正or登録
function GyoSyuseiTouroku(){
	//データ修正済みフラグON
	parent.fraTitle.KakuninFlg = true;
	//更新ボタン押下可能
	parent.fraMeisai.CommandRedrawKoushinOK();
	if (xGyoNo_Koushin == 9999){
	//新規登録
		parent.fraMeisai.GyoTouroku('<%=Request("hidDate")%>','<%=Request("hidHacchujime")%>');
		return;}
		
	if (xGyoNo_Koushin >= 100){
	//新規登録分の修正
		parent.fraMeisai.GyoTourokuSyusei(<%=agstrSyuseiNo%>,'<%=Request("hidDate")%>','<%=Request("hidHacchujime")%>');
		return;}
			
	//修正
	if (parent.fraMeisai.document.frmKoushin.hidKoushin<%= agstrSyuseiNo %>.value == 2){
	//指定行を削除行（灰色）から元に戻す
		parent.fraMeisai.document.frmKoushin.hidKoushin<%= agstrSyuseiNo %>.value = 0;
		parent.fraMeisai.trGyo<%= agstrSyuseiNo %>.style.backgroundColor = "Moccasin";
	}	
	<%
	xTemp = Request("hidDate")
	xYear = left(xTemp,4) & "年" & mid(xTemp,6,2) & "月" & right(xTemp,2) & "日"
	xMonth = xYear & "(" & weekdayname(weekday(cdate(xTemp)),true) & ")"
	%>
	parent.fraMeisai.idDate<%= agstrSyuseiNo %>.innerText='<%=xMonth%>';
	parent.fraMeisai.idHacchujime<%= agstrSyuseiNo %>.innerText = '<%=Request("hidHacchujime")%>';
	parent.fraMeisai.document.frmKoushin.hidDate<%= agstrSyuseiNo %>.value = '<%=Request("hidDate")%>';
	parent.fraMeisai.document.frmKoushin.hidHacchujime<%= agstrSyuseiNo %>.value = '<%=Request("hidHacchujime")%>';
	
}
//曜日名取得
function csGetDayname(){
<% csGetDayname "frmKoushin.selYear","frmKoushin.selMonth","frmKoushin.selDay","WeekName" %>
}
-->
</script></head>
<body onload="csGetDayname();GyoSyuseiTouroku();">
<%agstrSyuseiNo	= 9999	'修正行
else%>
<script Language="JavaScript">
<!--
//曜日名取得
function csGetDayname(){
<% csGetDayname "frmKoushin.selYear","frmKoushin.selMonth","frmKoushin.selDay","WeekName" %>
}
-->
</script></head>
<body onload="csGetDayname();">
<%end if%>

<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td NOWRAP align="center" valign="top">
<form action="update.asp" method="post" name="frmKoushin" target="fraUpdate"><!--データ更新フォーム-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"><tr>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="220px" height="20px" nowrap align="center">
	<font color="white">発注日</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="85px" height="20px" nowrap align="center">
	<font color="white">発注締時間</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px" height="20px" nowrap align="center">
	<font color="white">更新</font></td></tr><tr>
<%
xTemp = left(cfSetDatetime(),4)
if agstrPhase = "1" then		'修正%>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align="center">
	<%=left(agstrDefDate,4) & "年" & mid(agstrDefDate,6,2) & "月" & right(agstrDefDate,2) & "日"%>
	<font id="WeekName"></div></td>
	<input type="hidden" name="selYear" value="<% = left(agstrDefDate,4) %>">
	<input type="hidden" name="selMonth" value="<% = mid(agstrDefDate,6,2) %>">
	<input type="hidden" name="selDay" value="<% = right(agstrDefDate,2) %>"><%
else%>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align="left">
	<select name="selYear" style="WIDTH: 50px" onchange="csGetDayname();">
	<%
	for i= cint(xTemp) to cint(xTemp)+5
		if cint(i) = cint(left(cfSetDatetime(),4)) then%>
			<option selected value="<% = i %>"><% = i %></option>
		<%else%>
			<option value="<% = i %>"><% = i %></option>
		<%end if
	next%></select>年
	<select name="selMonth" style="WIDTH: 40px" onchange="csGetDayname();">
	<%for i=1 to 12
	if cint(i) = cint(mid(cfSetDatetime(),6,2)) then%>
			<option selected value="<% = right("0" & i,2) %>"><% = i %></option>
		<%else%>
			<option value="<% = right("0" & i,2) %>"><% = i %></option>
		<%end if
	next%></select>月
	<select name="selDay" style="WIDTH: 40px" onchange="csGetDayname();">
	<%for i=1 to 31
		if cint(i) = cint(mid(cfSetDatetime(),9,2)) then%>
			<option selected value="<% = right("0" & i,2) %>"><% = i %></option>
		<%else%>
			<option value="<% = right("0" & i,2) %>"><% = i %></option>
		<%end if
	next%></select>日<font id="WeekName"></font></td><%
end if%>
	
<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
<%	call afMakeTimeHTML(agstrDefHacchujime,"selHacchujimeH","selHacchujimeM","selHacchujime")	%></td>

<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align="center">
<%if agstrPhase = "1" then
	select case Request("hidBtnFlg")
	case "0","1"%>
		<input type="button" value="更新" style="HEIGHT: 23px; WIDTH: 50px" onclick="KoushinKaishi();">
		<input type="button" value="削除" style="HEIGHT: 23px; WIDTH: 50px" onclick="GyoDelete();">
	<%case "2"	'削除行の時%>
		<input type="button" value="更新" style="HEIGHT: 23px; WIDTH: 50px" onclick="KoushinKaishi();">
		<input type="button" value="削除" style="HEIGHT: 23px; WIDTH: 50px" disabled>
	<%end select
else%>
	<input type="button" value="登録" style="HEIGHT: 23px; WIDTH: 50px" onclick="if(ChkKoushin()){KoushinKaishi();}">
	<input type="button" value="削除" style="HEIGHT: 23px; WIDTH: 50px" disabled>
<%end if%>
</td></tr></table>
<input type="hidden" name="hidPhase">
<input type="hidden" name="hidGyosyaCd" value="<% = agstrGyosyaCd %>">
<input type="hidden" name="hidDate_before" value="<% = agstrDefDate %>">
<input type="hidden" name="hidKigyoCd" value="<% = agstrKigyoCd %>">
<input type="hidden" name="hidDate">
<input type="hidden" name="hidHacchujime">
<input type="hidden" name="hidGyoNo">
</form>
</table>
</td></tr></table>
</body>
<script Language="JavaScript">
<!--
var xGyoNo='<%= agstrSyuseiNo %>';

history.forward();	//ブラウザの戻るボタンを無効化
//更新チェック
function ChkKoushin(){
	
	if (csChkDate()){return true;}
}

//日付チェック
function csChkDate(){
<% csChkDate "frmKoushin.selYear","frmKoushin.selMonth","frmKoushin.selDay" %>
return true;
}

//更新開始
function KoushinKaishi(){
	var xDefDate='<%=agstrDefDate%>';
	var chkDate=frmKoushin.selYear.value + '/' + frmKoushin.selMonth.value + '/' + frmKoushin.selDay.value;
	//新規登録データの重複チェック
	if (parent.fraMeisai.JufukuChk(chkDate,xDefDate) == false){
		alert(frmKoushin.selYear.value + "年" + frmKoushin.selMonth.value + "月" + frmKoushin.selDay.value + "日はすでに登録済みです");
		frmKoushin.selYear.focus();
		return;
	}
	document.frmKoushin.hidPhase.value = 2;
	document.frmKoushin.hidDate.value = chkDate;
	document.frmKoushin.hidHacchujime.value = frmKoushin.selHacchujime.value;
	document.frmKoushin.hidGyoNo.value = xGyoNo;
	document.frmKoushin.submit();
}
//行削除
function GyoDelete(){
	//データ修正済みフラグON
	parent.fraTitle.KakuninFlg = true;
	
	if (xGyoNo >= 100){
	//新規登録分の削除
		parent.fraMeisai.TourokuSakujo(xGyoNo);
	}else{
		if (parent.fraMeisai.document.frmKoushin.hidKoushin<%= agstrSyuseiNo %>.value == 0){
		//指定行を削除行（灰色）に
			parent.fraMeisai.document.frmKoushin.hidKoushin<%= agstrSyuseiNo %>.value = 2;
			parent.fraMeisai.trGyo<%= agstrSyuseiNo %>.style.backgroundColor = "Gray";}
	}
	frmKoushin.submit();
}
-->
</script>
</html>
<%	
End sub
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
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<%
select case apintErr 
case 1
'更新失敗
	xTemp = left(agstrDefDate,4) & "年" & mid(agstrDefDate,6,2) & "月" & right(agstrDefDate,2) & "日"
%>
	<body>
	<form action="update.asp" method="post" name="frmKoushin" target="fraUpdate">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red"><strong><% = xTemp %>はすでに登録済みです<br></strong></font><br>
	<input type="submit" value="戻る" style="HEIGHT: 23px; WIDTH: 80px">
	</center>
	</td></tr></table>
	<input type="hidden" name="hidGyosyaCd" value="<% = agstrGyosyaCd %>">
	<input type="hidden" name="hidKigyoCd" value="<% = agstrKigyoCd %>">
	</form>
	</body></html>
<%
case 99
'表示データ無し
%>
	<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" size="4"><strong>検索データはありませんでした<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
end select
End Sub
%>

<%
function afMakeTimeHTML(xDefNum,selNmHour,selNmMin,selNm)
'************************************************************************
'*  関数名　　: function afMakeTimeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: xDefNum:初期表示データ,selNm1,selNmMin:ｾﾙ名称
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2001/11/15 Ver 002 任意入力できるように修正  by 山村
'************************************************************************
%>
	<select name="<%=selNmHour%>" style="width:38px" onchange="frmKoushin.<%=selNm%>.value=frmKoushin.<%=selNmHour%>.value + ':' + frmKoushin.<%=selNmMin%>.value">
<%  
	for i=0 to 23
		if cint(i)=cint(left(xDefNum,2)) then	%>
		<option value="<%=cfZeroFmt(i,2)%>" selected><%=cfZeroFmt(i,2)%></option>	<%
		else	%>
		<option value="<%=cfZeroFmt(i,2)%>"><%=cfZeroFmt(i,2)%></option><%
		end if
	next	%>
	</select>：<select name="<%=selNmMin%>" style="width:38px" onchange="frmKoushin.<%=selNm%>.value=frmKoushin.<%=selNmHour%>.value + ':' + frmKoushin.<%=selNmMin%>.value">
<%	if cint(right(xDefNum,2))=30 then
%>
		<option value="00">00
		<option value="30" selected>30
<%
	else
%>
		<option value="00" selected>00
		<option value="30">30
<%
	end if
%>
	</select>
	<input type="hidden" name="<%=selNm%>" value="<%=xDefNum%>">
<%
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