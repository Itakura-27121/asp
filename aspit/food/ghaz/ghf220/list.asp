<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 発注アップロードの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2005/10/07 Ver 001 版数を001とする  by toho大森
'*          　　　: Rev 12.5.17 カレンダー機能追加　by 土井
'************************************************************************

	Dim aglngTotalData			'VM_企業仕入先トータルデータ
	Dim agstrSiireData()		'VM_企業仕入先格納用配列
	Dim agStrSql				'SQL文文字列
	Dim agblnResultFlg			'結果フラグ
	Dim agstrMsg				'メッセージ

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
	<script src="../../common/javascript/jquery.js"></script>
	<script src="../../common/javascript/calender.js"></script>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索画面初期時のコマンド画面、明細画面の変更処理
function afCommandRedraw()
{
	parent.fraCommand.location.href="command.asp";
//	parent.fraMeisai.location.href="../null.asp";
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day","YoubiTo" %>
	return true;
}

var subWin;
function asCloseSubwin()
{
	if (subWin==null){
	
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}


//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}
function asSetDispCnt2(chkNo)
{
	csSetCookie("DefaultKensu2",chkNo);
}
//ソート順セット
function asSetDispSort(chkNo)
{
	csSetCookie("DefaultSort",chkNo);
}
//明細区分セット
function asSetDispMeisai(chkNo)
{
	csSetCookie("DefaultMeisai",chkNo);
}

//デフォルト表示件数設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmSearch.selHyoujiKensuList.value=jchkNo;
}
function asSetKensu2()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu2");
	if (jchkNo==""){jchkNo=10}
	frmSearch.selHyoujiKensuList2.value=jchkNo;
}
//デフォルト表示ソート順設定
function asSetSort()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultSort");
	if (jchkNo==""){jchkNo=1}
	if (jchkNo==1){
		frmSearch.rdoSort(0).checked = true;}
	else{
		frmSearch.rdoSort(1).checked = true;
	}
	frmSearch.hidSort.value=jchkNo;
}
//デフォルト表示明細区分設定
function asSetMeisai()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultMeisai");
	if (jchkNo==""){jchkNo=1}
	if (jchkNo==1){
		frmSearch.rdoMeisai(0).checked = true;}
	else{
		frmSearch.rdoMeisai(1).checked = true;
	}
	frmSearch.hidMeisai.value=jchkNo;
}

// frame高さ設定
function afSetFrameRow(rowNum)
{
	parent.document.getElementById("fraParent").rows = rowNum + ",*";
}

function afSetCloseCal()
{
	// カレンダークローズ時、frameの高さを初期値に戻す
	afSetFrameRow(160);
}

//-->
</script>


<%
	call csGetCookie
	call csSetCookie

	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

%>
<body onload="document.frmSearch.selHyoujiKensuList.focus();
			  afCommandRedraw();afGetYoubiFrom();afGetYoubiTo();
			  asSetKensu();asSetKensu2();asSetSort();asSetMeisai();"
	  onunload="asCloseSubwin();">

<center>

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>

<div id="divMain" style="margin:5px;">
<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<INPUT type="hidden" name="hidPhase">	
<p>
<table>
	<tr>
	<td>
	<table WIDTH="400px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
<%	'検索結果表示件数%>
		<tr>
			<td NOWRAP WIDTH="60px" bgcolor="<% = ORDER_TABLE_TITLE %>" >
			<font color="white">表示件数</font>
			</td>
			<td NOWRAP colspan=2  bgcolor="<% = ORDER_TABLE_FIELD %>" >
				<select id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>
				<font　color="black">件</font>
			</td>
			<td nowrap ALIGN="center" bgcolor="<% = ORDER_TABLE_FIELD %>">
				
				<input type="button" value="入力リセット" style="HEIGHT:20px; WIDTH:80px" id="reset1" 
					name="btnReset" 
					onclick="reset();afGetYoubiFrom();afGetYoubiTo();
					asSetKensu();asSetKensu2();asSetSort();asSetMeisai();">
						
			</td>
		</tr>
<%	
	'対象期間From、対象期間To	
		call asSet_Taishokikan 
%>

		<tr>
			<td NOWRAP WIDTH="60px" bgcolor="<% = ORDER_TABLE_TITLE %>" >
			<font color="white">明細画面表示件数</font>
			</td>
			<td NOWRAP WIDTH="80px" bgcolor="<% = ORDER_TABLE_FIELD %>" >
				<select id="selHyoujiKensuList2" name="selHyoujiKensuList2" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
					<option value=50>50</option>
					<option value=100>100</option>
				</select>
				<font　color="black">件</font>
			</td>
			<td NOWRAP WIDTH="60px" bgcolor="<% = ORDER_TABLE_TITLE %>" >
			<font color="white">ソート順</font>
			</td>
			<td NOWRAP WIDTH="200px" bgcolor="<% = ORDER_TABLE_FIELD %>" >
				<input type=radio name="rdoSort" value="1" checked 
				onclick="hidSort.value = 1;">店舗／仕入先
				<input type=radio name="rdoSort" value="2" 
				onclick="hidSort.value = 2;">行番号
				<INPUT type="hidden" name="hidSort" value="1">
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="60px" bgcolor="<% = ORDER_TABLE_TITLE %>" >
			<font color="white">明細</font>
			</td>
			<td NOWRAP colspan=3 WIDTH="200px" bgcolor="<% = ORDER_TABLE_FIELD %>" >
				<input type=radio name="rdoMeisai" value="1" checked 
				onclick="hidMeisai.value = 1;">全て
				<input type=radio name="rdoMeisai" value="2" 
				onclick="hidMeisai.value = 2;">エラーのみ
				<INPUT type="hidden" name="hidMeisai" value="1">
			</td>
		</tr>
	</table>
	</td>
	</tr>
</table>	
</form>
</div>
</center>
</body>
</html>

<%
end sub
%>

<%
Sub asSet_Taishokikan()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Hattyubi() 
'*  版数　　　: 001
'*  機能概要　: 対象期間From、対象期間To	HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apintIdx		'ループカウンタ
	Dim apstrYearFrom
	Dim apstrMonthFrom
	Dim apstrDayFrom

	apstrYearFrom  = Year(Date())
	apstrMonthFrom = Month(Date())
	apstrDayFrom   = Day(Date())

	'HTML作成
	%>
	
	<tr>
		<td NOWRAP WIDTH=60px HEIGHT="20px" bgcolor="<% = ORDER_TABLE_TITLE %>" ROWSPAN="2">
			<font color="white">対象期間</font>
		</td>

		<td noWrap colspan=3 width="300px" HEIGHT="20px" bgcolor=<% = ORDER_TABLE_FIELD %> colspan="2">

			<!--年-->
			<select size="1" id="TaishoFrom_Year" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px"
						     onChange=afGetYoubiFrom();>
				<%	For apintIdx = Clng(apstrYearFrom) - 1 to Clng(apstrYearFrom) %>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(apstrYearFrom) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>年

			<!--月-->
			<select size="1" id="TaishoFrom_Month" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" 
							 onChange=afGetYoubiFrom();>
				<%	For apintIdx = 1 to 12	%>
						<option value=<%=right("00" & apintIdx, 2)%> 
								<%If Clng(apintIdx) = Clng(apstrMonthFrom) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>月

			<!--日-->
			<select size="1" id="TaishoFrom_Day" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px"
							 onChange=afGetYoubiFrom();>
				<%	For apintIdx = 1 to 31	%>
						<option value=<%=right("00" & apintIdx, 2)%> 
								<%If Clng(apintIdx) = Clng(apstrDayFrom) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>日
			<FONT id="YoubiFrom"></FONT>&nbsp;
			<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14" 
				onclick="afSetFrameRow(200);
						csSetCalender('TaishoFrom_Year','TaishoFrom_Month','TaishoFrom_Day','対象期間(From)',null,afGetYoubiFrom,'<%=Clng((apstrYearFrom - 1))%>','<%=Clng(apstrYearFrom)%>');
						csSetCloseCalender(afSetCloseCal);">
			&nbsp;～
		</td>
		</tr>
		<tr>
		<td noWrap colspan=3 width="250px" HEIGHT="20px" bgcolor=<% = ORDER_TABLE_FIELD %> colspan="2">

			<!--年-->
			<select size="1" id="TaishoTo_Year" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = Clng(Year(Date())) - 1 to Clng(Year(Date())) %>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(Year(Date())) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>年

			<!--月-->
			<select size="1" id="TaishoTo_Month" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = 1 to 12	%>
						<option value=<%=right("00" & apintIdx, 2)%> 
								<%If Clng(apintIdx) = Clng(Month(Date())) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>月

			<!--日-->
			<select size="1" id="TaishoTo_Day" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = 1 to 31	%>
						<option value=<%=right("00" & apintIdx, 2)%> 
								<%If Clng(apintIdx) = Clng(Day(Date())) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>日
			<FONT id="YoubiTo"></FONT>&nbsp;
			<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14" 
				onclick="afSetFrameRow(200);
						csSetCalender('TaishoTo_Year','TaishoTo_Month','TaishoTo_Day','対象期間(To)',null,afGetYoubiTo,'<%=Clng((apstrYearFrom - 1))%>','<%=Clng(apstrYearFrom)%>');
						csSetCloseCalender(afSetCloseCal);">
		</td>
	</tr>
<%
end sub
%>
