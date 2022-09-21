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
'*  ファイル名　  : list.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 企業食材更新一覧の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/12 Ver 001 版数を001とする  by 林田
'*				  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				  : 2001/04/25 Ver 003 仕入先CDも検索条件に追加　by 林田
'*				  : 2001/05/01 Ver 004 入力ﾘｾｯﾄの位置変更　by 田中
'*　　　　　　　　: 2011/01/06 Rev 11.1.6 入力ﾘｾｯﾄ押下後、仕入先ﾎﾟｯﾌﾟを閉じる処理追加 by 神田
'************************************************************************
%>
<%
	Dim aglngTotalData			'VM_企業仕入先トータルデータ
	Dim agstrSiireData()		'VM_企業仕入先格納用配列
	Dim agStrSql				'SQL文文字列
	Dim agblnResultFlg			'結果フラグ
	Dim agstrMsg				'メッセージ
%>

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索画面初期時のコマンド画面、明細画面の変更処理
function afCommandRedraw()
{
	parent.fraCommand.location.href="command.asp";
	parent.fraMeisai.location.href="../null.asp";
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

//add sta Rev 11.1.6
//表示件数Cookieｾｯﾄ
function asjSetKensuCookie(vintNo){

	csSetCookie("DefaultKensu",vintNo);
}

//デフォルト表示順設定
function asjSetKensu(){

var jintNo
	jintNo = csGetCookie("DefaultKensu");
	if (jintNo==""){jintNo=10}
	frmSearch.selHyoujiKensuList.value=jintNo;
}
//add end Rev 11.1.6

-->
</script>


<%
'add sta Rev 11.1.6
	'Cookie関数呼び出し
	Call csSetCookie
	Call csGetCookie
'add end Rev 11.1.6

	'仕入先検索ウィンドウ
	call csOpenSiireSubWin

	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'仕入先名ゲット
	if not afSiireM_Get then exit sub

%>
<body onload="asjSetKensu();
			  document.frmSearch.selHyoujiKensuList.focus();
			  afCommandRedraw();
			  afGetYoubiFrom();
			  afGetYoubiTo();"
	  onunload="asCloseSubwin();">

<center>
<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<INPUT type="hidden" name="hidPhase">
	
<p>
<table>
	<tr>
	<td>
	<table WIDTH="400px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<%	'検索結果表示件数%>
		<tr>
			<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font>
			</td>
			<td NOWRAP WIDTH="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>
				<font　color="black">件</font>
			</td>
			
		<%'入力ﾘｾｯﾄの位置変更 Ver 004 by 田中----------------------------------------start%>
			<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" width="90px">
				
				<input type="button" value="入力リセット" style="HEIGHT:20px; WIDTH:80px" id="reset1" 
					name="btnReset" onclick="reset();asjSetKensu();afGetYoubiFrom();afGetYoubiTo();asCloseSubwin();">
						
			</td>
		<%'-------------------------------------------------------------------------end%>
				
		</tr>
<%	
	'仕入先名 
		call asSet_Siire

	'対象期間From、対象期間To	
		call asSet_Taishokikan 

%>
	</table>
	</td>
	</tr>
</table>	
</form>
</center>
</body>
</html>


<%
end sub
%>

<%
Function afSiireM_Get()
'************************************************************************
'*  関数名　　: Function afSiireM_Get() 
'*  版数　　　: 001
'*  機能概要　: VM_企業仕入先の仕入先略称ゲット
'*  引数　　　: 無し
'*  戻り値　　: True:成功	False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/04/25 Ver 001 版数を001とする  by 林田
'************************************************************************

	afSiireM_Get = True

	'HTML作成		
	agStrSql = " SELECT 仕入先CD,仕入先略称" & _
			   " FROM VM_企業仕入先" & _
			   " WHERE 企業CD=" & Clng(Session("wk_ComCD"))

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(agStrSql,aglngTotalData,agstrSiireData,True)

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		afSiireM_Get = False
		agstrMsg = "企業仕入先"
		call asErrorHTML_Master(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		afSiireM_Get = False
		call asErrorHTML_Master(SQL_NG)
		exit function
	end select
	
end function
%>

<%
Sub asSet_Siire()
'************************************************************************
'*  関数名　　: Sub asSet_Siire() 
'*  版数　　　: 001
'*  機能概要　: 業者企業食材表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/25 Ver 001 版数を001とする  by 林田
'************************************************************************

	Dim aplngIdx		'ループカウンタ
	
%>
	<tr>
		<td NOWRAP WIDTH="60px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">仕入先名</font>
		</td>
		<td NOWRAP HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select size="1" id="selShiiresaki" name="selShiiresaki" style="WIDTH:250px">
				<option value="NOSELECT">選択無し</option>
			<%
			for aplngIdx=0 to ubound(agstrSiireData,2)  
			%>
				<option value="<% = agstrSiireData(0,aplngIdx) %>"><%=agstrSiireData(1,aplngIdx)%></option>
			<%		
			next
			%>
			</select>
		<input type="button" name="btnSearch" value="仕入先検索" style="width:80px"
		      onclick="csOpenSiireSubWin('frmSearch.selShiiresaki','');">
		</td>
	</tr>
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

	apstrYearFrom  = Year(Dateadd("m",-1,(Dateadd("d",1,Date()))))
	apstrMonthFrom = Month(Dateadd("m",-1,(Dateadd("d",1,Date()))))
	apstrDayFrom   = Day(Dateadd("m",-1,(Dateadd("d",1,Date()))))

	'HTML作成
	%>
	
	<tr>
		<td NOWRAP WIDTH=60px HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" ROWSPAN="2">
			<font color="white">対象期間</font>
		</td>

		<td noWrap width="230px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">

			<!--年-->
			<select size="1" id="TaishoFrom_Year" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px"
						     onChange=afGetYoubiFrom();>
				<%	For apintIdx = Clng(apstrYearFrom) - 2 to Clng(apstrYearFrom) + 2	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(apstrYearFrom) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>年

			<!--月-->
			<select size="1" id="TaishoFrom_Month" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" 
							 onChange=afGetYoubiFrom();>
				<%	For apintIdx = 1 to 12	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(apstrMonthFrom) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>月

			<!--日-->
			<select size="1" id="TaishoFrom_Day" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px"
							 onChange=afGetYoubiFrom();>
				<%	For apintIdx = 1 to 31	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(apstrDayFrom) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>日
			<FONT id="YoubiFrom"></FONT>&nbsp;～　
		</td>
		</tr>
		<tr>
		<td noWrap width="250px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">

			<!--年-->
			<select size="1" id="TaishoTo_Year" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = Clng(Year(Date())) - 2 to Clng(Year(Date())) + 2	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(Year(Date())) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>年

			<!--月-->
			<select size="1" id="TaishoTo_Month" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = 1 to 12	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(Month(Date())) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>月

			<!--日-->
			<select size="1" id="TaishoTo_Day" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = 1 to 31	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(Day(Date())) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>日
			<FONT id="YoubiTo"></FONT>　
		</td>

	</tr>
<%
end sub
%>

<%
Sub asErrorHTML_Master(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_Master() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/20 Ver 001 版数を001とする  by 林田
'************************************************************************

	'HTML作成
	
%>
	<script language="JavaScript">
	<!--
	function asErrorHTML_Master(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="data_none.asp?xMsg=" + '<%=agstrMsg%>' + "マスタにデータがありませんでした&HyojiFLG=1";
		}else{
			parent.location.href="data_none.asp?xMsg=処理がタイムアウトになりました<BR>時間をおいて再度実行してください&HyojiFLG=1";
		}
	}
	-->
	</script>
	<body onload="asErrorHTML_Master(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>

