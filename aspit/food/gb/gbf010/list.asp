<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  機能概要　　　: 応援入力の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/24 Ver 001 版数を001とする  by 田中
'*          　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">

<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function afSetGetudo()
{
	frmSearch.hidGetudo.value=frmSearch.hidYear.value + "/" + frmSearch.hidMonth.value;
}
-->
</script>
</head>

<%
	
	'◆ 変数宣言 ◆
	Dim aglngKigyoCd			'引継企業CD
	Dim aglngLoginTenpoCd		'引継店舗CD(ﾛｸﾞｲﾝ店舗)
	Dim agintKbn				'店舗区分【0：店舗 1：本部】
	
	Dim agstrTenpoData()		'店舗検索結果データ
	Dim aglngTenpoTotalData		'店舗検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	
	Dim aglngCnt				'カウンタ
	Dim agintError				'エラー処理コード
	
	Dim agstrToday				'本日度
	Dim agstrGetudo				'月度
	Dim agintGetudoFlg			'月度ﾌﾗｸﾞ
	Dim agstrShime				'締日
	Dim agstrShimeM				'締年月度
	Dim agstrGetudoSDay			'月度開始日
	Dim agstrGetudoEDay			'月度最終日

	Dim agstrGetudoPA			'月度PA
	Dim agintGetudoFlgPA		'月度ﾌﾗｸﾞPA
	Dim agstrShimePA			'締日PA
	Dim agstrShimeMPA			'締年月度PA
	Dim agstrGetudoSDayPA		'月度開始日PA
	Dim agstrGetudoEDayPA		'月度最終日PA
	
	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'*          　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	aglngLoginTenpoCd = Session("wk_BrcCD")	
	
	'M_店舗より店舗区分を取得【0：店舗 1：本部】
	if afGet_Kbn() = false then exit sub
	
	if cint(agintKbn)=1 then
		'M_店舗を検索し、データを配列に格納
		if afGet_TenpoM() = false then exit sub
	end if
	
	'締日の取得(月度取得)
	if afGet_Shime() = false then exit sub
	
	'HTML文作成
	%>
<script language="javascript">
<!--
    parent.fraCommand.imgKensaku.removeAttribute("disabled");
    parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
//-->
</script>
<center>
<body onload="ErrorHTML();document.frmSearch.selHyoujiKensuList.focus();">
	<table>
	<tr><td align="center">
	
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<p>
		<table width="390px" border="1" cellspacing="1" cellpadding="2" 
			bordercolor		="<% = WORK_TABLE_BORDERCOLOR %>" 
			bordercolordark	="<% = WORK_TABLE_BORDERCOLORDARK %>" 
			bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
			
			<!--表示件数-->
			<tr>
			<td nowrap width="80px" height="20px" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">表示件数</font></td>
			<td nowrap width="230px" height="20px" bgcolor="<% = WORK_TABLE_FIELD %>">
				<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
				<%				
					for aglngCnt = 5 to 25 step 5
						if aglngCnt = 10 then
							%><option value="<% = aglngCnt %>" selected><% = aglngCnt %></option><%
						else
							%><option value="<% = aglngCnt %>"><% = aglngCnt %></option><%
						end if
					next	
				%>
				</select>件&nbsp;
				<input type="checkbox" name="chkError" onclick="ErrorHTML();">エラーデータのみ表示</td>
			
			<td nowrap width="80px" bgcolor="<% = WORK_TABLE_FIELD %>" rowspan="6">
			<!--リセットボタン-->
				<input type="button" value="入力リセット" style="HEIGHT: 26px; WIDTH: 80px"
					id="reset1" name="btnReset" onclick="document.frmSearch.chkError.checked=false;ErrorHTML();reset();"></td></tr>
			
			<!--年月-->
			<%
				call asSet_Nengetu
			%>
			<tr>
			<td nowrap width="80px" height="20px" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">入力店舗</font></td>
<%	if cint(agintKbn)=1 then			
%>
			<td nowrap width="230px" height="20px" bgcolor="<% = WORK_TABLE_FIELD %>">
				<div id="OuenKubun"><input type="radio" name="radselOuen" value="0" checked onclick="frmSearch.hidselOuen.value=this.value;idSentakuTenpo.innerHTML='応援元店舗';">応援元
				<input type="radio" name="radselOuen" value="1" onclick="frmSearch.hidselOuen.value=this.value;idSentakuTenpo.innerHTML='応援先店舗';">応援先
				<input type="hidden" name="hidselOuen" value="0"></div></td></tr>
			<!--店舗名-->
			<tr>
			<td nowrap width="80px" height="20px" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white"><label id="idSentakuTenpo">応援元店舗</label></font></td>
			<td nowrap width="230px" height="20px" bgcolor="<% = WORK_TABLE_FIELD %>">
			<select size="1" id="TenpoCdList" name="hidTenpoList" style="WIDTH:230px">
				<%call csMakeList(agstrTenpoData,0,1,0,true,aglngTenpoTotalData)%></select></td></tr>
<%else%>
			<td nowrap width="230px" height="20px" bgcolor="<% = WORK_TABLE_FIELD %>">
				<div id="OuenKubun"><input type="radio" name="radselOuen" value="0" checked onclick="frmSearch.hidselOuen.value=this.value;">応援元
				<input type="radio" name="radselOuen" value="1" onclick="frmSearch.hidselOuen.value=this.value;">応援先
				<input type="hidden" name="hidselOuen" value="0"></div></td></tr>

<%	end if	%>
<%	if agstrShime <> agstrShimePA or agintGetudoFlg <> agintGetudoFlgPA then %>			
			<!--表示-->
			<tr>
			<td nowrap width="80px" height="20px" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">従業員</font></td>
			<td nowrap width="230px" height="20px" bgcolor="<% = WORK_TABLE_FIELD %>">
				<div id="Kubun"><input type="radio" name="radselSyain" value="0" checked onclick="frmSearch.hidselSyain.value=this.value;">社員
				<input type="radio" name="radselSyain" value="1" onclick="frmSearch.hidselSyain.value=this.value;">パート･アルバイト
				<input type="hidden" name="hidselSyain" value="0"></div></td></tr>
<%  end if	%>
			<!--表示-->
			<tr>
			<td nowrap width="80px" height="20px" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">表示</font></td>
			<td nowrap width="230px" height="20px" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="radio" name="radHyoji" value="0" checked onclick="frmSearch.hidHyoji.value=this.value;">日付順
				<input type="radio" name="radHyoji" value="1" onclick="frmSearch.hidHyoji.value=this.value;">従業員順
				<input type="hidden" name="hidHyoji" value="0">
<%	if cint(agintKbn)<>1 then			
%>			<input type="hidden" name="hidTenpoList" value="<% = aglngLoginTenpoCd %>">
<%	end if	%>			
			</td></tr>
		</table>
		
			<input type="hidden" name="hidKbn" value="<% = agintKbn %>">
			<input type="hidden" name="hidSysYear" value="<% = left(agstrToday,4) %>">		
			<input type="hidden" name="hidSysMonth" value="<% = mid(agstrToday,6,2) %>">	
			<input type="hidden" name="hidPhase" value="0">			
			<input type="hidden" name="hidExeFlg" value="99">		
			<input type="hidden" name="hidShimeMonth" value="<%=agstrShimeM%>">
			<input type="hidden" name="hidShimeDay" value="<%=agstrGetudoEDay%>">
			<input type="hidden" name="hidGetudo" value="<%=left(agstrToday,7)%>">
			<input type="hidden" name="hidShime" value="<%=agstrShime%>">
			<input type="hidden" name="hidGetudoFlg" value="<%=agintGetudoFlg%>"></form></td></tr>
    </table>
</body>
</center>
<%call innerHTML%>
</html>

	<%
end sub
%>

<%
Sub asSet_Nengetu()
'************************************************************************
'*  関数名　　    : Sub asSet_Nengetu() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件部の年月データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：システム日付
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))	'システム年 - 2年
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))		'システム年 + 1年
	
%>	
	<tr  >
		<td nowrap width="80px" height="20px" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">年月</font>
		</td>
		<td nowrap width="230px" height="20px" bgcolor="<% = WORK_TABLE_FIELD %>">
	   <%'年セット%>
		<div id="Nengetu" >	<select size="1" id="Nengetu_Year" name="hidYear" style="HEIGHT: 20px; WIDTH: 55px" onchange="afSetGetudo();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",now) then		'システム年%>
					<option value="<% = aplngIdx %>" selected><% = aplngIdx %></option><%
				else
					%><option value="<% = aplngIdx %>"><% = aplngIdx %></option><%
				end if			
			next 
			%>
			</select>年
	   <%'月セット%>
			<select size="1" id="Nengetu_Month" name="hidMonth" style="HEIGHT: 20px; WIDTH: 40px" onchange="afSetGetudo();">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = datepart("m",agstrToday) then	'システム月%>
					<option value="<% = cfZeroFmt(aplngIdx,2) %>" selected><% = aplngIdx %></option><%
				else
					%><option value="<% = cfZeroFmt(aplngIdx,2) %>"><% = aplngIdx %></option><%
				end if			
			next 
			%>
			</select>月度</div></td></tr>
	
	<%
end sub

sub innerHTML()
'************************************************************************
'*  関数名　　: sub innerHTML() 
'*  版数　　　: 001
'*  機能概要　: innerHTML文
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/04 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim aplngYear_First		'年始め
Dim aplngYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))	'システム年 - 2年
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))	'システム年 + 1年
%>
<script language="javascript">
<!--
	function ErrorHTML(){
	
		if (document.frmSearch.chkError.checked==false){
		var apstrHTML;
		
			//年月日
			apstrHTML = "<select size=1 id='Nengetu_Year' name='hidYear' style=HEIGHT: 20px; WIDTH: 55px onchange='afSetGetudo();'>"
			<%for aplngIdx = aplngYear_First to  aplngYear_Last%>
			<%if aplngIdx = DatePart("yyyy",agstrToday) then%>
			apstrHTML = apstrHTML + "<option value=<% = aplngIdx %> selected><% = aplngIdx %></option>"
			<%else%>
			apstrHTML = apstrHTML + "<option value=<% = aplngIdx %>><% = aplngIdx %></option>"
			<%end if%>
			<%next%>
			apstrHTML = apstrHTML + "</select>年"
			apstrHTML = apstrHTML + "<select size=1 id='Nengetu_Month' name='hidMonth' style=HEIGHT: 20px; WIDTH: 40px onchange='afSetGetudo();'>"
			<%for aplngIdx = 1 to  12 %>
			<%if aplngIdx = datepart("m",agstrToday) then%>
			apstrHTML = apstrHTML + "<option value=<% = cfZeroFmt(aplngIdx,2) %> selected><% = aplngIdx %></option>"
			<%else%>
			apstrHTML = apstrHTML + "<option value=<% = cfZeroFmt(aplngIdx,2) %>><% = aplngIdx %></option>"
			<%end if %>
			<%next%>
			apstrHTML = apstrHTML + "</select>月度"
			Nengetu.innerHTML = apstrHTML;
			
			<%if agstrShime <> agstrShimePA or agintGetudoFlg <> agintGetudoFlgPA then %>	
			apstrHTML = "<input type=radio name='radselSyain' value=0 checked onclick='frmSearch.hidselSyain.value=this.value;'>社員"
			apstrHTML = apstrHTML + "<input type=radio name='radselSyain' value=1 onclick=frmSearch.hidselSyain.value=this.value;>パート･アルバイト"
			apstrHTML = apstrHTML + "<input type=hidden name='hidselSyain' value=0>"
			Kubun.innerHTML = apstrHTML;
			<%end if %>
						
		}
		else{
			apstrHTML = "<label style=height:20px;WIDTH:210px>　</label>"
			apstrHTML = apstrHTML + "<INPUT TYPE=HIDDEN NAME=hidYear value=0>"
			apstrHTML = apstrHTML + "<INPUT TYPE=HIDDEN NAME=hidMonth value=0>"
			Nengetu.innerHTML = apstrHTML;
			
			<%if agstrShime <> agstrShimePA or agintGetudoFlg <> agintGetudoFlgPA then %>	
			Kubun.innerHTML = "<label style=height:20px;WIDTH:210px>　</label>"
			<%end if %>
		}
	}
-->
</script>
<%
end sub

function afGet_Shime()
'************************************************************************
'*  関数名　　: function afGet_Shime() 
'*  版数　　　: 001
'*  機能概要　: 締日,月度,本日度取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrTemp()
Dim apintTemp

	afGet_Shime = false
	
	'M_店舗より店舗区分を取得
	'SQL文	
	xStr = "SELECT 締日,日付切替時刻,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		agintError=99
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		agintError=1
		call asErrorHTML()
		exit function
	end select
 
	agstrShime = cint(apstrTemp(0,0))			'締日
	agintGetudoFlg = cint(apstrTemp(2,0))		'月度ﾌﾗｸﾞ
	agstrShimePA = cint(apstrTemp(3,0))			'締日PA
	agintGetudoFlgPA = cint(apstrTemp(4,0))		'月度ﾌﾗｸﾞPA
	
	call csGetTodayDate(now,apstrTemp(1,0),agstrToday)		'本日度取得
    call csGetGetudo(agstrToday,agstrShime,agintGetudoFlg,agstrGetudo)	'月度取得
    call csGetGetudo(agstrToday,agstrShimePA,agintGetudoFlgPA,agstrGetudoPA)	'月度取得PA

	xStr = "SELECT 締年月度,締年月度PA FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
		agstrShimeM = apstrTemp(0,0)		
		agstrShimeMPA = apstrTemp(1,0)		
	end select

	if agstrShimeM="" then
		agstrShimeM = "1900/01"	
	end if
	if agstrShimeMPA="" then
		agstrShimeMPA = "1900/01"	
	end if

	call csGetGetudoDate(agstrShimeM,agstrShime,agintGetudoFlg,agstrGetudoSDay,agstrGetudoEDay)
	call csGetGetudoDate(agstrShimeMPA,agstrShimePA,agintGetudoFlgPA,agstrGetudoSDayPA,agstrGetudoEDayPA)
	
	afGet_Shime = true
	
end function
%>
<%
function afGet_Kbn()
'************************************************************************
'*  関数名　　: function afGet_Kbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************

	afGet_Kbn = false
	
	'M_店舗より店舗区分を取得
	'SQL文	
	xStr = "Select 店舗区分 From M_店舗 Where 企業CD=" & aglngKigyoCd & " And 店舗CD=" & aglngLoginTenpoCd & ""
	
	'検索データの取得
	agstrResultFlg = cfGetSearchData(xStr,agintKbn,True)
			 
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError=0
		call asErrorHTML()
		exit function
	case SQL_NG
	'Dbエラー時処理
		agintError=99
		call asErrorHTML()
		exit function
	end select	
	
	afGet_Kbn = true
	
end function
%>
 
<%
function afGet_TenpoM()
'************************************************************************
'*  関数名　　    : Sub asGet_TenpoM() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の店舗データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	afGet_TenpoM = false
	
	'M_店舗検索
	'SQL文
	xStr = "Select 店舗CD,店舗名称 From M_店舗 Where 企業CD=" & aglngKigyoCd & " " & _
	       "Order By 店舗CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTenpoTotalData,agstrTenpoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		agintError=0
		call asErrorHTML()
		exit function
	case SQL_NG
	'Dbエラー時処理
	'検索データ総数設定
		agintError=99
		call asErrorHTML()
		exit function
	end select
	
	afGet_TenpoM = true
	
end function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成	
%>
	<script language="JavaScript">
	<!--
	function afDATA_NONE_HTML()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body onload="afDATA_NONE_HTML();">
	</body>
	</html>
<%	
end sub
%>
