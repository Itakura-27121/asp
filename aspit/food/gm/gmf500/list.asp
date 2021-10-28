<%@ Language=VBScript %>
<% Option Explicit %>
<%
'****************************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 企業食材単価マスタの検索画面を作成
'*  備考        :
'*  更新履歴    : 2001/05/07 Ver 001 版数を001とする  by 田中
'*              : 2005/08/08 Rev5.8.9 検索条件を追加 by 安倍
'*              : Rev 21.10.28 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'****************************************************************************************
%>
<%
'****************************************************************************************
' INCLUDE 
'****************************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.NewTanka_Year", _
					"document.frmSearch.NewTanka_Month", _
					"document.frmSearch.NewTanka_Day","Youbi" %>
	return true;
}

// add-sta 2005/08/08 by H.Abe Rev5.8.8
// 単価適用区分ラジオボタンクリックイベントハンドラ
function asChangeTankaTekiyouKbn(apintSel)
{
	document.frmSearch.hidTankaTekiyouKbn.value = apintSel;
}
// add-end 2005/08/08 by H.Abe Rev5.8.8
-->
</script>
</head>

<%

	Dim aglngKigyoCd				'引継企業CD
	
	Dim agstrKigyoShiireData()		'企業仕入先検索結果データ
	Dim aglngTotalData				'企業仕入先検索データ総数
	
	Dim agstrDaibunruiData()		'大分類検索結果データ
	Dim aglngDaibunruiTotalData		'大分類検索データ総数
	
	Dim agstrResultFlg				'検索結果フラグ
	Dim agintError					'エラー処理コード
	Dim agintIdx					'カウンタ
	
	
	'メイン
	call asMain


Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	
	'M_企業仕入先を検索し、データを配列に格納
	if afGet_KigyoShiireM() = false then exit sub
	
	'M_大分類を検索し、データを配列に格納
	if afGet_DaibunruiM() = false then exit sub
	
%>

	<center>
	<body onload="document.frmSearch.selHyoujiKensuList.focus();afGetYoubi();">
	<table>
	<tr>
	<td align="center">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<p>
		<tr><td>
		<table width="380px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
			bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			
<!-- add-sta 2005/08/08 by H.Abe Rev5.8.8 -->
			<tr>
				<td nowrap width="60px" rowspan="7" bgcolor="<%= MASTER_TABLE_TITLE %>">
					<FONT COLOR=white><LABEL>検索条件</LABEL></FONT>
				</td>
			</tr>
<!-- add-end 2005/08/08 by H.Abe Rev5.8.8 -->
			<!--表示件数・入力リセット表示-->
			<tr>
			<td nowrap width="90px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td nowrap width="150px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="HEIGHT: 20px; WIDTH:45px">
			<%				
				for agintIdx=5 to 25 step 5
				
				if agintIdx=10 then
					%><option value="<%=agintIdx%>" selected><%=agintIdx%></option><%
				else
					%><option value="<%=agintIdx%>"><%=agintIdx%></option><%
				end if
				
				next	
			%>
				</select>件
			</td>	
			<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" width="80px">
				<input type="button" value="入力リセット" style="HEIGHT:20px; WIDTH:80px" id="reset1" name="btnReset"
					onclick="reset();afGetYoubi();">
			</td></tr>
			
			<!--仕入先名称表示-->
			<tr>
			<td width="90px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">仕入先名称</font>
			</td>
			<td nowrap width="230px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<select size="1" id="ShiireList" name="selShiireList" style="HEIGHT:20px; WIDTH:220px">
				<%
					call csMakeList(agstrKigyoShiireData,0,1,"NOSELECT",True,aglngTotalData)
				%>	
				</select>
			</td></tr>
			
			<!--大分類名称表示-->
			<tr>
			<td width="90px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">大分類名称</font>
			</td>
			<td nowrap width="230px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<select size="1" id="DaibunruiList" name="selDaibunruiList" style="HEIGHT:20px; WIDTH:220px">
				<%
					call csMakeList(agstrDaibunruiData,0,1,"NOSELECT",True,aglngDaibunruiTotalData)
				%>	
				</select>
			</td></tr>

<!-- add-sta 2005/08/08 by H.Abe Rev5.8.8 -->
			<!-- 食材コード -->
			<tr>
				<td WIDTH="90px" HEIGHT="26px" bgcolor="<% =MASTER_TABLE_TITLE %>">
					<FONT color="white">食材コード</FONT>
				</td>
				<td NOWRAP WIDTH="240px" HEIGHT="20px" bgcolor="<%= MASTER_TABLE_FIELD %>" COLSPAN="2">
					<input type="text" name="txtSyokuzaiCodeFrom" maxlength="13" style="WIDTH:100px"></input>
					～
					<input type="text" name="txtSyokuzaiCodeTo" maxlength="13" style="WIDTH:100px"></input>
				</td>
			</tr>

			<!-- 食材名称 -->
			<tr>
				<td WIDTH="90px" HEIGHT="26px" bgcolor="<% =MASTER_TABLE_TITLE %>">
					<FONT color="white">食材名称</FONT>
				</td>
				<td NOWRAP WIDTH="230px" HEIGHT="20px" bgcolor="<%= MASTER_TABLE_FIELD %>" COLSPAN="2">
					＊<input type="text" name="txtSyokuzaiName" style="WIDTH:70%">＊</input>
				</td>
			</tr>
			<!-- 単価適用区分 -->
			<tr>
				<td WIDTH="90px" HEIGHT="26px" bgcolor="<% =MASTER_TABLE_TITLE %>">
					<FONT color="white">単価適用区分</FONT>
				</td>
				<td NOWRAP WIDTH="230px" HEIGHT="20px" bgcolor="<%= MASTER_TABLE_FIELD %>" COLSPAN="2">
					<input type="radio" name="rdoTankaTekiyouKbn" value="0" onChange="asChangeTankaTekiyouKbn(0);">UP率(%)</input>
					<input type="radio" name="rdoTankaTekiyouKbn" value="1" onChange="asChangeTankaTekiyouKbn(1);">UP金額</input>
					<input type="radio" name="rdoTankaTekiyouKbn" value="2" onChange="asChangeTankaTekiyouKbn(2);" checked>固定金額</input>
					<input type="hidden" name="hidTankaTekiyouKbn" value="2">
				</td>
			</tr>
<!-- add-end 2005/08/08 by H.Abe Rev5.8.8 -->
			
			<!--新単価開始日表示-->
			<%
				call asSet_NewTanka
			%>

		</table>
		</td></tr>
	</form>
    </td></tr>
    </table>
    </body>
    </center>
    </html>

<%
end sub
%>

<%
Sub asSet_NewTanka()
'************************************************************************
'*  関数名　　    : Sub asSet_NewTanka() 
'*  版数　　　    : 001
'*  機能概要　    : 新単価開始日データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：システム日付
'*  更新履歴　    : 2001/05/07 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",4,now))		'システム年 + 4年
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))	'システム年 - 1年
%>	
	<tr>
<!-- add-sta 2005/08/08 by H.Abe Rev5.8.8 -->
		<td nowrap width="60px" rowspan="1" bgcolor="<%= MASTER_TABLE_TITLE %>">
			<FONT COLOR=white><LABEL>更新条件</LABEL></FONT>
		</td>
<!-- add-end 2005/08/08 by H.Abe Rev5.8.8 -->
	   <td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新単価開始日</font>
	   </td>
	   <td nowrap width="230px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
	   <%'年Fromセット%>
			<select size="1" id="NewTanka_Year" name="NewTanka_Year" style="HEIGHT: 20px; WIDTH: 55px" onchange="afGetYoubi();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",now) then		'システム年%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	   <%'月Fromセット%>
			<select size="1" id="NewTanka_Month" name="NewTanka_Month" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",now) then	'システム月%>
					<option value="<%=Right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=Right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
	   <%'日Fromセット%>
			<select size="1" id="NewTanka_Day" name="NewTanka_Day" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",now) then	'システム日%>
					<option value="<%=Right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=Right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="Youbi"></font>
		</td>
	</tr>
	
<%
end sub
%>
	
<%
function afGet_KigyoShiireM()
'************************************************************************
'*  関数名　　    : function afGet_KigyoShiireM() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の企業仕入先データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　    : 2001/05/07 Ver 001 版数を001とする  by 田中
'************************************************************************

	afGet_KigyoShiireM = false	
	
	'M_企業仕入先検索
	'SQL文	
	xStr = "Select 仕入先CD,仕入先略称 from M_企業仕入先 where 企業CD = " & aglngKigyoCd
	xStr = xStr & " order by 仕入先CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrKigyoShiireData,True)
		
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
	
	afGet_KigyoShiireM = true

end function
%>	

<%
function afGet_DaibunruiM()
'************************************************************************
'*  関数名　　    : function afGet_DaibunruiM() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の大分類データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　    : 2001/05/07 Ver 001 版数を001とする  by 田中
'************************************************************************

	afGet_DaibunruiM = false	
	
	'M_大分類検索
	'SQL文	
	xStr = "Select 大分類CD,大分類名称 from M_大分類 where 企業CD = " & aglngKigyoCd
	xStr = xStr & " order by 大分類CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngDaibunruiTotalData,agstrDaibunruiData,True)
		
	select case agstrResultFlg
'	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
'		agintError=1
'		call asErrorHTML()
'		exit function
	case SQL_NG
	'Dbエラー時処理
	'検索データ総数設定
		agintError=99
		call asErrorHTML()
		exit function
	end select	
	
	afGet_DaibunruiM = true

end function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/07 Ver 001 版数を001とする  by 田中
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
