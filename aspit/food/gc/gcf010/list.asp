<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/05 Ver 001 版数を001とする  by 大谷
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
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisho_Year","document.frmKensaku.Taisho_Month","document.frmKensaku.Taisho_Day","Youbi" %>
	return true;
}


//社員番号　全角⇒半角
function asToHankaku()
{	
	<% csToHankaku "frmSearch.txtSyainCd" %>
}


-->

</script>


</head>

<%
'変数宣言
Dim aglngKigyoCd			'所属企業コード
Dim aglngTenpoCd			'所属店舗コード
Dim agstrTenpoNm			'所属店舗名
Dim agintTenpoKbn			'店舗区分【0：店舗 1：本部】

Dim agstrTenpoDataTbl()		'店舗名保存配列
Dim agintTenpoDataCnt		'店舗名保存配列・件数
Dim agstrTokuisakiDataTbl()	'得意先名保存配列
Dim agintTokuisakiDataCnt	'得意先名保存配列・件数


Dim agintError				'エラー処理コード
Dim i						'カウンタ
Dim agstrSysDate			'システム日付
Dim agstrSql				'SQL文



	call asMain()
	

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
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	agstrTenpoNm = Session("wk_BrcName")	'店舗名

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate = left(cfSetDatetime(),10)


	'①店舗区分
	if Not (afGetTenpoKbn()) then
		call asErrorHTML
		exit sub
	end if

	'②本部の場合のみ店舗マスタの情報取得
	if (agintTenpoKbn = "1") then

		'店舗マスタ
		if Not (afGetTenpo()) then
			call asErrorHTML
			exit sub
		end if
	
	end if
	

	'③得意先マスタ
	if Not (afGetTokuisaki()) then
		call asErrorHTML
		exit sub
	end if
	
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim aplngYear_First		'年始め
Dim aplngYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintDate
Dim apintYear
Dim apintMonth


	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = left(agstrSysDate,4)
	
	apintYear  = cint(left(agstrSysDate,4))		'当年
	apintMonth = cint(mid(agstrSysDate,6,2))	'当月
	apintDate  = cint(right(agstrSysDate,2))	'当日


%>
	<!--HTML本文開始-->
	<body onload="frmKensaku.Taisho_Year.focus();afGetYoubi();">
	<form action="meisai.asp" method="post" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件ヘッダ-->
	<table align=center height="100%" width="100%">
	<tr><td>

	<!--検索条件-->
	<table WIDTH="300px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align=center
		bordercolor="<% = GC_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = GC_TABLE_BORDERCOLORDARK %>" 
		bordercolorlight="<% = GC_TABLE_BORDERCOLORLIGHT %>">
		
	<!--売上日-->
	<tr height="20px">
		
		<TD WIDTH="60px" bgcolor="<% = GC_TABLE_TITLE %>" nowrap>
			<FONT color="white">売上日</FONT>
		</TD>

		<td noWrap HEIGHT="20px" bgcolor=<% = GC_TABLE_FIELD %> >
			<!--年From-->
			<select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = apintYear then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月From-->
			<select size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  12
		
				if aplngIdx = apintMonth then	'システム月か？%>
					<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
			
			<!--日From-->
			<select size="1" name="Taisho_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = apintDate then	%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<FONT id="Youbi"></FONT>
		</td>
	</tr>
	
	<!--店舗データ-->
	<tr height="20px">
		<td bgcolor="<% = GC_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap>
		<% if (agintTenpoKbn = "1") then %>

			<SELECT name="selTenpo" style="WIDTH: 220px">
				<option value="NOSELECT" selected>選択なし</option>
			
			<%
				for i= 0 to agintTenpoDataCnt - 1
			%>
					<option value="<% = agstrTenpoDataTbl(0,i) %>"><% = agstrTenpoDataTbl(1,i) %></option>
			
			<%
				next
			%>
			</SELECT>
		<% else %>
			<% = agstrTenpoNm %>
			<INPUT type="hidden" name="selTenpo" value="<% = aglngTenpoCd %>">

		<% end if %>


		</td>
	</tr>
	
	<!--得意先データ-->
	<tr height="20px">
		<td bgcolor="<% = GC_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">得意先名</font>
		</td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap>

			<SELECT name="selTokuisaki" style="WIDTH: 220px">
				<option value="NOSELECT" selected>選択なし</option>

			<%
				for i = 0 to agintTokuisakiDataCnt - 1
			%>
					<option value="<% = agstrTokuisakiDataTbl(0,i) %>"><% = agstrTokuisakiDataTbl(1,i) %></option>
			<%
				next
			%>
			</SELECT>
		</td>
	</tr>
	
	<!--伝票番号-->
	<TR height="20px">
		<TD WIDTH="60px" bgcolor="<% = GC_TABLE_TITLE %>" nowrap>
			<FONT color="white">伝票番号</FONT>
		</TD>
		<TD  bgcolor=<% = GC_TABLE_FIELD %>>
			<INPUT type="text" name="txtDenpyoNo" style="WIDTH: 65px;text-align:right"  maxlength=8>
		</TD>
	</TR>
	</table>	
	
	
	</td>
	</tr>
	
	</table>	
	

	<INPUT type="hidden" name="hidKigyoCd"		value="<% = aglngKigyoCd %>">
	<INPUT type="hidden" name="hidTenpoKbn"		value="<% = agintTenpoKbn %>">
	<INPUT type="hidden" name="hidTenpoNm"		value="<% = agstrTenpoNm %>">
	<INPUT type="hidden" name="hidUserId"		value="<% = Session("LogonID") %>">
	<input type="hidden" name="hidPhase"		value="0">			
	<input type="hidden" name="hidExeFlg"		value="99">		

	<input type="hidden" name="hidSysDate" value="<% = agstrSysDate %>">				

	</form>
	</body>

	</html>
<%
End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 0
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetTenpo = false
	
	'企業仕入先マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗CD, M_店舗.店舗名称 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " and M_店舗.店舗区分 = 0" _
			 & "ORDER BY M_店舗.店舗CD"

	select case cfMkArraySearchData(agstrSql,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 0
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo = true
End function
%>

<%
function afGetTokuisaki()
'************************************************************************
'*  関数名　　: function afGetTokuisaki() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の得意先データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetTokuisaki = false
	
	'企業仕入先マスタからデータ取得
	agstrSql = "SELECT M_得意先.得意先CD, M_得意先.得意先名称 " _
			 & "FROM M_得意先 " _
			 & "WHERE M_得意先.企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY M_得意先.得意先CD"

	select case cfMkArraySearchData(agstrSql,agintTokuisakiDataCnt,agstrTokuisakiDataTbl,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTokuisaki = true
	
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
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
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