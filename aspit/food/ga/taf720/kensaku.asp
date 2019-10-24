<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
Dim aplngKigyoCd				'企業CD
Dim apintTenpoCd				'店舗CD

Dim apintTenpoKbn				'店舗区分
Dim apstrTenpoTbl()				'店舗格納配列
Dim apintTenpoCnt				'店舗件数

Dim apstrBusyoTbl()				'部署格納配列
Dim apintBusyoCnt				'部署件数

Dim apstrKessanM				'決算月
Dim apintNendoFlg				'年度ﾌﾗｸﾞ
Dim apstrDefNendo				'デフォルト年度
%>


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
-->
</script>

</head>

<%
	call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
	
	aplngKigyoCd = Session("wk_ComCD")
	apintTenpoCd = Session("wk_BrcCD")
	
	'データベース接続
	if cfConnectDatabase=false then
		exit sub
	end if

	'検索条件の店舗ﾃﾞｰﾀ取得
	if afGetTenpo = false then
		exit sub
	end if

	'検索条件の部署ﾃﾞｰﾀ取得
	if afGetBusyo = false then
		exit sub
	end if

	'現在の年度取得
	if afGetNendo = false then
		exit sub
	end if
	
	'HTML作成
	call asMakeHTML
	
	call cfCloseDatabase
	
End Sub
%>


<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
Dim xSql		'SQL文

	afGetTenpo = false
	
	'店舗ｺｰﾄﾞが本部か店舗か判断	
	xSql = "select 店舗区分 from M_店舗" 
	xSql = xSql & " where 企業CD=" & aplngKigyoCd 
	xSql = xSql & "   and 店舗CD=" & apintTenpoCd 
 
	Select Case cfGetSearchData(xSql,apintTenpoKbn,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","taf720")	
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(1)
		exit function
	case SQL_SUCCESS
	end select
	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	xSql = "select 店舗CD,店舗名称" 
	xSql = xSql & " from M_店舗"
	xSql = xSql & " where 企業CD=" & aplngKigyoCd
	xSql = xSql & "   and 店舗区分=0"  '店舗のみ
			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if apintTenpoKbn = "0" then
		xSql = xSql & " and 店舗CD=" & apintTenpoCd
	end if

	xSql = xSql & " order by 店舗CD" 
	
	select case cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoTbl,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","taf720")	
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(1)
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

End function
%>

<%
function afGetBusyo()
'************************************************************************
'*  関数名　　: function afGetBusyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部署ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
Dim xSql		'SQL文
Dim xIdx

	afGetBusyo = false
	
	
	'部署ﾏｽﾀからﾃﾞｰﾀ取得
	xSql = "select 部署CD,部署名称" 
	xSql = xSql & " from M_部署"
	xSql = xSql & " where 企業CD=" & aplngKigyoCd
	xSql = xSql & " order by 部署CD" 
	
	select case cfMkArraySearchData(xSql,apintBusyoCnt,apstrBusyoTbl,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetBusyo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","taf720")	
		call asErrorHTML(SQL_NG)
		exit function

	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(3)
		exit function	
	case SQL_SUCCESS

	end select

	afGetBusyo = true

End function
%>


<%
function afGetNendo()
'************************************************************************
'*  関数名　　: function afGetNendo() 
'*  版数　　　: 001
'*  機能概要　: デフォルト年度取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xDataTbl()
Dim xTempGatsudo

	afGetNendo = false
	
	xSql = "select 決算月,年度ﾌﾗｸﾞ,決算日,月度ﾌﾗｸﾞ from M_企業 "
	xSql = xSql & "where 企業CD=" & aplngKigyoCd

	Select Case cfMkArraySearchData(xSql,xCnt,xDataTbl,false)
	
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetKikan(afGetNendo.asp):" & err.Description & "【SQL】" & xSql, "Error","taf720")
		call asErrorHTML(SQL_NG)
		exit function
		
	case SQL_DATA_NONE
		call asErrorHTML(2)
		exit function
		
	end select
	
	'システム日付の月度取得
	Call csGetGetudo(Format(Now,"yyyy/mm/dd"),xDataTbl(2,0),xDataTbl(3,0),xTempGatsudo)

	'システム日付の年度
	apstrKessanM =  xDataTbl(0,0)
	apintNendoFlg = xDataTbl(1,0)
	apstrDefNendo = cfGetNendo(xTempGatsudo,apstrKessanM,apintNendoFlg)
	
	afGetNendo = true

end function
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
'*  更新履歴　: 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
Dim xIdx

%>
	<!--HTML本文開始-->
	<body>
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="400px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">対象年度</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>">
			<select size="1" name="selYear" style="HEIGHT: 20px; WIDTH: 60px">
				<%for xIdx = apstrDefNendo to apstrDefNendo + 2%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
				<%next%>
			</select> 年度
		</td>
	</tr>
    <%if apintTenpoKbn = "1" then  '本部ﾛｸﾞｲﾝ時%>
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td width="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
			<select size="1" name="selTenpo" style="WIDTH:100%">
				<%for xIdx =0 to ubound(apstrTenpoTbl,2)%>
					<option value="<%=apstrTenpoTbl(0,xIdx)%>"><%=apstrTenpoTbl(1,xIdx)%></option>
				<%next%>
			</select>
		</td>
	</tr>
	<%else                         '店舗ﾛｸﾞｲﾝ時%>
		<input type="hidden" name="selTenpo" value="<%=apintTenpoCd%>">
	<%end if%>
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">部署名</font>
		</td>
		<td width="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
			<select size="4" multiple name="selBusyo" style="WIDTH:100%">
				<option value="NOSELECT" selected>選択無し</option>	
				<%for xIdx =0 to apintBusyoCnt-1%>
					<option value="<%=apstrBusyoTbl(0,xIdx)%>"><%=apstrBusyoTbl(1,xIdx)%></option>
				<%next%>
			</select>
		</td>
	</tr>
	</table>
		
		<input type="hidden" name="hidPhase"    value="0">
		<input type="hidden" name="hidBusyoCnt" value="<%=apintBusyoCnt%>">
		<input type="hidden" name="hidKessanM"  value="<%=apstrKessanM%>">
		<input type="hidden" name="hidNendoFlg" value="<%=apintNendoFlg%>">
	</form>
	</body>
	</html>
<%
End Sub
%>

<%
Sub asErrorHTML(vErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		//top.location.href = "error.asp?errorCd=<% = vErrCd %>";
		parent.location.href = "error.asp?errorCd=<% = vErrCd %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>


