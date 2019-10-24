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
'*  ファイル名　	: list.asp
'*  版数　　　　	: 001
'*  機能概要　　	: 検索部表示
'*  備考　　　　	:
'*  更新履歴　　	: 2004/04/19 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//曜日名表示
function afGetYoubi()
{
	
	<% csGetDayname "document.frmSearch.hidNen", _
					"document.frmSearch.hidTuki", _
					"document.frmSearch.hidHi","Youbi" %>
					
					
	return true;
}

//プレビューボタン押下時データ処理
function afPreview_Chk()
{
	if (afTaisyoChk()==false){return false};
	if (document.frmSearch.selTenpoList.value==''){
		alert("店舗名を選択してください");
		return false;
	}
	return true;
}		


//-->
</script>
</head>

<%
	
'◆ 変数宣言 ◆
Dim aglngKigyoCd			'引継企業CD
Dim aglngTenpoCd			'引継店舗CD
	
Dim agstrSysDate			'システム日付
Dim agstrDefYear			'システム日付-xTemp日(年)
Dim agstrDefMonth			'システム日付-xTemp日(月)
Dim agstrDefDay				'システム日付-xTemp日(日)
Dim agstrDef				'初期日付
	
Dim agintKbn				'店舗区分【0：店舗 1：本部】
	
Dim agstrTenpoData()		'店舗検索結果データ
Dim aglngTenpoTotalData		'店舗検索データ総数
Dim agstrResultFlg			'検索結果フラグ
	
	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/19 Ver 001 版数を001とする  by 山村
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")	
	
	'システム日付を取得(yyyy/mm/dd)
	agstrSysDate = Left(cfSetDatetime(),10)
	
	'M_店舗より店舗区分を取得【0：店舗 1：本部】
	if afGet_Kbn() = false then exit sub
	if afGet_Kihon() = false then exit sub
	if cint(agintKbn)=1 then
	'本部	
		'M_店舗を検索し、データを配列に格納
		if afGet_TenpoM() = false then exit sub
	end if
	
	call asEditHTML

end Sub

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/19 Ver 001 版数を001とする  by 山村
'************************************************************************

%>
<body onload="afGetYoubi();">

	<table height="100%" width="100%">
	<tr valign="middle"><td align="center">
	<form action="crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
		<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">売上日</font></td>
<%
	call asSet_Date	
%>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" rowspan="2">
				<input type="button" value="入力リセット"  style="WIDTH: 80px" id="reset1" name="btnReset" onclick="reset();afGetYoubi();"></td></tr>
			<!--店舗名-->
<%
	if cint(agintKbn) = 1 then	%>
		<tr>
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">店舗名</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<select size="3" id="TenpoCdList" name="selTenpoList" style="WIDTH:100%" align="left" multiple>
<%
			call csMakeList(agstrTenpoData,0,1,"NOSELECT",true,aglngTenpoTotalData)
%>	
				</select></td></tr>

			<%else%>
				<input type="hidden" name="selTenpoList" value="<% = aglngTenpoCd %>">
			<%end if%>			
		</table>
	</form>
	
    </td></tr>
    </table>
    
</body>
</html>

<%
end sub
%>
<%
Sub asSet_Date()
'************************************************************************
'*  関数名　　: Sub asSet_Date() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の日付データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xFYear		'年始め
Dim xTYear		'年終わり
Dim xNowYear       '現在の年
Dim xNowMonth      '現在の月
Dim xNowDay        '現在の日
Dim xIdx
	
	'年月日セット
	xFYear = DatePart("yyyy",dateadd("yyyy",-1,now))
	xTYear = DatePart("yyyy",dateadd("yyyy",1,now))
    xNowYear = DatePart("yyyy",dateadd("d",-agstrDef,now))
    xNowMonth = DatePart("m",dateadd("d",-agstrDef,now))
    xNowDay = DatePart("d",dateadd("d",-agstrDef,now))

%>	
	<td noWrap width="220px" HEIGHT="26px" bgcolor="<% = SELL_TABLE_FIELD %>">
		<select size="1" id="hidNen" name="hidNen" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetYoubi();">
<%	'年セット
		for xIdx = xFYear to  xTYear
			if cstr(xIdx) = cstr(xNowYear) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%		    else
%>              <option value="<%=xIdx%>"><%=xIdx%></option>
<%		    end if
		next 
%>		</select>年
<%
	'月セット
%>		<select size="1" id="hidTuki" name="hidTuki" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubi();">
<%		for xIdx = 1 to  12
			if cstr(xIdx) = cstr(xNowMonth) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%		    else
%> 		        <option value="<%=xIdx%>"><%=xIdx%></option>
<%		    end if
		next 
%>		</select>月
<%	'日セット
%>		<select size="1" id="hidHi" name="hidHi" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubi();">
<%		for xIdx = 1 to  31
			if cstr(xIdx) = cstr(xNowDay) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%		    else
%> 		        <option value="<%=xIdx%>"><%=xIdx%></option>
<%
		    end if
		next 
%>		</select>日<font id="Youbi"></font></td>
<%
end sub
%>


<%
function afGet_Kbn()
'************************************************************************
'*  関数名　　: function afGet_Kbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2004/04/19 Ver 001 版数を001とする  by 山村
'************************************************************************

	afGet_Kbn = false
	
	'M_店舗より店舗区分を取得
	'SQL文	
	xStr = " SELECT 店舗区分 FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & _
	       " AND 店舗CD=" & aglngTenpoCd 
	
	'検索データの取得
	select case cfGetSearchData(xStr,agintKbn,True)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select	
	
	afGet_Kbn = true
	
end function
%>
 
<%
function afGet_Kihon()
'************************************************************************
'*  関数名　　: afGet_Kihon() 
'*  版数　　　: 001
'*  機能概要　: 売上基本マスタ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2004/04/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGet_Kihon = false
	
	'SQL文
	if cint(agintKbn)=1 then	
		xSql = " SELECT 売上初期日付 FROM M_企業修正 WHERE 企業CD=" & aglngKigyoCd 
	else
		xSql = " SELECT 店舗売上初期日付 FROM M_企業修正 WHERE 企業CD=" & aglngKigyoCd 
	end if
	'検索データの取得
	select case cfGetSearchData(xSql,agstrDef,True)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(20)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select	
	
	afGet_Kihon = true
	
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
'*  更新履歴　    : 2004/04/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	
	
	'◆ 戻り値セット ◆
	afGet_TenpoM = false
	
	'◆ M_店舗検索 ◆
	'SQL文作成
	xSql = " SELECT 店舗CD,店舗名称 FROM M_店舗 " & _
		   " WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=0 " & _
	       " ORDER BY 店舗CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xSql,aglngTenpoTotalData,agstrTenpoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	'◆ 戻り値セット ◆
	afGet_TenpoM = true
	
end function
%>

<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/22 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成	
%>
<script language="JavaScript">
<!--
function afDATA_NONE_HTML()
{
	top.location.href = "error.asp?errorCd=<% = pErrCd %>";
}
//-->
</script>
<body onload="afDATA_NONE_HTML();">
</body>
</html>
<%	
end sub
%>

