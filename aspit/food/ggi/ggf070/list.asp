<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*                : Rev 12.9.9  閉店対応 by 酒匂
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
    '変数宣言
    Dim aglngKigyoCd			    '所属企業コード
    Dim aglngTenpoCd			    '所属店舗コード
    Dim agstrTenpoNm			    '所属店舗名
    Dim agintTenpoKbn			    '店舗区分【0：店舗 1：本部】
    Dim agintError					'ｴﾗｰ用変数

    Dim agstrTenpoDataTbl()		    '店舗名保存配列
    Dim agintTenpoDataCnt		    '店舗名保存配列・件数
    Dim agstrBumonDataTbl()         '部門名保存配列
    Dim agintBumonDataCnt           '部門名保存配列・件数

    Dim agstrNendo					'ｼｽﾃﾑ年度
	Dim agstrGetudo					'ｼｽﾃﾑ月度
    Dim agstrShimeYM_Last			'前回締処理年月
	Dim agintTankaKbn				'単価計算区分(0:最終仕入単価、1:月別総平均単価)
	Dim apstrGatsudoFr	
	
	Dim agstrDateN_F				'対象期間FROM
	Dim agstrDateN_T				'対象期間TO
	Dim agstrDateG_F				'対象期間月度FROM
	Dim agstrDateG_T				'対象期間月度TO
	
	Dim agstrKessanD				'決算日
    Dim agstrKessanM				'決算月
    Dim agintNendoFlg				'年度ﾌﾗｸﾞ
    Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
    Dim agstrSysDate				'ｼｽﾃﾑ日付

	Dim agstrZKanriDate_T			'在庫Fで管理している期間の終了日

	
    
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
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*            : Rev 12.9.9  閉店対応 by 酒匂
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
    agstrTenpoNm = Session("wk_BrcName")    '店舗名

	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	'入出庫年度の情報取得
	if afGetHiduke() = false then exit sub

	'店舗区分を取得
	if afGetTenpoKbn() = false then exit sub
	
	'本部の場合のみ店舗マスタの情報取得
	if (agintTenpoKbn = "1") then
	    if afGetTenpo() = false then exit sub
	else
	    Redim agstrTenpoDataTbl(1,0)		'店舗名保存配列
	    agstrTenpoDataTbl(0,0) = aglngTenpoCd
	    agstrTenpoDataTbl(1,0) = agstrTenpoNm
        agintTenpoDataCnt = 1		        '店舗名保存配列・件数
    end if
	
	'部門マスタの情報取得
	if afGetBumon() = false then exit sub
		
	'在庫コントロールの情報取得
	if afGetControlM() = false then exit sub
	
    'HTML作成
	call asMakeHTML
	
End Sub

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*            : Rev 12.9.9  閉店対応 by 酒匂
'************************************************************************
	Dim apintIdx
	
	Call csOpenTenpoSubWin
%>
	<!--HTML本文開始-->
	<body onload="afGetYoubiFrom();afGetYoubiTo();afSetBumon(<%=agintTenpoKbn%>);" onunload="afjWinClose();">
    <form action="meisai.asp" method="post" name="frmSearch" target="fraIchiran" onsubmit="return false">
	
	<!--検索条件-->
	<table width="" border="1" cellspacing="1" cellpadding="2" align="center"
		bordercolor="<% = GG_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" 
		bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		
		<!--検索結果表示件数-->
		<tr>
			<td nowrap width="60px" bgcolor="<% = GG_TABLE_TITLE %>">
			    <font color="white">表示件数</font></td>
			<td NOWRAP WIDTH="350px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="<%if agintTenpoKbn="1" then response.write("3") else response.write("2")%>">
				<select id="selHyojiKensuList" name="selHyojiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>
				<font color="black">件</font></td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="210px" align="center">
				<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px" id="reset1" 
					name="btnReset" onclick="reset();afGetYoubiFrom();afGetYoubiTo();afSetBumon(<%=agintTenpoKbn%>);afjWinClose();"></td></tr>
		
		<!--廃棄年月日-->
		<tr>
		    <td nowrap width="" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">廃棄日</font></td>
			<td nowrap width="" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="<%if agintTenpoKbn="1" then response.write("4") else response.write("3")%>">
				<select size='1' name='TaisyoYear_F' style='HEIGHT: 20px; WIDTH: 55px' onclick='afGetYoubiFrom();'>
				<%	for apintIdx = cint(left(agstrSysDate,4)) - ZAIKO_YEARRANGE to cint(left(agstrSysDate,4)) %>
				<%		if apintIdx = cint(left(agstrSysDate,4)) then%>
							<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
				<%		else%>	
							<option value='<% = apintIdx %>'><%=apintIdx%></option>
				<%		end if%>			
				<%	next%></select>&nbsp;年&nbsp;
				
				<select name='TaisyoMonth_F' size='1' style='HEIGHT: 20px; WIDTH: 40px' onclick='afGetYoubiFrom();'>
				<%	for apintIdx = 1 to 12 
						if apintIdx = cint(mid(agstrSysDate,6,2)) then%>
							<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>
				<%		else%>									
							<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>
				<%		end if%>	 	
				<%	next%></select>&nbsp;月&nbsp;
				
				<select name='TaisyoDay_F' size='1' style='HEIGHT: 20px; WIDTH: 40px' onclick='afGetYoubiFrom();'>
				<%	for apintIdx = 1 to 31
						if apintIdx = cint(right(agstrSysDate,2)) then%>
							<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>
				<%		else%>									
							<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>
				<%		end if%>	 	

				<%	next %></select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>&nbsp;～　<br>
				<select size='1' name='TaisyoYear_T' style='HEIGHT: 20px; WIDTH: 55px' onclick='afGetYoubiTo();'>
				<%	for apintIdx = cint(left(agstrSysDate,4)) - ZAIKO_YEARRANGE to cint(left(agstrSysDate,4)) %>
				<%		if apintIdx = cint(left(agstrSysDate,4)) then%>
							<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
				<%		else%>	
							<option value='<% = apintIdx %>'><%=apintIdx%></option>
				<%		end if%>			
				<%	next%></select>&nbsp;年&nbsp;

				<select name='TaisyoMonth_T' size='1' style='HEIGHT: 20px; WIDTH: 40px' onclick='afGetYoubiTo();'>
				<%	for apintIdx = 1 to 12 
						if apintIdx = cint(mid(agstrSysDate,6,2)) then%>
							<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>
				<%		else%>									
							<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>
				<%		end if%>	 	
				<%	next%></select>&nbsp;月&nbsp;

				<select name='TaisyoDay_T' size='1' style='HEIGHT: 20px; WIDTH: 40px' onclick='afGetYoubiTo();'>
				<%	for apintIdx = 1 to 31
						if apintIdx = cint(right(agstrSysDate,2)) then%>
							<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>
				<%		else%>									
							<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>
				<%		end if%>	 	

				<%	next %></select>&nbsp;日&nbsp;<font id='YoubiTo'></font></td></tr>				
				
	    <!--店舗データ-->
		<tr> 
			<td width="" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>店舗名</font></td> 
			<td width="210px" nowrap bgcolor=<% = GG_TABLE_FIELD %> height="26px">
<% if agintTenpoKbn = "1" then '本部の場合%>	    
				<select name="selTenpo" style="WIDTH:100%" size="1" onchange="afSetBumon(<%=agintTenpoKbn%>);">
<% call csMakeList(agstrTenpoDataTbl,0,1,"NOSELECT",true,agintTenpoDataCnt) %>
				</select>
			</td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="80px">
				<input type="button" value="店舗検索" style="HEIGHT:20x; WIDTH:80px" name="btnTenpo" 
				onclick="csOpenTenpoSubWinS('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=apstrGatsudoFr%>','afSetBumon(<%=agintTenpoKbn%>);')">
				
<% else %>
        <%=agstrTenpoNm%>
        <input type="hidden" name="selTenpo" value=<%=aglngTenpoCd%>>   
<% end if %>
		</td>
        <!--部門名-->
			<td width="60px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>部門名</font></td>
			<td nowrap width="210px" bgcolor=<% = GG_TABLE_FIELD %>>
				<select name='selBumon' style='WIDTH:100%' size='1'></select></td></tr>
	</table>	

	<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
    <input type="hidden" name="hidYM_Getsudo" value="<%= agstrGetudo%>">
    <input type="hidden" name="hidYM_Shime_Last" value="<%= agstrShimeYM_Last%>">
    <input type="hidden" name="hidTankaKbn" value="<%= agintTankaKbn%>">
    <input type="hidden" name="hidKessanD" value="<%= agstrKessanD%>">
    <input type="hidden" name="hidKessanM" value="<%= agstrKessanM%>">
    <input type="hidden" name="hidNendoFlg" value="<%= agintNendoFlg%>">
    <input type="hidden" name="hidGetudoFlg" value="<%= agintGetudoFlg%>">
    <input type="hidden" name="hidZKanriDate_T" value="<%= agstrZKanriDate_T%>">
	</form>
	</body>
	</html>
<%
End Sub

function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(apstrSQL,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggf070")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*            : Rev 12.9.9  閉店対応 by 酒匂
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpo = false
	
	'店舗マスタからデータ取得
'	apstrSQL = " SELECT M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
'	apstrSQL = apstrSQL & " left join M_企業修正 "
'	apstrSQL = apstrSQL & "   on  M_店舗.企業CD = M_企業修正.企業CD"
'	apstrSQL = apstrSQL & " left join M_店舗詳細 "
'	apstrSQL = apstrSQL & "   on  M_店舗.企業CD = M_店舗詳細.企業CD "
'	apstrSQL = apstrSQL & "   and M_店舗.店舗CD = M_店舗詳細.店舗CD "	
'	apstrSQL = apstrSQL & " where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
'	apstrSQL = apstrSQL & "       then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'	apstrSQL = apstrSQL & "       else '9999/99/99' end)>='" & apstrGatsudoFr & "'"	
'	apstrSQL = apstrSQL & "   AND M_店舗.企業CD=" & aglngKigyoCd
'	apstrSQL = apstrSQL & "   AND M_店舗.店舗区分=0"

'	if cstr(agintTenpoKbn)<>"1" then
'		apstrSQL = apstrSQL & " AND M_店舗.店舗CD=" & aglngTenpoCd
'	end if
'	apstrSQL = apstrSQL & " ORDER BY 1,2"
	
	select case cfGetTenpo(aglngKigyoCd, apstrGatsudoFr, "" , agintTenpoDataCnt, agstrTenpoDataTbl, true)
		case SQL_NG
		'エラー
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afGetTenpo(list.asp):" & err.Description & "【SQL】cfGetTenpo" , "Error","ggf070")
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			call asErrorHTML(0)
			exit function
		case SQL_SUCCESS

	end select
	
	afGetTenpo = true
End function

function afGetBumon()
'************************************************************************
'*  関数名　　: function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetBumon = false
	
	'部門マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗CD,M_部門.部門CD, M_部門.部門名称"
	apstrSQL = apstrSQL & " FROM M_店舗 INNER JOIN M_部門 ON "
	apstrSQL = apstrSQL & " (M_店舗.店舗CD = M_部門.店舗CD) AND (M_店舗.企業CD = M_部門.企業CD)"
	apstrSQL = apstrSQL & " WHERE M_部門.企業CD=" & aglngKigyoCd
	'apstrSQL = apstrSQL & " AND M_店舗.店舗区分=0" 	
	apstrSQL = apstrSQL & " UNION "
	'"未設定"をセット
	apstrSQL = apstrSQL & "SELECT 店舗CD,0 as 部門CD,'未設定' as 部門名称"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	'apstrSQL = apstrSQL & " AND M_店舗.店舗区分=0" 	
	apstrSQL = apstrSQL & " ORDER BY M_店舗.店舗CD,部門CD"

	select case cfMkArraySearchData(apstrSQL,agintBumonDataCnt,agstrBumonDataTbl,True)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetBumon(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggf070")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valBumon"								        '部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBumon"									        '部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBumon"								        '部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoDataTbl,cgintFirst)					        '配列セット(店舗)
	call csMoveArray(agstrBumonDataTbl,cgintSecond)					        '配列セット(部門)
	call csMakeSecondArray(SQL_SUCCESS,agintTenpoDataCnt,0,0,1,2)	        'Java配列セット
	call csChgSecondListValue
	
	afGetBumon = true

End function
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*            : Rev 12.9.9  閉店対応 by 酒匂
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xGatsudo
	Dim xGatsudoTo	
	
	afGetHiduke = false
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetHiduke(list.asp):" & err.Description & "【SQL】" & apstrSql, "Error","ggf070")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(2)
		exit function
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2)	'決算日
	agstrKessanM = right("00" & apstrData(0,0),2)	'決算月
	agintNendoFlg = apstrData(2,0)					'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)					'月度ﾌﾗｸﾞ
	
	call csGetGetudo(cfSetDatetime,apstrData(1,0),apstrData(3,0),xGatsudo)	'月度取得
	call csGetGetudoDate(xGatsudo,apstrData(1,0),apstrData(3,0),apstrGatsudoFr,xGatsudoTo) '月度開始日取得	
	
	afGetHiduke = true

End function
%>

<%
function afGetControlM()
'************************************************************************
'*  関数名　　: function afGetControlM() 
'*  版数　　　: 001
'*  機能概要　: コントロールM情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrShimeDate_F		'締日
	Dim apstrShimeDate_T		'締日
	Dim apstrGetsudoDate_F		
	Dim apstrGetsudoDate_T		
	Dim apstrGetudo
	
	afGetControlM = False

	'コントロールM情報を抽出
	apstrSql = " SELECT 締年月,単価計算区分 FROM M_在庫ｺﾝﾄﾛｰﾙ" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetControlM(list.asp):" & err.Description & "【SQL】" & apstrSql, "Error","ggf070")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(3)
		exit function
	end select
	
	if IsDate(apstrData(0,0) + "/01") = false then
		'締年月
		agstrShimeYM_Last = "0000/00"
		'在庫Fの管理期間
		call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,apstrGetudo)
		call csGetGetudoDate(apstrGetudo,agstrKessanD,agintGetudoFlg,apstrGetsudoDate_F,apstrGetsudoDate_T)
		agstrZKanriDate_T = apstrGetsudoDate_T
	else
		'締年月
		agstrShimeYM_Last = apstrData(0,0)
		call csGetGetudoDate(Format(Dateadd("m",2,agstrShimeYM_Last & "/01"),"yyyy/mm"),agstrKessanD,agintGetudoFlg,apstrGetsudoDate_F,apstrGetsudoDate_T)
		agstrZKanriDate_T = apstrGetsudoDate_T
	end if
	
	'単価計算区分
	agintTankaKbn = apstrData(1,0)
		
	afGetControlM = true

End function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<script Language="JavaScript">
<!--

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmSearch.TaisyoYear_F", _
					"document.frmSearch.TaisyoMonth_F", _
					"document.frmSearch.TaisyoDay_F","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmSearch.TaisyoYear_T", _
					"document.frmSearch.TaisyoMonth_T", _
					"document.frmSearch.TaisyoDay_T","YoubiTo" %>
	return true;
}

//対象期間チェック（検索ボタン押下時）
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrYF;
	var apstrYT;
	var apstrDay;

	//対象年月日(From,To)妥当チェック
	<% csChkDate "frmSearch.TaisyoYear_F", "frmSearch.TaisyoMonth_F", "frmSearch.TaisyoDay_F" %>
	<% csChkDate "frmSearch.TaisyoYear_T", "frmSearch.TaisyoMonth_T", "frmSearch.TaisyoDay_T" %>
				     
	//対象年月日(From,To)大小比較チェック	
	var xTaisyo_F = document.frmSearch.TaisyoYear_F.value + "/" + frmSearch.TaisyoMonth_F.value + "/" + document.frmSearch.TaisyoDay_F.value;
	var xTaisyo_T = document.frmSearch.TaisyoYear_T.value + "/" + frmSearch.TaisyoMonth_T.value + "/" + document.frmSearch.TaisyoDay_T.value;		
	
	if (xTaisyo_F > xTaisyo_T){
		alert("日付の範囲指定が誤っています");
		document.frmSearch.TaisyoYear_F.focus()
		return false;
	}
		
	//ｼｽﾃﾑ日付と比較
	if (xTaisyo_F > "<%=Format(now,"yyyy/mm/dd")%>"){
		alert("未来日付は指定できません");
		document.frmSearch.TaisyoYear_F.focus()
		return false;
	}
	
	if (xTaisyo_T > "<%=Format(now,"yyyy/mm/dd")%>"){
		alert("未来日付は指定できません");
		document.frmSearch.TaisyoYear_T.focus()
		return false;
	}

	//在庫管理期間と比較
	var xZKanriDateT = document.frmSearch.hidZKanriDate_T.value;
    if (xTaisyo_T > xZKanriDateT){    
		alert("在庫管理日付範囲以外の日付は入力できません");
		document.frmSearch.TaisyoYear_T.focus()
		return false;
	}

	return true;

}

//対象期間チェック（新規ボタン押下時）
function afTaisyobiChk_From()
{
	var apstrChkDate;
	var apstrYF;
	var apstrDay;

	//対象年月日(From)妥当チェック
	<% csChkDate "frmSearch.TaisyoYear_F", "frmSearch.TaisyoMonth_F", "frmSearch.TaisyoDay_F" %>
		
	//ｼｽﾃﾑ日付と比較
	var xTaisyo_F = document.frmSearch.TaisyoYear_F.value + "/" + frmSearch.TaisyoMonth_F.value + "/" + document.frmSearch.TaisyoDay_F.value;
	if (xTaisyo_F > "<%=Format(now,"yyyy/mm/dd")%>"){
		alert("未来日付は指定できません");
		document.frmSearch.TaisyoYear_F.focus()
		return false;
	}
	//在庫管理期間と比較
	var xZKanriDateT = document.frmSearch.hidZKanriDate_T.value;
    if (xTaisyo_F > xZKanriDateT){    
		alert("在庫管理日付範囲以外の日付は入力できません");
		document.frmSearch.TaisyoYear_F.focus()
		return false;
	}

	return true;

}



//部門のListBoxｾｯﾄ
function afSetBumon(apintFlg)
{
	if (apintFlg==1){
		csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,null,true,true,valBumon,txtBumon,cntBumon);
	}else{
		csChgSecondListValue(frmSearch.selBumon,0,null,false,true,valBumon,txtBumon,cntBumon);
	}

	return true;
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}
-->
</script>

