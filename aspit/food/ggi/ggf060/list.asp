<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/05 Ver 001 版数を001とする  by 中本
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

    Dim agstrTenpoDataTbl()		    '店舗名保存配列
    Dim agintTenpoDataCnt		    '店舗名保存配列・件数
    Dim agstrBumonDataTbl()         '部門名保存配列
    Dim agintBumonDataCnt           '部門名保存配列・件数

    Dim agstrNendo					'ｼｽﾃﾑ年度
	Dim agstrGetudo					'ｼｽﾃﾑ月度
    Dim agstrShimeYM_Last			'前回締処理年月
	Dim agintTankaKbn				'単価計算区分(0:最終仕入単価、1:月別総平均単価)
	
	Dim agstrDateN_F				'対象期間FROM
	Dim agstrDateN_T				'対象期間TO
	Dim agstrDateG_F				'対象期間月度FROM
	Dim agstrDateG_T				'対象期間月度TO
	
	Dim agstrZKanriDate_F			'在庫Fで管理している期間の開始日
	Dim agstrZKanriDate_T			'在庫Fで管理している期間の終了日
	
	Dim agstrKessanD				'決算日
    Dim agstrKessanM				'決算月
    Dim agintNendoFlg				'年度ﾌﾗｸﾞ
    Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
    Dim agstrSysDate				'ｼｽﾃﾑ日付
    
    Dim agstrHaikibi				'廃棄日（食材廃棄一覧から引継）
    Dim aglngBumonCd				'部門ｺｰﾄﾞ（食材廃棄一覧から引継）
    Dim agstrBumonNm				'部門名（食材廃棄一覧から引継）
    Dim agintProcFlg				'0:単独起動　1:食材廃棄一覧より起動

    Dim agstrHaikibi_d				'廃棄日のﾃﾞﾌｫﾙﾄ表示（食材廃棄一覧から引継）
    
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
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
    agstrTenpoNm = Session("wk_BrcName")    '店舗名

	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	if Request("hidProcID") = "GGF050" then	
		'廃棄食材一覧より更新モードで遷移時
		agintProcFlg = 1
		agstrHaikibi = Request("hidHaikibi")	'廃棄日
		aglngTenpoCd = Request("hidTenpoCd")	'店舗CD
		agstrTenpoNm = Request("hidTenpoNm")	'店舗名
		aglngBumonCd = Request("hidBumonCd")	'部門CD
		if aglngBumonCd = 0 then				'部門名
			agstrBumonNm = "未設定"	
		else
			agstrBumonNm = Request("hidBumonNm")	
		end if
	else	
		'起動時・廃棄食材一覧より登録モードで遷移時
		agintProcFlg = 0
		if afGetTenpoKbn() = false then exit sub	'店舗区分を取得
		if (agintTenpoKbn = "1") then				'本部の場合のみ店舗マスタの情報取得
		    if afGetTenpo() = false then exit sub
		else
		    Redim agstrTenpoDataTbl(1,0)			'店舗名保存配列
		    agstrTenpoDataTbl(0,0) = aglngTenpoCd
		    agstrTenpoDataTbl(1,0) = agstrTenpoNm
		    agintTenpoDataCnt = 1					'店舗名保存配列・件数
		end if
		if afGetBumon() = false then exit sub		'部門マスタの情報取得
	
		'廃棄食材一覧より登録モードで遷移時
		if Request("hidProcID") = "GGF050_SHINKI" then	
			agstrHaikibi_d = Request("hidHaikibi")	'廃棄日
			if Request("hidTenpoCd") <> "NOSELECT" then '店舗CD 「選択なし」以外を指定時のみ初期値に
				aglngTenpoCd = Request("hidTenpoCd")	
			end if
			if Request("hidBumonCd") <> "NOSELECT" then
				aglngBumonCd = Request("hidBumonCd")	'部門CD 「選択なし」以外を指定時のみ初期値に
			else
				aglngBumonCd = 0
			end if
		else
			agstrHaikibi_d = agstrSysDate	
			aglngBumonCd = 0
		end if	
	end if
	
	'決算月・決算日取得
	if afGetHiduke() = false then exit sub
	
	'在庫コントロールの情報取得
	if afGetControlM() = false then exit sub
	
    'HTML作成
	if agintProcFlg = 1 then	
		call asMakeHTML_Hyoji	'廃棄食材一覧より遷移時は表示のみ
	else
		call asMakeHTML
	end if
		
End Sub

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintIdx
%>
	<!--HTML本文開始-->
	<body onload="afGetYoubi();afSetBumon(<%=agintTenpoKbn%>,<%=aglngBumonCd%>);" onunload="JavaScript:parent.fraTitle.asSyokuzaiWindowChk();">
    <form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件-->
	<table width="420px" border="1" cellspacing="1" cellpadding="2" align="center"
		bordercolor="<% = GG_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" 
		bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		
		<!--廃棄年月日-->
		<tr>
		    <td nowrap width="50px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">廃棄日</font></td>
			<td nowrap width="240px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<select size='1' name='TaisyoYear' style='HEIGHT: 20px; WIDTH: 55px' onclick='afGetYoubi();'>
				<%	for apintIdx = cint(left(agstrSysDate,4)) - ZAIKO_YEARRANGE to cint(left(agstrSysDate,4)) %>
				<%		if apintIdx = cint(left(agstrHaikibi_d,4)) then%>
							<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
				<%		else%>	
							<option value='<% = apintIdx %>'><%=apintIdx%></option>
				<%		end if%>			
				<%	next%></select>&nbsp;年&nbsp;
				
				<select name='TaisyoMonth' size='1' style='HEIGHT: 20px; WIDTH: 40px' onclick='afGetYoubi();'>
				<%	for apintIdx = 1 to 12 
						if apintIdx = cint(mid(agstrHaikibi_d,6,2)) then%>
							<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>
				<%		else%>									
							<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>
				<%		end if%>	 	
				<%	next%></select>&nbsp;月&nbsp;
				
				<select name='TaisyoDay' size='1' style='HEIGHT: 20px; WIDTH: 40px' onclick='afGetYoubi();'>
				<%	for apintIdx = 1 to 31
						if apintIdx = cint(right(agstrHaikibi_d,2)) then%>
							<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>
				<%		else%>									
							<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>
				<%		end if%>	 	

				<%	next %></select>&nbsp;日&nbsp;<font id='TaisyoYobi'></font>&nbsp;</td>

				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="80px">
				<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px" id="reset1" 
					name="btnReset" onclick="reset();afGetYoubi();afSetBumon(<%=agintTenpoKbn%>,<%=aglngBumonCd%>);"></td></tr>
	    <!--店舗データ-->
		<tr> 
			<td width="50px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>店舗名</font></td> 
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %> height="26px">
<% if agintTenpoKbn = "1" then '本部の場合%>	    
				<select name="selTenpo" style="WIDTH:180px" size="1"
				 onchange="afSetBumon(<%=agintTenpoKbn%>,<%=aglngBumonCd%>);">
<% call csMakeList(agstrTenpoDataTbl,0,1,aglngTenpoCd,false,agintTenpoDataCnt) %>
				</select>
<% else %>
        <%=agstrTenpoNm%>
        <input type="hidden" name="selTenpo" value=<%=aglngTenpoCd%>>   
<% end if %>
		</td>
        <!--部門名-->
			<td width="50px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>部門名</font></td>
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %>>
				<select name='selBumon' style='WIDTH:130px' size='1'></select></td></tr>
	</table>	

<!--		<INPUT type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>"> -->
    <input type="hidden" name="hidYM_Getsudo" value="<%= agstrGetudo%>">
    <input type="hidden" name="hidYM_Shime_Last" value="<%= agstrShimeYM_Last%>">
    <input type="hidden" name="hidZKanriDate_F" value="<%= agstrZKanriDate_F%>">
    <input type="hidden" name="hidZKanriDate_T" value="<%= agstrZKanriDate_T%>">
    <input type="hidden" name="hidTankaKbn" value="<%= agintTankaKbn%>">
    <input type="hidden" name="hidKessanD" value="<%= agstrKessanD%>">
    <input type="hidden" name="hidKessanM" value="<%= agstrKessanM%>">
    <input type="hidden" name="hidNendoFlg" value="<%= agintNendoFlg%>">
    <input type="hidden" name="hidGetudoFlg" value="<%= agintGetudoFlg%>">
	<input type="hidden" name="hidProcID" value="<% = Request("hidProcID") %>">
	
	</form>
	</body>
	</html>
<%
End Sub

Sub asMakeHTML_Hyoji()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_Hyoji() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintIdx
%>
	<!--HTML本文開始-->
	<body onload="parent.fraList.frmSearch.submit();">
    <form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件-->
	<table width="420px" border="1" cellspacing="1" cellpadding="2" align="center"
		bordercolor="<% = GG_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" 
		bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		
		<!--廃棄年月日-->
		<tr>
		    <td nowrap width="50px" bgcolor="<% = GG_TABLE_TITLE %>" height="26px">
		    	<font color="white">廃棄日</font></td>
			<td nowrap width="240px" height="26px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
		    	<%= left(agstrHaikibi,4)%>年
			    <input type="hidden" name="TaisyoYear" value="<%= left(agstrHaikibi,4)%>">

		    	<%= right(left(agstrHaikibi,7),2)%>月
			    <input type="hidden" name="TaisyoMonth" value="<%= right(left(agstrHaikibi,7),2)%>">

		    	<%= right(agstrHaikibi,2)%>日 （<%= format(agstrHaikibi,"aaa")%>）
			    <input type="hidden" name="TaisyoDay" value="<%= right(agstrHaikibi,2)%>"></td>
	    <!--店舗データ-->
		<tr> 
			<td width="50px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>店舗名</font></td> 
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %> height="26px">
				<%=agstrTenpoNm%>
				<input type="hidden" name="selTenpo" value=<%=aglngTenpoCd%>></td>
        <!--部門名-->
			<td width="50px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>部門名</font></td>
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %>>
				<%=agstrBumonNm%>
				<input type="hidden" name="selBumon" value=<%=aglngBumonCd%>></td></tr>
	</table>	

<!--		<INPUT type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>"> -->
    <input type="hidden" name="hidYM_Getsudo" value="<%= agstrGetudo%>">
    <input type="hidden" name="hidYM_Shime_Last" value="<%= agstrShimeYM_Last%>">
    <input type="hidden" name="hidZKanriDate_F" value="<%= agstrZKanriDate_F%>">
    <input type="hidden" name="hidZKanriDate_T" value="<%= agstrZKanriDate_T%>">
    <input type="hidden" name="hidTankaKbn" value="<%= agintTankaKbn%>">
    <input type="hidden" name="hidKessanD" value="<%= agstrKessanD%>">
    <input type="hidden" name="hidKessanM" value="<%= agstrKessanM%>">
    <input type="hidden" name="hidNendoFlg" value="<%= agintNendoFlg%>">
    <input type="hidden" name="hidGetudoFlg" value="<%= agintGetudoFlg%>">
	<input type="hidden" name="hidProcID" value="<% = Request("hidProcID") %>">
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
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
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
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpo = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT 店舗CD,店舗名称 "
	apstrSQL =  apstrSQL & " FROM M_店舗 "
	apstrSQL =  apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL =  apstrSQL & " ORDER BY 店舗CD"

	select case cfMkArraySearchData(apstrSQL,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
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
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetBumon = false
	
	'部門マスタからデータ取得
	apstrSQL = "SELECT 店舗CD,部門CD,部門名称"
	apstrSQL = apstrSQL & " FROM M_部門"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " UNION "
	'"未設定"をセット
	apstrSQL = apstrSQL & "SELECT 店舗CD,0 as 部門CD,'未設定' as 部門名称"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 店舗CD,部門CD"

	select case cfMkArraySearchData(apstrSQL,agintBumonDataCnt,agstrBumonDataTbl,True)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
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
'*  更新履歴　: 2002/02/04 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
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
'*  更新履歴　: 2002/01/17 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrShimeDate_F		'締日
	Dim apstrShimeDate_T		'締日
	Dim apstrGetsudoDate_F		'月度From
	Dim apstrGetsudoDate_T		'月度To
	Dim apstrGetudo				'ｼｽﾃﾑ月度
	
	afGetControlM = False

	'コントロールM情報を抽出
	apstrSql = " SELECT 締年月,単価計算区分 FROM M_在庫ｺﾝﾄﾛｰﾙ" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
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
		call csGetGetudo(Format(Dateadd("m",-1,agstrSysDate),"yyyy/mm/dd"),agstrKessanD,agintGetudoFlg,apstrGetudo)
		call csGetGetudoDate(apstrGetudo,agstrKessanD,agintGetudoFlg,apstrGetsudoDate_F,apstrGetsudoDate_T)
		agstrZKanriDate_F = apstrGetsudoDate_F
		call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,apstrGetudo)
		call csGetGetudoDate(apstrGetudo,agstrKessanD,agintGetudoFlg,apstrGetsudoDate_F,apstrGetsudoDate_T)
		agstrZKanriDate_T = apstrGetsudoDate_T
'		agstrZKanriDate_F = "0000/00/00"
'		agstrZKanriDate_T = "9999/99/99"
	else
		'締年月
		agstrShimeYM_Last = apstrData(0,0)
		'在庫Fの管理期間
		call csGetGetudoDate(Format(Dateadd("m",1,agstrShimeYM_Last & "/01"),"yyyy/mm"),agstrKessanD,agintGetudoFlg,apstrGetsudoDate_F,apstrGetsudoDate_T)
		agstrZKanriDate_F = apstrGetsudoDate_F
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
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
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
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.TaisyoYear", _
					"document.frmSearch.TaisyoMonth", _
					"document.frmSearch.TaisyoDay","TaisyoYobi" %>
	return true;
}

//明細部と入力部表示
function afSearch()
{
	var apstrDay;

	//対象年月日妥当チェック
	<% csChkDate "frmSearch.TaisyoYear", "frmSearch.TaisyoMonth", "frmSearch.TaisyoDay" %>
				     
	//在庫管理期間の開始日>=対象日、またはシステム日付<対象日の場合はエラー
	if (afSysDateCompare()==false){return false};

	parent.fraList.frmSearch.action="meisai.asp";
	parent.fraList.frmSearch.target="fraMeisai";
	parent.fraList.frmSearch.submit();

	return true;

}

//システム日付、在庫管理期間の大小比較チェック
function afSysDateCompare()
{
	//ｼｽﾃﾑ日付と比較
    var xTaisyo = document.frmSearch.TaisyoYear.value + "/" + frmSearch.TaisyoMonth.value + "/" + document.frmSearch.TaisyoDay.value;
	if (xTaisyo > "<%=Format(now,"yyyy/mm/dd")%>"){
		alert("未来日付は指定できません");
		return false;
	}

	//在庫管理期間と比較
	var xZKanriDateT = document.frmSearch.hidZKanriDate_T.value;
    if (xTaisyo > xZKanriDateT){    
		alert("在庫管理日付範囲以外の日付は入力できません");
		return false;
	}

	return true;
}

//部門のListBoxｾｯﾄ
function afSetBumon(apintFlg,aplngBumonCd_d)
{
	if (apintFlg==1){
		csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,aplngBumonCd_d,false,false,valBumon,txtBumon,cntBumon);
	}else{
		csChgSecondListValue(frmSearch.selBumon,0,aplngBumonCd_d,false,false,valBumon,txtBumon,cntBumon);
	}

	return true;
}

-->
</script>

