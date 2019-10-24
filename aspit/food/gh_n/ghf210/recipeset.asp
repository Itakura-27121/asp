<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : recipeset.asp
'*  版数　　　　　: 001
'*  機能概要　　　: レシピ設定画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
	
	Dim aglngTotalData		'検索データ総数
	Dim agstrTblData()		'検索結果データ
	Dim agblnResultFlg		'検索結果フラグ
	Dim aglngKigyo			'企業コード
	Dim aglngGyotai			'業態コード
	Dim aglngMenu			'メニューコード
	Dim aglngSyoku			'食材コード
	Dim aglngSyokuMEI		'食材名
	Dim aglngTankaTAN		'単価単位
	Dim aglngHacchuIRI		'発注入数
	Dim aglngHacchuTAN		'発注単位
	Dim agstrBaseDay		'基点日

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=ORDER_STYLESHEET%>">
</head>

<SCRIPT Language="JavaScript">
<!--

history.forward(); //ブラウザの戻るボタンを無効化

-->
</script>

<%

	'フォーマット関数呼び出し
	call cfFormatNumber

	'メイン
	call asMain
	
sub asMain()
	
	Dim apstrPhase

	'セッションチェック
	if not cfSessionChk then exit sub

	'対象データを配列に格納・表示する
	call asMakeData

End sub
%>

<%
Sub asMakeData()
'************************************************************************
'*  関数名　: Sub asMakeData() 
'*  版数　　　: 001
'*  機能概要　: データを変数に格納する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/30 Ver 001 版数を001とする  by toho大森
'*			  : Rev 11.6.23 
'************************************************************************
	Dim apstrSql
	Dim apstrDate		'日付
	Dim xRow

	Dim xTenpoMenuFlg
	Dim xTenpoCd
	DIm xStrWk
	
	'初期クリア
	Erase agstrTblData
	aglngTotalData = 0

	'◆変数セット
	'企業コード
	aglngKigyo     = Session("wk_ComCD")

	'業態コード
	aglngGyotai    = Request("hdnGyotaiCD")
	aglngGyotai    = 0
	'メニューコード
	aglngMenu      = Request("hdnMenuCD")
	aglngMenu      = 0
	'食材コード
	aglngSyoku     = Request("hdnSyokuCD")
	'食材名
	aglngSyokuMEI  = Request("hdnSyokuMEI")
	'単価単位
	aglngTankaTAN  = Request("hdnTankaTAN")
	'発注入数
	aglngHacchuIRI = Request("hdnHacchuIRI")
	'発注単位
	aglngHacchuTAN = Request("hdnHacchuTAN")
	'基点日
	agstrBaseDay   = Request("hdnBaseDay")

	'***************************
	'	ワークファイルをSELECT
	'***************************
	
	
	xTenpoCd = Request("hidTenpoCD")

	'■店舗ﾒﾆｭｰの存在確認
	apstrSql = ""
	apstrSql = apstrSql	& "SELECT 店舗CD"
	apstrSql = apstrSql	&  " FROM M_店舗ﾒﾆｭｰ"
	apstrSql = apstrSql	& " WHERE 企業CD = " & aglngKigyo
	apstrSql = apstrSql	&	" AND 店舗CD = " & cint(xTenpoCd)

	xTenpoMenuFlg = cfGetSearchData(apstrSql,xStrWk,true)
	select case xTenpoMenuFlg
		Case SQL_NG
			'--- ｴﾗｰ
			call asErrorHTML_DATA(SQL_NG)
			Exit sub
	end select
	
''	xTenpoCd = 0

	'■明細表示データの取得
	If xTenpoMenuFlg = SQL_SUCCESS Then
	
		apstrSql = ""
		apstrSql = apstrSql & " select 企業CD, 店舗CD_0, ﾒﾆｭｰCD_0, 食材CD, 食材名, 単価, 発注入数, 発注単価, ﾒﾆｭｰCD, ﾒﾆｭｰ名称, "
		apstrSql = apstrSql & 		 " sum(数量0), sum(数量1), sum(数量2), sum(数量3), sum(数量4), sum(数量5), sum(数量6)"
		apstrSql = apstrSql & " from ("
		
		apstrSql = apstrSql & "SELECT " & aglngKigyo & " as 企業CD, 0 as 店舗CD_0, " & aglngMenu & " as ﾒﾆｭｰCD_0, '"
		apstrSql = apstrSql & aglngSyoku & "' as 食材CD, '" & aglngSyokuMEI & "' as 食材名, '" & aglngTankaTAN & "' as 単価, "
		apstrSql = apstrSql & aglngHacchuIRI & " as 発注入数, '" & aglngHacchuTAN & "' as 発注単価, "
		apstrSql = apstrSql & "M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD as ﾒﾆｭｰCD, ﾒﾆｭｰ名称 as ﾒﾆｭｰ名称, "
		apstrSql = apstrSql & "ceiling(予定数0.訂正数量/" & aglngHacchuIRI & ") as 数量0, "
		apstrSql = apstrSql & "ceiling(予定数1.訂正数量/" & aglngHacchuIRI & ") as 数量1, "
		apstrSql = apstrSql & "ceiling(予定数2.訂正数量/" & aglngHacchuIRI & ") as 数量2, "
		apstrSql = apstrSql & "ceiling(予定数3.訂正数量/" & aglngHacchuIRI & ") as 数量3, "
		apstrSql = apstrSql & "ceiling(予定数4.訂正数量/" & aglngHacchuIRI & ") as 数量4, "
		apstrSql = apstrSql & "ceiling(予定数5.訂正数量/" & aglngHacchuIRI & ") as 数量5, "
		apstrSql = apstrSql & "ceiling(予定数6.訂正数量/" & aglngHacchuIRI & ") as 数量6 "
		
		apstrSql = apstrSql & "FROM M_店舗ﾚｼﾋﾟ "
		apstrSql = apstrSql & "INNER JOIN M_店舗ﾒﾆｭｰ "
		apstrSql = apstrSql & "  ON  M_店舗ﾒﾆｭｰ.企業CD = M_店舗ﾚｼﾋﾟ.企業CD "
		apstrSql = apstrSql & "  AND M_店舗ﾒﾆｭｰ.店舗CD = M_店舗ﾚｼﾋﾟ.店舗CD "
		apstrSql = apstrSql & "  AND convert(varchar,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD) = M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD "
		
		apstrSql = apstrSql & " inner join H_ﾒﾆｭｰ予測F"
		apstrSql = apstrSql &  " on M_店舗ﾒﾆｭｰ.企業CD = H_ﾒﾆｭｰ予測F.企業CD"
		apstrSql = apstrSql & " AND M_店舗ﾒﾆｭｰ.店舗CD = H_ﾒﾆｭｰ予測F.店舗CD"
		apstrSql = apstrSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = convert(varchar,H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD)"
		apstrSql = apstrSql & " AND H_ﾒﾆｭｰ予測F.納品日 between '" & Format(agstrBaseDay,"yyyy/mm/dd") & "' and '" & Format(DateAdd("d",6,agstrBaseDay),"yyyy/mm/dd") & "'"
		
		for xRow = 0 To 6
			apstrSql = apstrSql & " LEFT JOIN H_ﾒﾆｭｰ予測訂正F"
			apstrSql = apstrSql & " 予定数" & xRow
			apstrSql = apstrSql &  " ON M_店舗ﾚｼﾋﾟ.企業CD = 予定数" & xRow & ".企業CD"
			apstrSql = apstrSql & " AND M_店舗ﾚｼﾋﾟ.食材CD = 予定数" & xRow & ".企業食材CD"
			
			apstrSql = apstrSql & " AND H_ﾒﾆｭｰ予測F.納品日 = 予定数" & xRow & ".納品日"
			
			apstrSql = apstrSql & " AND 予定数" & xRow & ".納品日 = '" & Format(DateAdd("d",xRow,agstrBaseDay),"yyyy/mm/dd") & "'"
			apstrSql = apstrSql & " AND 予定数" & xRow & ".店舗CD IN (SELECT 店舗CD FROM M_店舗 WHERE 店舗CD = M_店舗ﾚｼﾋﾟ.店舗CD)"
			apstrSql = apstrSql & " AND 予定数" & xRow & ".企業食材CD = '" & aglngSyoku & "'"
		next
		apstrSql = apstrSql & "WHERE M_店舗ﾚｼﾋﾟ.企業CD = " & aglngKigyo & " "
		apstrSql = apstrSql & "AND   M_店舗ﾚｼﾋﾟ.食材CD = '" & aglngSyoku & "' "	
		
		apstrSql = apstrSql & " ) AAA"
		apstrSql = apstrSql & " group by 企業CD, 店舗CD_0, ﾒﾆｭｰCD_0, 食材CD, 食材名, 単価, 発注入数, 発注単価, ﾒﾆｭｰCD, ﾒﾆｭｰ名称"

	else
		apstrSql = ""
		apstrSql = apstrSql & " select 企業CD, 業態CD_0, ﾒﾆｭｰCD_0, 食材CD, 食材名, 単価, 発注入数, 発注単価, ﾒﾆｭｰCD, ﾒﾆｭｰ名称, "
		apstrSql = apstrSql & 		 " sum(数量0), sum(数量1), sum(数量2), sum(数量3), sum(数量4), sum(数量5), sum(数量6)"
		apstrSql = apstrSql & " from ("

		apstrSql = apstrSql & "SELECT " & aglngKigyo & " as 企業CD, " & aglngGyotai & " as 業態CD_0, " & aglngMenu & " as ﾒﾆｭｰCD_0, '"
		apstrSql = apstrSql & aglngSyoku & "' as 食材CD, '" & aglngSyokuMEI & "' as 食材名, '" & aglngTankaTAN & "' as 単価, "
		apstrSql = apstrSql & aglngHacchuIRI & " as 発注入数, '" & aglngHacchuTAN & "' as 発注単価, "
		apstrSql = apstrSql & "M_ﾚｼﾋﾟ.ﾒﾆｭｰCD as ﾒﾆｭｰCD, ﾒﾆｭｰ名称 as ﾒﾆｭｰ名称, "
		apstrSql = apstrSql & "ceiling(予定数0.訂正数量/" & aglngHacchuIRI & ") as 数量0, "
		apstrSql = apstrSql & "ceiling(予定数1.訂正数量/" & aglngHacchuIRI & ") as 数量1, "
		apstrSql = apstrSql & "ceiling(予定数2.訂正数量/" & aglngHacchuIRI & ") as 数量2, "
		apstrSql = apstrSql & "ceiling(予定数3.訂正数量/" & aglngHacchuIRI & ") as 数量3, "
		apstrSql = apstrSql & "ceiling(予定数4.訂正数量/" & aglngHacchuIRI & ") as 数量4, "
		apstrSql = apstrSql & "ceiling(予定数5.訂正数量/" & aglngHacchuIRI & ") as 数量5, "
		apstrSql = apstrSql & "ceiling(予定数6.訂正数量/" & aglngHacchuIRI & ") as 数量6 "

		apstrSql = apstrSql & "FROM M_ﾚｼﾋﾟ "
		apstrSql = apstrSql & "INNER JOIN M_ﾒﾆｭｰ "
		apstrSql = apstrSql & "  ON  M_ﾒﾆｭｰ.企業CD = M_ﾚｼﾋﾟ.企業CD "
		apstrSql = apstrSql & "  AND M_ﾒﾆｭｰ.業態CD = M_ﾚｼﾋﾟ.業態CD "
		apstrSql = apstrSql & "  AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD = M_ﾚｼﾋﾟ.ﾒﾆｭｰCD "

		apstrSql = apstrSql & " inner join H_ﾒﾆｭｰ予測F"
		apstrSql = apstrSql &  " on M_ﾒﾆｭｰ.企業CD = H_ﾒﾆｭｰ予測F.企業CD"
		apstrSql = apstrSql & " AND H_ﾒﾆｭｰ予測F.店舗CD = " & xTenpoCd
		apstrSql = apstrSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = convert(varchar,H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD)"
		apstrSql = apstrSql & " AND H_ﾒﾆｭｰ予測F.納品日 between '" & Format(agstrBaseDay,"yyyy/mm/dd") & "' and '" & Format(DateAdd("d",6,agstrBaseDay),"yyyy/mm/dd") & "'"

		for xRow = 0 To 6
			apstrSql = apstrSql & _
			   " LEFT JOIN H_ﾒﾆｭｰ予測訂正F 予定数" & xRow & " " & _
			   "    ON M_ﾚｼﾋﾟ.企業CD = 予定数" & xRow & ".企業CD " & _
			   "   AND M_ﾚｼﾋﾟ.食材CD = 予定数" & xRow & ".企業食材CD " & _
			   
			   " AND H_ﾒﾆｭｰ予測F.納品日 = 予定数" & xRow & ".納品日" &_
			   
			   
			   "   AND 予定数" & xRow & ".納品日 = '" & Format(DateAdd("d",xRow,agstrBaseDay),"yyyy/mm/dd") & "' " & _
			   "   AND 予定数" & xRow & ".店舗CD = " & xTenpoCd & _
			   "   AND 予定数" & xRow & ".企業食材CD = '" & aglngSyoku & "' " 
		next
		apstrSql = apstrSql & "WHERE M_ﾚｼﾋﾟ.企業CD = " & aglngKigyo & " "
		apstrSql = apstrSql & "AND   M_ﾚｼﾋﾟ.食材CD = '" & aglngSyoku & "' "
		
		apstrSql = apstrSql & " ) AAA"
		apstrSql = apstrSql & " group by 企業CD, 業態CD_0, ﾒﾆｭｰCD_0, 食材CD, 食材名, 単価, 発注入数, 発注単価, ﾒﾆｭｰCD, ﾒﾆｭｰ名称"		
	end if

	'検索結果を配列に格納
	agblnResultFlg =  cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,True)

	select case agblnResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML_DATA(SQL_DATA_DEL)
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
	case else
		'HTML文作成
		'明細表示
		call asKekkaTbl
	end select	


End sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apintCounter	'ループカウンタ

%>		
	<BODY>
	<form method="post" name="frmKoushin" target="fraRecipeMeisai" onsubmit="return false">
	
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=100%>
		<TR>
		<TD width=80% align=center style="WIDTH: 80%">
			<TABLE  ALIGN="center" width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
				   bordercolor		=<%=ORDER_TABLE_BORDERCOLOR%> 
				   bordercolordark	=<%=ORDER_TABLE_BORDERCOLORDARK%> 
				   bordercolorlight	=<%=ORDER_TABLE_BORDERCOLORLIGHT%>>
				<TR>		
					<TD NOWRAP ALIGN="center" bgcolor=<%=ORDER_TABLE_TITLE%> height=21px>
						<FONT color=white>件数：</FONT>
						<FONT color=white><STRONG><%=aglngTotalData%></STRONG></FONT>
						<FONT color=white>件	</FONT></TD>
				</TR>	
			</TABLE></TD>
		</TR>
	</TABLE>		
			
	<TABLE WIDTH="650px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0"
		   bordercolor		=<%=ORDER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<%=ORDER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<%=ORDER_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td noWrap width="100px" height="26px" bgcolor=<%=ORDER_TABLE_TITLE%>
				ALIGN="center"><font color="white">食材コード</font></td>
			<td noWrap width="200px" height="26px" bgcolor=<%=ORDER_TABLE_TITLE%> 
				ALIGN="center"><font color="white">食材名</font></td>
			<td noWrap width="100px" height="26px" bgcolor=<%=ORDER_TABLE_TITLE%> 
				ALIGN="center" colspan=2><font color="white">在庫単位</font></td>
			<td noWrap width="100px" height="26px" bgcolor=<%=ORDER_TABLE_TITLE%> 
				ALIGN="center" colspan=2><font color="white">発注入数</font></td>
			<td noWrap width="150px" height="26px" bgcolor=<%=ORDER_TABLE_TITLE%> 
				ALIGN="center" colspan=3><font color="white">発注単位</font></td>
		</tr>
		<tr>
			<!--食材コード-->
			<td noWrap width="100px" height="26px" 
									bgcolor=<%=ORDER_TABLE_FIELD%>	ALIGN="right">
				<%=cfSetZero(agstrTblData(3,apintCounter))%></td>
			<!--食材名-->
			<td noWrap width="200px" height="26px"
									bgcolor=<%=ORDER_TABLE_FIELD%>	ALIGN="left">
				<%=cfSetSpace(agstrTblData(4,apintCounter))%></td>
			<!--在庫単位-->
			<td noWrap width="100px" height="26px" colspan=2
									bgcolor=<%=ORDER_TABLE_FIELD%>	ALIGN="center">
				<%=cfSetSpace(agstrTblData(5,apintCounter))%></td>
			<!--発注入数-->
			<td noWrap width="100px" height="26px" colspan=2
									bgcolor=<%=ORDER_TABLE_FIELD%> ALIGN="right">
				<%=FormatNumber(cfSetZero(agstrTblData(6,apintCounter)),3,-1)%></td>
			<!--発注単位-->
			<td noWrap width="150px" height="26px" colspan=3
									bgcolor=<%=ORDER_TABLE_FIELD%>	ALIGN="center">
				<%=cfSetSpace(agstrTblData(7,apintCounter))%></td>
		</tr>
		<tr>
			<td noWrap width="100px" height="26px" bgcolor=<%=ORDER_TABLE_TITLE%> 
				ALIGN="center"><font color="white">メニューCD</font></td>
			<td noWrap width="200px" height="26px" bgcolor=<%=ORDER_TABLE_TITLE%> 
				ALIGN="center"><font color="white">メニュー名</font></td>
			<td nowrap width="50px"  height="26px" bgcolor=<% = ORDER_TABLE_TITLE %>
				ALIGN="center"><font color="white"><%=right(agstrBaseDay,5)%>
				<br>(<%=WeekDayName(WeekDay(agstrBaseDay),true)%>)</font></td>
			<td nowrap width="50px"  height="26px" bgcolor=<% = ORDER_TABLE_TITLE %>
				ALIGN="center"><font color="white"><%=right(Format(dateadd("d",1,agstrBaseDay),"yyyy/mm/dd"),5)%>
				<br>(<%=WeekDayName(WeekDay(dateadd("d",1,agstrBaseDay)),true)%>)</font></td>
			<td nowrap width="50px"  height="26px" bgcolor=<% = ORDER_TABLE_TITLE %>
				ALIGN="center"><font color="white"><%=right(Format(dateadd("d",2,agstrBaseDay),"yyyy/mm/dd"),5)%>
				<br>(<%=WeekDayName(WeekDay(dateadd("d",2,agstrBaseDay)),true)%>)</font></td>
			<td nowrap width="50px"  height="26px" bgcolor=<% = ORDER_TABLE_TITLE %>
				ALIGN="center"><font color="white"><%=right(Format(dateadd("d",3,agstrBaseDay),"yyyy/mm/dd"),5)%>
				<br>(<%=WeekDayName(WeekDay(dateadd("d",3,agstrBaseDay)),true)%>)</font></td>
			<td nowrap width="50px"  height="26px" bgcolor=<% = ORDER_TABLE_TITLE %>
				ALIGN="center"><font color="white"><%=right(Format(dateadd("d",4,agstrBaseDay),"yyyy/mm/dd"),5)%>
				<br>(<%=WeekDayName(WeekDay(dateadd("d",4,agstrBaseDay)),true)%>)</font></td>
			<td nowrap width="50px"  height="26px" bgcolor=<% = ORDER_TABLE_TITLE %>
				ALIGN="center"><font color="white"><%=right(Format(dateadd("d",5,agstrBaseDay),"yyyy/mm/dd"),5)%>
				<br>(<%=WeekDayName(WeekDay(dateadd("d",5,agstrBaseDay)),true)%>)</font></td>
			<td nowrap width="50px"  height="26px" bgcolor=<% = ORDER_TABLE_TITLE %>
				ALIGN="center"><font color="white"><%=right(Format(dateadd("d",6,agstrBaseDay),"yyyy/mm/dd"),5)%>
				<br>(<%=WeekDayName(WeekDay(dateadd("d",6,agstrBaseDay)),true)%>)</font></td>
		</tr>
<%
		for apintCounter = 0 to ubound(agstrTblData,2)
%>
			<tr>
				<!--メニューコード-->
				<td noWrap width="100px" height="26px" 
					bgcolor=<%=ORDER_TABLE_FIELD%>	ALIGN="right">
					<%=cfSetZero(agstrTblData(8,apintCounter))%></td>
				<!--メニュー名-->
				<td noWrap width="200px" height="26px"
					bgcolor=<%=ORDER_TABLE_FIELD%>	ALIGN="left">
					<%=cfSetSpace(agstrTblData(9,apintCounter))%></td>
				<!--使用数量1-->
				<td noWrap width="50px" height="26px"
					bgcolor=<%=ORDER_TABLE_FIELD%>	ALIGN="center">
					<%=cfSetSpace(agstrTblData(10,apintCounter))%></td>
				<!--使用数量2-->
				<td noWrap width="50px" height="26px"
					bgcolor=<%=ORDER_TABLE_FIELD%>	ALIGN="center">
					<%=cfSetSpace(agstrTblData(11,apintCounter))%></td>
				<!--使用数量3-->
				<td noWrap width="50px" height="26px"
					bgcolor=<%=ORDER_TABLE_FIELD%>	ALIGN="center">
					<%=cfSetSpace(agstrTblData(12,apintCounter))%></td>
				<!--使用数量4-->
				<td noWrap width="50px" height="26px"
					bgcolor=<%=ORDER_TABLE_FIELD%>	ALIGN="center">
					<%=cfSetSpace(agstrTblData(13,apintCounter))%></td>
				<!--使用数量5-->
				<td noWrap width="50px" height="26px"
					bgcolor=<%=ORDER_TABLE_FIELD%>	ALIGN="center">
					<%=cfSetSpace(agstrTblData(14,apintCounter))%></td>
				<!--使用数量6-->
				<td noWrap width="50px" height="26px"
					bgcolor=<%=ORDER_TABLE_FIELD%>	ALIGN="center">
					<%=cfSetSpace(agstrTblData(15,apintCounter))%></td>
				<!--使用数量7-->
				<td noWrap width="50px" height="26px"
					bgcolor=<%=ORDER_TABLE_FIELD%>	ALIGN="center">
					<%=cfSetSpace(agstrTblData(16,apintCounter))%></td>
			</tr>
<%
		next
%>		
	</TABLE>		
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=100%>
		<tr ALIGN=center ><td ALIGN=center >
			<input type="button" value="閉じる" onclick="parent.window.close();" id=button2 name=button2>
		</td></tr>
	</TABLE>		
	</form>
	</BODY>
	</HTML>
<%
end sub
%>

<%
Sub asErrorHTML_DATA(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
	'HTML作成
%>
	<BODY>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
<%	Select Case apintErrorNumber %>
<%	Case SQL_DATA_NONE %>
		<font color="red"><strong>検索データはありませんでした</strong></font>
<%	Case SQL_NG %>	
		<font color="red"><strong>処理がタイムアウトになりました<BR>時間をおいて再度実行してください</strong></font>	
<%	Case SQL_DATA_DEL %>	
		<font color="red"><strong>ユーザによりデータが削除されています。</strong></font>
<%	end Select%>	
	<BR><BR>
	<input type="button" value="閉じる" onclick="parent.window.close();" id=button2 name=button2>
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>
