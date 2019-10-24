<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
	'◆ 変数宣言 ◆
	Dim aglngKigyoCd			'引継企業CD
	Dim aglngMotoTenpoCd		'引継店舗CD(所属店舗)
	
	'検索部
	Dim agintKbn				'店舗区分
	Dim agintKensu				'表示件数	
	Dim agintKensakuHoukou		'検索方向
	Dim agintRcdNumber			'表示データ先頭
	Dim agstrKensakuJyouken		'検索条件
	Dim agstrYearFrom			'対象年(From)		
	Dim agstrMonthFrom			'対象月(From)		
	Dim agstrDayFrom			'対象日(From)		
	Dim agstrYearTo				'対象年(To)				
	Dim agstrMonthTo			'対象月(To)		
	Dim agstrDayTo				'対象日(To)			
	Dim aglngTenpo				'店舗
	Dim agintSyainKbn           '従業員区分		
	Dim aglngSyainCd			'従業員
	Dim agstrSyainNm            '従業員名

	Dim agstrTblData()			'検索結果データ
	Dim aglngTotalData			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	
	Dim aglngGyoCnt				'行番号

	'取得データ列インデックス
	Const COLIDX_SYAINCD = 0		'社員CD
	Const COLIDX_SYAINNM = 1		'氏名
	Const COLIDX_NENGAPPI = 2		'年月日
	Const COLIDX_KINMUKBN = 3		'勤務区分
	Const COLIDX_TENPOCD = 4		'店舗コード
	Const COLIDX_TENPONM = 5		'店舗名称
	Const COLIDX_BUSYOCD = 6		'部署コード
	Const COLIDX_BUSYONM = 7		'部署名称
	Const COLIDX_SYUKKIN = 8		'出勤時間
	Const COLIDX_TAIKIN = 9			'退勤時間
	Const COLIDX_RIYUU = 10			'理由
	Const COLIDX_MOTOTENPOCD = 11   '応援元店舗コード
	Const COLIDX_MOTOTENPONM = 12	'応援元店舗名称
	Const COLIDX_MOTOBUSYOCD = 13   '応援元部署コード
	Const COLIDX_MOTOBUSYONM = 14	'応援元部署名称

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
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
	Dim apstrTemp()
	Dim apintTemp
	Dim apstrToday

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'遷移元のデータを変数に格納
	call agGetMaeGamenData()
	
	'社員名を取得
	if afGetDat_SyainName() = false then exit sub

	'検索データ取得
	if afGetData_ShiftShinseF() = false then exit sub

	'HTML作成
	call asEditHTML()
	
end sub

Sub agGetMaeGamenData()
'************************************************************************
'*  関数名　　: Sub agGetMaeGamenData() 
'*  版数　　　: 001
'*  機能概要　: 遷移元のデータを変数に格納
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
	'引継企業CD
	aglngKigyoCd = Session("wk_ComCD")

	'店舗区分
	agintKbn = Request("hidKbn")	
	'表示件数
	agintKensu = Request("selHyoujiKensuList")	
	'検索方向
	agintKensakuHoukou = Request("hidKensakuHoukou")
	'表示データ先頭
	agintRcdNumber = Request("hidRcdNumber")
	'検索条件
'	agstrKensakuJyouken = Request("radKensakuJyouken")
	'対象年(From)
	agstrYearFrom = Request("selYearFrom")				
	'対象月(From)
	agstrMonthFrom = Request("selMonthFrom")			
	'対象日(From)
	agstrDayFrom = Request("selDayFrom")			
	'対象年(To)
	agstrYearTo = Request("selYearTo")					
	'対象月(To)
	agstrMonthTo = Request("selMonthTo")			
	'対象日(To)
	agstrDayTo = Request("selDayTo")					
	'店舗
	aglngTenpo = Request("selTenpo")					
	'従業員区分
	agintSyainKbn = Request("radSyainKbn")
	'従業員
	aglngSyainCd = Request("txtSyainCd")

	'明細部分の一番左を「№」にしたため追加 Hayashida
	'検索開始レコード位置
	if Request("hidRcdNumber")="" then
		agintRcdNumber=0
	else
		agintRcdNumber = Request("hidRcdNumber")
	end if
end sub

function afGetData_ShiftShinseF()
'************************************************************************
'*  関数名　　: function afGetData_ShiftShinseF() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'*  　　　　　: 2002/03/04 Ver 002 応援元店舗、応援元部署を追加  by 林田
'************************************************************************
	Dim apstrDateFrom	'検索開始日
	Dim apstrDateTo		'検索終了日
	Dim apstrSQL		'SQL
	Dim apstrWhere		'Where文
	
	afGetData_ShiftShinseF = false

	'対象日付の取得
	apstrDateFrom = agstrYearFrom & "/" & agstrMonthFrom & "/" & agstrDayFrom
	apstrDateTo = agstrYearTo & "/" & agstrMonthTo & "/" & agstrDayTo

'Ins Hayashida 2002/03/04 応援元店舗、応援元部署を追加
'応援者のみ応援先店舗、応援先部署を表示する

	'SQL文作成
	apstrSQL = "SELECT E_ｼﾌﾄ申請F.社員CD,M_社員.氏名"
	apstrSQL = apstrSQL & ",E_ｼﾌﾄ申請F.年月日"
	apstrSQL = apstrSQL & ",CASE WHEN E_ｼﾌﾄ申請F.勤務区分=0 THEN 0 ELSE 2 END AS 勤務区分"
	apstrSQL = apstrSQL & ",E_ｼﾌﾄ申請F.店舗CD"
	apstrSQL = apstrSQL & ",CASE WHEN E_ｼﾌﾄ申請F.勤務区分>0 THEN NULL"
	apstrSQL = apstrSQL & "		WHEN 応援元店舗.応援元店舗CD=E_ｼﾌﾄ申請F.店舗CD THEN NULL"
	apstrSQL = apstrSQL & "		ELSE M_店舗.店舗名称 END AS 応援先店舗名称"
	apstrSQL = apstrSQL & ",E_ｼﾌﾄ申請F.部署CD"
	apstrSQL = apstrSQL & ",CASE WHEN E_ｼﾌﾄ申請F.勤務区分>0 THEN NULL"
	apstrSQL = apstrSQL & "		WHEN 応援元店舗.応援元店舗CD=E_ｼﾌﾄ申請F.店舗CD THEN "
	apstrSQL = apstrSQL & "			CASE WHEN 応援元店舗.応援元部署CD=E_ｼﾌﾄ申請F.部署CD THEN NULL "
	apstrSQL = apstrSQL & "			ELSE  M_部署.部署名称 END "
	apstrSQL = apstrSQL & "		ELSE M_部署.部署名称 END AS 応援先部署名称"
	apstrSQL = apstrSQL & ",E_ｼﾌﾄ申請F.出勤時間,E_ｼﾌﾄ申請F.退勤時間"
	apstrSQL = apstrSQL & ",E_ｼﾌﾄ申請F.理由"
	apstrSQL = apstrSQL & ",応援元店舗.応援元店舗CD"
'	apstrSQL = apstrSQL & ",CASE WHEN E_ｼﾌﾄ申請F.勤務区分>0 THEN NULL ELSE 応援元店舗.応援元店舗名称 END AS 応援元店舗名称"
	apstrSQL = apstrSQL & ",応援元店舗.応援元店舗名称 AS 応援元店舗名称"
	apstrSQL = apstrSQL & ",応援元店舗.応援元部署CD,応援元店舗.応援元部署名称"
	apstrSQL = apstrSQL & " FROM (((E_ｼﾌﾄ申請F INNER JOIN M_社員"
	apstrSQL = apstrSQL & " ON (E_ｼﾌﾄ申請F.企業CD=M_社員.企業CD"
	apstrSQL = apstrSQL & " AND E_ｼﾌﾄ申請F.社員CD=M_社員.社員CD))"
	apstrSQL = apstrSQL & " INNER JOIN M_店舗"
	apstrSQL = apstrSQL & " ON (E_ｼﾌﾄ申請F.企業CD=M_店舗.企業CD"
	apstrSQL = apstrSQL & " AND E_ｼﾌﾄ申請F.店舗CD=M_店舗.店舗CD))"
	apstrSQL = apstrSQL & " INNER JOIN M_部署"
	apstrSQL = apstrSQL & " ON (E_ｼﾌﾄ申請F.企業CD=M_部署.企業CD"
	apstrSQL = apstrSQL & " AND E_ｼﾌﾄ申請F.部署CD=M_部署.部署CD))"
	apstrSQL = apstrSQL & "	INNER JOIN" 
	apstrSQL = apstrSQL & "	(SELECT E_ｼﾌﾄ申請F.企業CD,E_ｼﾌﾄ申請F.社員CD"
	apstrSQL = apstrSQL & ",E_ｼﾌﾄ申請F.年月日"
	apstrSQL = apstrSQL & ",E_ｼﾌﾄ申請F.応援元店舗CD,M_店舗.店舗名称 AS 応援元店舗名称"
	apstrSQL = apstrSQL & ",E_ｼﾌﾄ申請F.応援元部署CD,M_部署.部署名称 AS 応援元部署名称"
	apstrSQL = apstrSQL & ",E_ｼﾌﾄ申請F.店舗CD,E_ｼﾌﾄ申請F.部署CD"
	apstrSQL = apstrSQL & "	FROM (E_ｼﾌﾄ申請F"
	apstrSQL = apstrSQL & "	INNER JOIN M_店舗"
	apstrSQL = apstrSQL & "	ON (E_ｼﾌﾄ申請F.応援元店舗CD=M_店舗.店舗CD)"
	apstrSQL = apstrSQL & "	AND (E_ｼﾌﾄ申請F.企業CD=M_店舗.企業CD))"
	apstrSQL = apstrSQL & "	INNER JOIN M_部署"
	apstrSQL = apstrSQL & "	ON (E_ｼﾌﾄ申請F.応援元部署CD=M_部署.部署CD)"
	apstrSQL = apstrSQL & "	AND (E_ｼﾌﾄ申請F.企業CD=M_部署.企業CD)) 応援元店舗"
	apstrSQL = apstrSQL & "	ON (E_ｼﾌﾄ申請F.企業CD=応援元店舗.企業CD"
	apstrSQL = apstrSQL & "	AND E_ｼﾌﾄ申請F.店舗CD=応援元店舗.店舗CD"
	apstrSQL = apstrSQL & "	AND E_ｼﾌﾄ申請F.年月日=応援元店舗.年月日"
	apstrSQL = apstrSQL & "	AND E_ｼﾌﾄ申請F.社員CD=応援元店舗.社員CD"
	apstrSQL = apstrSQL & "	AND E_ｼﾌﾄ申請F.部署CD=応援元店舗.部署CD)"
	apstrSQL = apstrSQL & " WHERE E_ｼﾌﾄ申請F.企業CD=" & aglngKigyoCd

	if aglngTenpo <> "NOSELECT" then
		apstrSQL = apstrSQL & " AND (E_ｼﾌﾄ申請F.店舗CD=" & aglngTenpo
		apstrSQL = apstrSQL & " OR E_ｼﾌﾄ申請F.応援元店舗CD=" & aglngTenpo & ")"
    end if
	select case agintSyainKbn
	case 0
	    apstrSQL = apstrSQL & " AND M_社員.社員区分=0"
	case 1
	    apstrSQL = apstrSQL & " AND M_社員.社員区分<>0"
	end select
	if (Not aglngSyainCd = "") then
		apstrSQL = apstrSQL & " AND E_ｼﾌﾄ申請F.社員CD=" & aglngSyainCd
	end if

' Del 2002/03/04 Hayashida 	
	'検索条件
'	if (agstrKensakuJyouken="0") then
	'年月日
'		apstrSQL = apstrSQL & " AND E_ｼﾌﾄ申請F.年月日='" & apstrDateFrom & "'"
'		apstrSQL = apstrSQL & " ORDER BY E_ｼﾌﾄ申請F.社員CD"
'	else
	'従業員
		apstrSQL = apstrSQL & " AND E_ｼﾌﾄ申請F.年月日 BETWEEN '" & apstrDateFrom & "'"
		apstrSQL = apstrSQL & " AND '" & apstrDateTo & "'"
'		apstrSQL = apstrSQL & " ORDER BY E_ｼﾌﾄ申請F.年月日"
		apstrSQL = apstrSQL & " ORDER BY E_ｼﾌﾄ申請F.年月日,E_ｼﾌﾄ申請F.社員CD"
'	end if

	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(apstrSQL,agintKensakuHoukou,agintKensu,agintRcdNumber,aglngTotalData,agstrTblData,true)

	select case agstrResultFlg	
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'エラー時
		call asErrorHTML(99)
		exit function	
	end select

	afGetData_ShiftShinseF = true
	
end function

function afGetDat_SyainName()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 社員名の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL        'SQL
    Dim apstrResutl     '結果
    
    afGetDat_SyainName = false
    
    if aglngSyainCd = "" then
        agstrSyainNm = "　"
        afGetDat_SyainName = true
        exit function
    end if
    
    apstrSQL = "SELECT 氏名 FROM M_社員"
    apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 社員CD = " & aglngSyainCd
    
    select case cfGetSearchData(apstrSQL,apstrResutl,true)
    case SQL_SUCCESS
        agstrSyainNm = apstrResutl
    case SQL_DATA_NONE
        agstrSyainNm = "　"
    case SQL_NG
		call asErrorHTML(99)
        exit function
    end select
    
    afGetDat_SyainName = true
    
end function

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
	Dim apintIdx		'ループカウンタ
		
	'HTML文作成
	%>
<body onload="afDispSyainNm();">
	<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<!--ボタン・件数部-->
	<%
	'ページ判定処理
	select case agstrResultFlg
	'初回検索時,残りデータ無しの処理
	case BUTTON_NONE
	%>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%">　
					<label style="WIDTH: 75px" width="75px"></label></td>
	<%
	'最後のページのときの処理
	case BUTTON_BACK
	%>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%" align="right">　
					<input type="button" value="前のデータ" name="btnBefore" style="HEIGHT: 23px; WIDTH: 75px" width="75px" 
						onclick="afMeisaiChange(2);"></td>
	<%
	'途中のページのときの処理
	case BUTTON_BOTH
	%>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%" align="right">　
					<input type="button" value="前のデータ" name="btnBefore" style="HEIGHT: 23px; WIDTH: 75px" width="75px" 
						onclick="afMeisaiChange(2);"></td>
	<%
	'最初のページのときの処理
	case BUTTON_NEXT
	%>
		<center>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%" align="right">　
					<label style="WIDTH: 75px" width="75px">
					</label></td>
	<%
	end select
	%>
				<td width="50%" align="center">
					<table width="200px" border="1" cellspacing="0" cellpadding="0"
						   bordercolor		="<% = GE_TABLE_BORDERCOLOR %>" 
						   bordercolordark	="<% = GE_TABLE_BORDERCOLORDARK %>" 
						   bordercolorlight	="<% = GE_TABLE_BORDERCOLORLIGHT %>">
							<tr height="23px">		
							<td nowrap align="center" bgcolor="<% = GE_TABLE_TITLE %>">
								<font color="white">件数：</font>
								<font color="white"><strong><% = aglngTotalData %></strong></font>
								<font color="white">件（<% = agintRcdNumber/agintKensu+1%> / <% = (Clng(aglngTotalData)+agintKensu-1)\agintKensu %>ページ）</font></td></tr>	
					</table></td>
				<td width="25%" align="left">

	<%if (agstrResultFlg = BUTTON_BOTH) or (agstrResultFlg = BUTTON_NEXT) then%>
				<input type="button" value="次のデータ" name="btnAfter" style="HEIGHT: 23px; WIDTH: 75px" width="75px" 
					onclick="afMeisaiChange(1);">
				</td></tr>
		</table>			
	<%else%>
				</td></tr>
		</table>			
	<%end if%>

		</table>
		<table width="100%" border="1" cellspacing="0" cellpadding="0"
			   bordercolor		="<% = GE_TABLE_BORDERCOLOR %>" 
			   bordercolordark	="<% = GE_TABLE_BORDERCOLORDARK %>" 
			   bordercolorlight	="<% = GE_TABLE_BORDERCOLORLIGHT %>">
<%' if agstrKensakuJyouken = "0" then %>
			<!--見出し部-->
			<tr height="20px">
			<!-- Ins Hayashida 明細レイアウト変更 -S- -->
				<td nowrap width="4%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">No.</font></td>
				<td nowrap width="3%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">日<br>付</font></td>
				<td width="3%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">曜<br>日</font></td>
			<!-- Ins Hayashida 明細レイアウト変更 -E- -->
				<td nowrap width="8%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">従業員</font></td>
				<td width="3%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">区<br>分</font></td>
				<td width="12%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">応援先<br>店舗名</font></td>
				<td width="8%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">応援先<br>部署名</font></td>
				<td width="12%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">応援元<br>店舗名</font></td>
				<td width="8%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">応援元<br>部署名</font></td>
				<td nowrap width="5%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">出勤</font></td>
				<td nowrap width="5%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">退勤</font></td>
			<!-- Del Hayashida 明細レイアウト変更 -S- -->
				<!--<td nowrap width="5%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">労働</font></td>-->
			<!-- Del Hayashida 明細レイアウト変更 -E- -->
				<td width="25%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color=white>理由</font></td></tr>
<%
		'ループカウンタに「0」をセット
		apintIdx = 0
		'行番号をセット
		aglngGyoCnt = agintRcdNumber + 1
		'取得レコード分繰り返す 
		Do until apintIdx > ubound(agstrTblData,2)
%>
			<tr height="20px">
			<!-- Ins Hayashida 明細レイアウト変更 -S- -->
				<td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
					<a href="JavaScript:afSendData(
						 '<%=agstrTblData(COLIDX_NENGAPPI,apintIdx)%>'
						,<%=agstrTblData(COLIDX_SYAINCD,apintIdx)%>
						,'<%=agstrTblData(COLIDX_SYAINNM,apintIdx)%>'
						,<%=agstrTblData(COLIDX_KINMUKBN,apintIdx)%>
						,<%=agstrTblData(COLIDX_TENPOCD,apintIdx)%>
						,<%=agstrTblData(COLIDX_BUSYOCD,apintIdx)%>
						,'<%=agstrTblData(COLIDX_SYUKKIN,apintIdx)%>'
						,'<%=agstrTblData(COLIDX_TAIKIN,apintIdx)%>'
						,'<%=agstrTblData(COLIDX_RIYUU,apintIdx)%>'
						,<%=agstrTblData(COLIDX_MOTOTENPOCD,apintIdx)%>
						,<%=agstrTblData(COLIDX_MOTOBUSYOCD,apintIdx)%>
						,<%="1"%>
					);">
					<%=aglngGyoCnt%></a></td>
				<td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
					<%=right("  " & cstr(DatePart("d",cdate(agstrTblData(COLIDX_NENGAPPI,apintIdx)))),2)%></td>
				<td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
				    <%=weekdayname(weekday(agstrTblData(COLIDX_NENGAPPI,apintIdx)),true)%></td>
			<!-- Ins Hayashida 明細レイアウト変更 -E- -->
			<!-- Del Hayashida 明細レイアウト変更 -S- -->
				<!--<td nowrap align="right" width="8%" bgcolor="<% = GE_TABLE_FIELD %>">
					<a href="JavaScript:afSendData(
						 '<%=agstrTblData(COLIDX_NENGAPPI,apintIdx)%>'
						,<%=agstrTblData(COLIDX_SYAINCD,apintIdx)%>
						,'<%=agstrTblData(COLIDX_SYAINNM,apintIdx)%>'
						,<%=agstrTblData(COLIDX_KINMUKBN,apintIdx)%>
						,<%=agstrTblData(COLIDX_TENPOCD,apintIdx)%>
						,<%=agstrTblData(COLIDX_BUSYOCD,apintIdx)%>
						,'<%=agstrTblData(COLIDX_SYUKKIN,apintIdx)%>'
						,'<%=agstrTblData(COLIDX_TAIKIN,apintIdx)%>'
						,'<%=agstrTblData(COLIDX_RIYUU,apintIdx)%>'
						,<%="1"%>
					);">
					<%=agstrTblData(COLIDX_SYAINCD,apintIdx)%></a></td>-->
				<td nowrap align="left" width="14%" bgcolor="<% = GE_TABLE_FIELD %>">
				    <%=cfSetSpace(agstrTblData(COLIDX_SYAINNM,apintIdx))%></td>
				<td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
				    <%=afGetKinmuKbn(agstrTblData(COLIDX_KINMUKBN,apintIdx))%></td>
				<td nowrap align="left" bgcolor="<% = GE_TABLE_FIELD %>">
				    <%=cfSetSpace(agstrTblData(COLIDX_TENPONM,apintIdx))%></td>
				<td nowrap align="left" bgcolor="<% = GE_TABLE_FIELD %>">
				    <%=cfSetSpace(agstrTblData(COLIDX_BUSYONM,apintIdx))%></td>
				<td nowrap align="left" bgcolor="<% = GE_TABLE_FIELD %>">
				    <%=cfSetSpace(agstrTblData(COLIDX_MOTOTENPONM,apintIdx))%></td>
				<td nowrap align="left" bgcolor="<% = GE_TABLE_FIELD %>">
				    <%=cfSetSpace(agstrTblData(COLIDX_MOTOBUSYONM,apintIdx))%></td>
				<td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
<% if agstrTblData(COLIDX_SYUKKIN,apintIdx) = "99:99" then %>
                    &nbsp;
<% else %>                    				
				    <%=cfSetSpace(agstrTblData(COLIDX_SYUKKIN,apintIdx))%>
<% end if %>				    
				</td>
				<td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
<% if agstrTblData(COLIDX_TAIKIN,apintIdx) = "99:99" then %>
                    &nbsp;
<% else %>                    				
				    <%=cfSetSpace(agstrTblData(COLIDX_TAIKIN,apintIdx))%>
<% end if %>				    
				</td>
			<!-- Del Hayashida 明細レイアウト変更 -S- -->
				<!--<td nowrap align="right" bgcolor="<% = GE_TABLE_FIELD %>">
                    <%=afGetRoudouJikan(agstrTblData(COLIDX_SYUKKIN,apintIdx),agstrTblData(COLIDX_TAIKIN,apintIdx))%>
				    </td>-->
			<!-- Del Hayashida 明細レイアウト変更 -S- -->
				<td nowrap align="left" bgcolor="<% = GE_TABLE_FIELD %>">
				    <%=cfSetSpace(agstrTblData(COLIDX_RIYUU,apintIdx))%></td></tr>
<%							
			'ループカウンタに「1」を加算	  
			apintIdx = apintIdx + 1
			'行番号に「1」を加算	  
			aglngGyoCnt = aglngGyoCnt + 1
		Loop
%>

<% 'ここ以降は使用しない Del 2002/03/04 Hayashida -S-
'	else %>
			<!--見出し部-->
<!--			<tr height="20px">
				<td nowrap width="4%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">日付</font></td>
				<td width="4%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">曜日</font></td>
				<td width="5%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">区分</font></td>
				<td width="24%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">店舗名</font></td>
				<td width="22%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">部署名</font></td>
				<td nowrap width="5%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">出勤</font></td>
				<td nowrap width="5%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">退勤</font></td>
				<td nowrap width="5%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color="white">労働</font></td>
				<td nowrap width="28%" align="center" bgcolor="<% = GE_TABLE_TITLE %>">
					<font color=white>理由</font></td></tr>
<%
		'ループカウンタに「0」をセット
		apintIdx = 0
		'取得レコード分繰り返す 
		Do until apintIdx > ubound(agstrTblData,2)
%>
			<tr height="20px">
				<td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
					<a href="JavaScript:afSendData(
						 '<%=agstrTblData(COLIDX_NENGAPPI,apintIdx)%>'
						,<%=agstrTblData(COLIDX_SYAINCD,apintIdx)%>
						,'<%=agstrTblData(COLIDX_SYAINNM,apintIdx)%>'
						,<%=agstrTblData(COLIDX_KINMUKBN,apintIdx)%>
						,<%=agstrTblData(COLIDX_TENPOCD,apintIdx)%>
						,<%=agstrTblData(COLIDX_BUSYOCD,apintIdx)%>
						,'<%=agstrTblData(COLIDX_SYUKKIN,apintIdx)%>'
						,'<%=agstrTblData(COLIDX_TAIKIN,apintIdx)%>'
						,'<%=agstrTblData(COLIDX_RIYUU,apintIdx)%>'
						,<%="1"%>
					);">
					<%=right("  " & cstr(DatePart("d",cdate(agstrTblData(COLIDX_NENGAPPI,apintIdx)))),2)%></a></td>
				<td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
				    <%=weekdayname(weekday(agstrTblData(COLIDX_NENGAPPI,apintIdx)),true)%></td>
				<td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
				    <%=afGetKinmuKbn(agstrTblData(COLIDX_KINMUKBN,apintIdx))%></td>
				<td nowrap align="left" bgcolor="<% = GE_TABLE_FIELD %>">
				    <%=cfSetSpace(agstrTblData(COLIDX_TENPONM,apintIdx))%></td>
				<td nowrap align="left" bgcolor="<% = GE_TABLE_FIELD %>">
				    <%=cfSetSpace(agstrTblData(COLIDX_BUSYONM,apintIdx))%></td>
				<td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
<% if agstrTblData(COLIDX_SYUKKIN,apintIdx) = "99:99" then %>
                    &nbsp;
<% else %>                    				
				    <%=cfSetSpace(agstrTblData(COLIDX_SYUKKIN,apintIdx))%>
<% end if %>				    
				</td>
				<td nowrap align="center" bgcolor="<% = GE_TABLE_FIELD %>">
<% if agstrTblData(COLIDX_TAIKIN,apintIdx) = "99:99" then %>
                    &nbsp;
<% else %>                    				
				    <%=cfSetSpace(agstrTblData(COLIDX_TAIKIN,apintIdx))%>
<% end if %>				    
				</td>
				<td nowrap align="right" bgcolor="<% = GE_TABLE_FIELD %>">
                    <%=afGetRoudouJikan(agstrTblData(COLIDX_SYUKKIN,apintIdx),agstrTblData(COLIDX_TAIKIN,apintIdx))%>
				    </td>
				<td nowrap align="left" bgcolor="<% = GE_TABLE_FIELD %>">
				    <%=cfSetSpace(agstrTblData(COLIDX_RIYUU,apintIdx))%></td></tr>
<%							
			'ループカウンタに「1」を加算	  
			apintIdx = apintIdx + 1
		Loop
%>

 'ここは使用しない Del 2002/03/04 Hayashida -S- %>-->
<%' end if %>				
		</table></center></td></tr>		
		<!--検索部の情報-->
		<input type="hidden" name="hidKbn" value="<%=agintKbn%>">						<!--店舗区分-->	
		<input type="hidden" name="selHyoujiKensuList"value="<%=agintKensu%>">			<!--表示件数-->
		<input type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNumber%>">			<!--表示データ先頭-->
<!--		<input type="hidden" name="radKensakuJyouken"value="<%=agstrKensakuJyouken%>">-->	<!--検索条件-->
		<input type="hidden" name="selYearFrom"value="<%=agstrYearFrom%>">				<!--対象年(From)-->
		<input type="hidden" name="selMonthFrom"value="<%=agstrMonthFrom%>">			<!--対象月(From)-->
		<input type="hidden" name="selDayFrom"value="<%=agstrDayFrom%>">				<!--対象日(From)-->
		<input type="hidden" name="selYearTo"value="<%=agstrYearTo%>">					<!--対象年(To)-->
		<input type="hidden" name="selMonthTo"value="<%=agstrMonthTo%>">				<!--対象月(To)-->
		<input type="hidden" name="selDayTo"value="<%=agstrDayTo%>">					<!--対象日(To)-->
		<input type="hidden" name="selTenpo"value="<%=aglngTenpo%>">					<!--店舗-->
		<input type="hidden" name="radSyainKbn"value="<%=agintSyainKbn%>">				<!--従業員区分-->
		<input type="hidden" name="txtSyainCd"value="<%=aglngSyainCd%>">				<!--従業員-->
		<!--入力部への引継情報-->
		<input type="hidden" name="hidNengappi">										<!--年-->
		<input type="hidden" name="selSyainCd">											<!--従業員コード-->
		<input type="hidden" name="hidSyainNm">											<!--従業員名-->
		<input type="hidden" name="selKinmuKbn">										<!--勤務区分-->
		<input type="hidden" name="selTenpoCd">										    <!--店舗コード-->
		<input type="hidden" name="selBusyoCd">										    <!--部署コード-->
		<input type="hidden" name="hidSyukkin_Key">										<!--出勤時間HH-->
		<input type="hidden" name="selSyukkinHH">										<!--出勤時間HH-->
		<input type="hidden" name="selSyukkinNN">										<!--出勤時間NN-->
		<input type="hidden" name="selTaikinHH">										<!--退勤時間HH-->
		<input type="hidden" name="selTaikinNN">										<!--退勤時間NN-->
		<input type="hidden" name="txtRiyuu">											<!--理由-->
<!--		<input type="hidden" name="hidKensakuJyouken"value="<%=agstrKensakuJyouken%>">-->	<!--検索条件-->
		<input type="hidden" name="hidPhase" value="1">								    <!--フェイズ(1：更新)-->
		<input type="hidden" name="hidExeFlg" value="99">							    <!--実行フラグ(99：未実行)-->
	</form>	
	</center>
</body>
</html>
	
<%
end sub

function afGetKinmuKbn(apintKbn)
'************************************************************************
'*  関数名　　: function afGetKinmuKbn(apintKbn)
'*  版数　　　: 001
'*  機能概要　: 勤務区分（日本語）を取得
'*  引数　　　: 勤務区分（数値）
'*  戻り値　　: 勤務区分（日本語）
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
	
	afGetKinmuKbn = ""

	if cint(apintKbn) = 0 then
		afGetKinmuKbn = "出"
	else
		afGetKinmuKbn = "休"
	end if

'	select case cint(apintKbn)
'	case 0
'		afGetKinmuKbn = "通常"
'	case 1
'		afGetKinmuKbn = "休出"
'	case 2
'		afGetKinmuKbn = "公休"
'	case 3
'		afGetKinmuKbn = "有給"
'	case 4
'		afGetKinmuKbn = "代休"
'	case 5
'		afGetKinmuKbn = "欠勤"
'	case 6
'		afGetKinmuKbn = "忌引"
'	end select
	
end function

function afGetRoudouJikan(apstrSyukkin,apstrTaikin)
'************************************************************************
'*  関数名　　: function afGetRoudouJikan(apstrSyukkin,apstrTaikin)
'*  版数　　　: 001
'*  機能概要　: 労働時間を取得
'*  引数　　　: apstrSyukkin:出勤時間,apstrTaikin:退勤時間
'*  戻り値　　: 勤労働時間
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apintWork

    if apstrSyukkin = "99:99" or apstrTaikin = "99:99" then
        afGetRoudouJikan = "　"
        exit function
    end if
    
    if apstrSyukkin <= apstrTaikin then
        afGetRoudouJikan = datediff("n","2001/01/01 " & apstrSyukkin,"2001/01/01 " & apstrTaikin)
    else    
        afGetRoudouJikan = datediff("n","2001/01/01 " & apstrSyukkin,"2001/01/02 " & apstrTaikin)
    end if   
    
    afGetRoudouJikan = cint(afGetRoudouJikan) / 60
    
    afGetRoudouJikan = FormatNumber(afGetRoudouJikan,2,-1,0,0)
    
end function

Sub asErrorHTML(apintErrorCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apintErrorCd)
'*  版数　　　: 001
'*  機能概要　: エラー表示時のHTML文作成
'*  引数　　　: apintErrorCd :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
	Dim apstrMsg			'メッセージ
	
	'エラー分別
	select case apintErrorCd
	case 0
		apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "勤怠基本マスタのデータが削除されています"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
	'HTML作成
%>
	<body onload="afDispSyainNm();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>
	</body>
	</html>
<%
end sub

%>
<script language="JavaScript">
<!--
//検索部の社員名を表示
function afDispSyainNm()
{
	parent.fraList.idSyainNm.innerText = "<%=agstrSyainNm%>";
}

//明細画面の値を取得
function afSendData(apstrNengappi,aplngSyainCd,apstrSyainNm,apstrKinmuKbn
					,aplngTenpoCd,aplngBusyoCd,apstrSyukkin,apstrTaikin,apstrRiyuu)
{
	document.frmMeisai.hidNengappi.value = apstrNengappi;	                //年月日
	document.frmMeisai.selSyainCd.value = aplngSyainCd;		                //従業員コード
	document.frmMeisai.hidSyainNm.value = apstrSyainNm;		                //従業員名
	document.frmMeisai.selKinmuKbn.value = apstrKinmuKbn;	                //勤務区分
	document.frmMeisai.selTenpoCd.value = aplngTenpoCd;	                    //店舗コード
	document.frmMeisai.selBusyoCd.value = aplngBusyoCd;	                    //部署コード
	document.frmMeisai.hidSyukkin_Key.value = apstrSyukkin                  //出勤時間（キー）
	document.frmMeisai.selSyukkinHH.value = apstrSyukkin.substring(0,2);	//出勤時間HH
	document.frmMeisai.selSyukkinNN.value = apstrSyukkin.substring(3,5);	//出勤時間NN
	document.frmMeisai.selTaikinHH.value = apstrTaikin.substring(0,2);		//退勤時間HH
	document.frmMeisai.selTaikinNN.value = apstrTaikin.substring(3,5);		//退勤時間NN
	document.frmMeisai.txtRiyuu.value = apstrRiyuu;			                //理由

	frmMeisai.action="update.asp";
	frmMeisai.target="fraUpdate";
	frmMeisai.submit();
}

//ページめくり
function afMeisaiChange(apIdx)
{
	frmMeisai.action="meisai.asp";
	frmMeisai.target="fraMeisai";
	frmMeisai.hidKensakuHoukou.value=apIdx;
	frmMeisai.submit();
}
//-->
</script>
