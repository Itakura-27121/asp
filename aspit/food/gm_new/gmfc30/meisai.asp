<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 勤怠情報の明細画面を作成
'*  備考        :
'*  更新履歴    : 2005/09/05 Rev5.8.9 版数を001とする  by 安倍
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
}

//-->
</script>
</head>

<%

Dim agvalTblData()		'検索結果データ
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agintKensakuHoko	'検索方向
	
Dim agintHyojiKensu		'表示件数
Dim agintJyouken		'検索条件
	
Dim aglngKigyoCd		'企業CD
Dim agstrSysDate		'システム日付
Dim agstrSessionID		'セッションID
Dim agstrUserId			'ﾕｰｻﾞｰID

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if
	
Sub asMain()
'************************************************************************
'*  関数名　　: asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/09/05 Rev5.8.9 版数を001とする  by 安倍
'************************************************************************
	
	
	agintJyouken = Request("rdoJyoken")						'検索条件
	agintHyojiKensu = Request("selKensu")					'表示件数

	agintKensakuHoko = Request("hidKensakuHoukou")			'検索方向
	agintRcdNum		= cint(Request("hidRcdNumber"))

	agstrUserId  = Session("LogonID")						'ﾕｰｻﾞｰID
	aglngKigyoCd = Session("Wk_ComCD")						'企業コード
	agstrSessionID	= Session.SessionID						'セッションID
		
	if not (afGetData()) then exit sub
	
end sub
%>


<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData()
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/09/05 Rev5.8.9 版数を001とする  by 安倍
'************************************************************************
Dim xSql		'SQL
	
	xSql = " SELECT M_店舗.店舗CD, M_店舗.店舗名称, "
	xSql = xSql & " M_企業.企業略称, "
	xSql = xSql & " M_勤怠基本.締日, M_勤怠基本.締日PA, "
	xSql = xSql & " M_勤怠基本.月度ﾌﾗｸﾞ, M_勤怠基本.月度ﾌﾗｸﾞPA, "
	xSql = xSql & " WM_社員勤怠ｺﾝﾄﾛｰﾙ.区分, WM_社員勤怠ｺﾝﾄﾛｰﾙ.日数, WM_社員勤怠ｺﾝﾄﾛｰﾙ.日付, "
	xSql = xSql & " WM_PA勤怠ｺﾝﾄﾛｰﾙ.区分, WM_PA勤怠ｺﾝﾄﾛｰﾙ.日数, WM_PA勤怠ｺﾝﾄﾛｰﾙ.日付, "
	xSql = xSql & " B_勤怠締F.締年月度, B_勤怠締F.締年月度PA, "
	xSql = xSql & " WK_社員勤怠ｺﾝﾄﾛｰﾙ.区分, WK_社員勤怠ｺﾝﾄﾛｰﾙ.日数, WK_社員勤怠ｺﾝﾄﾛｰﾙ.日付, "
	xSql = xSql & " WK_PA勤怠ｺﾝﾄﾛｰﾙ.区分, WK_PA勤怠ｺﾝﾄﾛｰﾙ.日数, WK_PA勤怠ｺﾝﾄﾛｰﾙ.日付  "
	xSql = xSql & " FROM M_勤怠基本 "
	xSql = xSql & " LEFT JOIN M_店舗 ON M_勤怠基本.企業CD = M_店舗.企業CD "
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE PA識別ﾌﾗｸﾞ = 0) AS WM_社員勤怠ｺﾝﾄﾛｰﾙ ON "
	xSql = xSql & " WM_社員勤怠ｺﾝﾄﾛｰﾙ.企業CD = M_店舗.企業CD "
	xSql = xSql & " AND WM_社員勤怠ｺﾝﾄﾛｰﾙ.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE PA識別ﾌﾗｸﾞ = 1) AS WM_PA勤怠ｺﾝﾄﾛｰﾙ ON "
	xSql = xSql & " WM_PA勤怠ｺﾝﾄﾛｰﾙ.企業CD = M_店舗.企業CD "
	xSql = xSql & " AND WM_PA勤怠ｺﾝﾄﾛｰﾙ.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 店舗CD = 0 AND PA識別ﾌﾗｸﾞ = 0) AS WK_社員勤怠ｺﾝﾄﾛｰﾙ ON "
	xSql = xSql & " M_勤怠基本.企業CD = WK_社員勤怠ｺﾝﾄﾛｰﾙ.企業CD "
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 店舗CD = 0 AND PA識別ﾌﾗｸﾞ = 1) AS WK_PA勤怠ｺﾝﾄﾛｰﾙ ON "
	xSql = xSql & " M_勤怠基本.企業CD = WK_PA勤怠ｺﾝﾄﾛｰﾙ.企業CD "
	xSql = xSql & " LEFT JOIN B_勤怠締F ON M_勤怠基本.企業CD = B_勤怠締F.企業CD "
	xSql = xSql & " AND B_勤怠締F.店舗CD = 0 "
	xSql = xSql & " LEFT JOIN M_企業 ON M_勤怠基本.企業CD = M_企業.企業CD "
	xSql = xSql & " WHERE M_勤怠基本.企業CD = " & aglngKigyoCd
	xSql = xSql & " ORDER BY M_店舗.店舗CD "
	
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(xSql,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,false)
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(3)	
		exit function	
	case SQL_NG
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfc30")
		exit function	
	case else
		'HTML文作成
		call asEditHTML
	end select
	
end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/09/05 Rev5.8.9 版数を001とする  by 安倍
'************************************************************************
Dim xIdx
Dim xButtonNext
Dim xButtonBack
Dim xShime
Dim xPAShime
Dim xSyosai
Dim xPASyosai
Dim xSettei
Dim xPASettei
Dim xOkDay
Dim xPAOkDay
Dim xShimeNextDay
Dim xPAShimeNextDay
Dim xNextDay
Dim xPANextDay
Dim xStartGetudo
Dim xEndGetudo

Const CON_TENPOCD = 0		' 店舗CD
Const CON_TENPONM = 1		' 店舗名称
Const CON_KIGYONM = 2		' 企業名称
Const CON_SHIME = 3			' 締日(店舗単位)
Const CON_SHIME_PA = 4		' PA締日(店舗単位)
Const CON_GETUDOFLG = 5		' 月度
Const CON_GETUDOFLG_PA = 6	' PA月度
Const CON_KBN = 7			' 社員区分(店舗単位)
Const CON_DAY = 8			' 社員日数(店舗単位)
Const CON_DATE = 9			' 社員日付(店舗単位)
Const CON_KBN_PA = 10		' PA区分(店舗単位)
Const CON_DAY_PA = 11		' PA日数(店舗単位)
Const CON_DATE_PA = 12		' PA日付(店舗単位)
Const CON_SHIMEDAY = 13		' 締日(企業単位)
Const CON_SHIMEDAY_PA = 14	' PA締日(企業単位)
Const CON_KKBN = 15			' 社員区分(企業単位)
Const CON_KDAY = 16			' 社員日数(企業単位)
Const CON_KDATE = 17		' 社員日付(企業単位)
Const CON_KKBN_PA = 18		' PA区分(企業単位)
Const CON_KDAY_PA = 19		' PA日数(企業単位)
Const CON_KDATE_PA = 20		' PA日付(企業単位)

'HTML作成
%>
<script language="JavaScript">
<!--
function MovePage(xNum)
{
	ajDisable(true);
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidRcdNumber.value=<% = agintHyojiKensu%> * (xNum - 2);
	frmMeisai.submit();
}

function ajUpdate(jKeyCd)
{
	frmUpd.hidKeyCd.value=jKeyCd;
	frmUpd.submit();
	return;
}

// add-sta 2005/09/16 by H.Abe
// ボタン表示状態制御
function ajDisable(bMode)
{
<%	Select Case agintResultFlg
		Case BUTTON_BACK
%>			frmMeisai.btnBack.disabled = bMode;
<%		Case BUTTON_BOTH
%>			frmMeisai.btnNext.disabled = bMode;
			frmMeisai.btnBack.disabled = bMode;
<%		Case BUTTON_NEXT
%>			frmMeisai.btnNext.disabled = bMode;
<%		Case Else %>
			frmMeisai.btnNext.disabled = bMode;
<%	End Select
%>
	frmMeisai.selPage.disabled = bMode;
}
// add-end 2005/09/16 by H.Abe

//-->
</script>

<body OnLoad="CommandRedrawOK();">
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai">
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr>
		<td NOWRAP align="center" valign="top"></td>
<%
	'改ページボタン表示判別
	select case agintResultFlg
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=1;ajDisable(true);frmMeisai.submit();'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=2;ajDisable(true);frmMeisai.submit();'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=2;ajDisable(true);frmMeisai.submit();'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=1;ajDisable(true);frmMeisai.submit();'>"
	end select

%>
		<input type="hidden" name="selKensu" value="<% = agintHyojiKensu %>">			<!--表示件数-->
		<input type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
		<input type="hidden" name="hidRcdNumber" value="<%= agintRcdNum %>">			<!--開始ﾚｺｰﾄﾞ位置-->

		<!-- ボタン表示(ボタン全使用可) -->
		<td width="25%" align="right" nowrap>
		</td>
		<td width="50%" align="center">
			<table align="center" border="0" cellPadding="0" cellSpacing="0" width="100%">
			<tr height="21px">
				<td NOWRAP align="right" width="50%"><%=xButtonBack%></td>
				<td NOWRAP width="250px">
				<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
				<tr height="21px">
					<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" width="100%" border="1">
					<font color="white">件数：</font>
					<font color="white"><strong><% = agintRcdCnt %></strong></font>
					<font color="white">件（</font>
					<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
					<%for xIdx=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
						if xIdx = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
							%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
						else
							%><option value="<%=xIdx%>"><%=xIdx%></option><%
						end if
					next%></select>
					<font color="white"> / <% = (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
					</font></td></tr></table></td>
				<td NOWRAP align="left" width="50%"><%=xButtonNext%></td></tr>
			</table></td>
		<td width="25%" align="left" nowrap>
		</td></tr>
	</table>

	<!--見出し・明細部-->
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px">
		<td width="60px" align="center"><font color="white">店舗CD</font></td>
		<td width="270px" align="center"><font color="white">店舗名</font></td>
		<td width="50px" align="center"><font color="white">締日</font></td>	
		<td width="50px" align="center"><font color="white">区分</font></td>
		<td width="70px" align="center"><font color="white">制御方法</font></td>	
		<td width="80px" align="center"><font color="white">詳細設定</font></td>	
		<td width="200px" align="center"><font color="white">修正可能日付【<%=Format(now,"yyyy/mm/dd")%>現在】</font></td>	
		</tr>

	<tr height="20px" bgcolor="#ffb466">
		<!--企業名-->
		<td align="left" colspan="3" rowspan="2">&nbsp;
			<a href="meisai.asp#" onclick="ajUpdate(0);"><%=agvalTblData(CON_KIGYONM,0)%></a></td>
		<!-- 社員 -->
		<td align="center">社員</td>
<%	select case agvalTblData(CON_KKBN,0)
		case "1"
			xSettei="日数指定"
			xSyosai=agvalTblData(CON_KDAY,0) & "日"
			xNextDay=Format(Dateadd("d",-1*cint(agvalTblData(CON_KDAY,0))+1,now),"yyyy/mm/dd")
		case "2"
			xSettei="日付指定"
			xSyosai=agvalTblData(CON_KDATE,0)
			xNextDay=Format(Dateadd("d",1,agvalTblData(CON_KDATE,0)),"yyyy/mm/dd")
		case else
			xSettei="勤怠締日"
			xSyosai="&nbsp;"
	end select %>	
		<!--設定-->
		<td align="center"><%=xSettei%></td>
		<!--設定詳細-->
		<td align="left"><%=xSyosai%></td>
		<td align="left">&nbsp;</td>
	</tr>
	<tr height="20px" bgcolor="#ffb466">
		<!-- PA -->
		<td align="center">PA</td>
<%	select case agvalTblData(CON_KKBN_PA,0)
		case "1"
			xSettei="日数指定"
			xSyosai=agvalTblData(CON_KDAY_PA,0) & "日"
			xPANextDay=Format(Dateadd("d",-1*cint(agvalTblData(CON_KDAY_PA,0))+1,now),"yyyy/mm/dd")
		case "2"
			xSettei="日付指定"
			xSyosai=agvalTblData(CON_KDATE_PA,0)
			xPANextDay=Format(Dateadd("d",1,agvalTblData(CON_KDATE_PA,0)),"yyyy/mm/dd")
		case else
			xSettei="勤怠締日"
			xSyosai="&nbsp;"
	end select %>	
		<!--設定-->
		<td align="center"><%=xSettei%></td>
		<!--設定詳細-->
		<td align="left"><%=xSyosai%></td>
		<td align="left">&nbsp;</td>
	</tr>

<%
	for xIdx =0 to ubound(agvalTblData,2)
		' 締日が月末ならば
		if agvalTblData(CON_SHIME,xIdx)="99" then
			xShime="末日"
		else
			xShime=agvalTblData(CON_SHIME,xIdx)
		end if
		' PA締日が月末ならば
		If agvalTblData(CON_SHIME_PA, xIdx) = "99" Then
			xPAShime = "末日"
		Else
			xPAShime = agvalTblData(CON_SHIME_PA, xIdx)
		End If

		' 勤怠締年月度が設定されているならば
		if agvalTblData(CON_SHIMEDAY,xIdx)<>"" then
			' 月度初/月度末を求める
			Call csGetGetudoDate(agvalTblData(CON_SHIMEDAY,xIdx), agvalTblData(CON_SHIME,xIdx), agvalTblData(CON_GETUDOFLG,xIdx), xStartGetudo, xEndGetudo)

			' 取得した月度末の翌日を締日に設定
			xShimeNextDay = Format(DateAdd("d", 1, xEndGetudo), "yyyy/mm/dd")
		else
			xShimeNextDay=""
		end if
		' PA勤怠締年月度が設定されているならば
		if agvalTblData(CON_SHIMEDAY_PA,xIdx)<>"" then
			' 月度初/月度末を求める
			Call csGetGetudoDate(agvalTblData(CON_SHIMEDAY_PA,xIdx), agvalTblData(CON_SHIME_PA,xIdx), agvalTblData(CON_GETUDOFLG_PA,xIdx), xStartGetudo, xEndGetudo)

			' 取得した月度末の翌日を締日に設定
			xPAShimeNextDay = Format(DateAdd("d", 1, xEndGetudo), "yyyy/mm/dd")
		else
			xPAShimeNextDay=""
		end if

		' 社員に対して区分から制御方法を設定
		select case agvalTblData(CON_KBN,xIdx)
		case "0"
			xSettei="勤怠締日"
			xSyosai="&nbsp;"

			if xShimeNextDay="" then
				xOkDay="&nbsp;"
			else
				xOkDay=xShimeNextDay & " 以降"
			end if
		case "1"
			xSettei="日数指定"
			xSyosai=agvalTblData(CON_DAY,xIdx) & "日"
			xOkDay=Format(Dateadd("d",-1*cint(agvalTblData(CON_DAY,xIdx))+1,now),"yyyy/mm/dd")

			if xOkDay<xShimeNextDay then
				xOkDay = xShimeNextDay
			end if
			xOkDay = xOkDay + " 以降"
		case "2"
			xSettei="日付指定"
			xSyosai=agvalTblData(CON_DATE,xIdx)
			xOkDay=Format(Dateadd("d",1,agvalTblData(CON_DATE,xIdx)),"yyyy/mm/dd")

			if xOkDay<xShimeNextDay then
				xOkDay = xShimeNextDay
			end if
			xOkDay = xOkDay + " 以降"
		case else
			xSettei="&nbsp;"
			xSyosai="&nbsp;"
			xOkDay=xNextDay

			if xOkDay<xShimeNextDay then
				xOkDay = xShimeNextDay
			end if
			if xOkDay = "" then
				xOkDay = "&nbsp;"
			else
				xOkDay = xOkDay + " 以降"
			end if
		end select

		' PAに対して区分から制御方法を設定
		Select Case agvalTblData(CON_KBN_PA, xIdx)
			Case "0"
				xPASettei="勤怠締日"
				xPASyosai="&nbsp;"
			
				If xPAShimeNextDay = "" Then
					xPAOkDay = "&nbsp;"
				Else
					xPAOkDay = xPAShimeNextDay & "以降"
				End If
			Case "1"
				xPASettei = "日数指定"
				xPASyosai = agvalTblData(CON_DAY_PA, xIdx) & "日"
				xPAOkDay = Format(DateAdd("d", -1*CInt(agvalTblData(CON_DAY_PA, xIdx))+1, now), "yyyy/mm/dd")

				if xPAOkDay < xPAShimeNextDay then
					xPAOkDay = xPAShimeNextDay
				end if
				xPAOkDay = xPAOkDay + " 以降"
			Case "2"
				xPASettei = "日付指定"
				xPASyosai = agvalTblData(CON_DATE_PA, xIdx)
				xPAOkDay = Format(DateAdd("d", 1, agvalTblData(CON_DATE_PA, xIdx)), "yyyy/mm/dd")

				if xPAOkDay<xPAShimeNextDay then
					xPAOkDay = xPAShimeNextDay
				end if
				xPAOkDay = xPAOkDay + " 以降"
			Case Else
				xPASettei = "&nbsp;"
				xPASyosai = "&nbsp;"
				xPAOkDay = xPANextDay

				if xPAOkDay<xPAShimeNextDay then
					xPAOkDay = xPAShimeNextDay
				end if
				if xPAOkDay = "" then
					xPAOkDay = "&nbsp;"
				else
					xPAOkDay = xPAOkDay + " 以降"
				end if
		End Select
%>
	<tr height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<!--店舗CD-->
		<td align="right" rowspan="2"><% = agvalTblData(CON_TENPOCD,xIdx) %>
			<input type="hidden" name="hidKeyCd" value="<% = agvalTblData(CON_TENPOCD,xIdx) %>"></td>
		<!--店舗名-->
		<td align="left" rowspan="2">
			<a href="meisai.asp#" onclick="ajUpdate(<% = agvalTblData(CON_TENPOCD,xIdx) %>);"><% = cfSetSpace(agvalTblData(CON_TENPONM,xIdx)) %></a></td>
		<!--締日-->
		<td align="center"><% = xShime %></td>
		<!-- 社員 -->
		<td align="center">社員</td>
		<!--制御方法 -->
		<td align="center"><%=xSettei%></td>
		<!--詳細設定-->
		<td align="left"><%=xSyosai%></td>
		<!--制御日付-->
		<td align="left"><%=xOkDay%></td>
	</tr>
	<tr height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<!--締日-->
		<td align="center"><% = xPAShime %></td>
		<!-- PA -->
		<td align="center">PA</td>
		<!--制御方法 -->
		<td align="center"><%=xPASettei%></td>
		<!--詳細設定-->
		<td align="left"><%=xPASyosai%></td>
		<!--制御日付-->
		<td align="left"><%=xPAOkDay%></td>
	</tr>
<%
	next
%>

	</table>
	</form>
	<form action="update.asp" method="post" name="frmUpd" target="fraUpdate">
		<input type="hidden" name="hidKeyCd">
	</form>
	</center>
	
</body>
</html>

<%
end sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/09/05 Rev5.8.9 版数を001とする  by 安倍
'************************************************************************
Dim xMsg

	select case pMsgCd
	case 3
		xMsg = "検索データがありません"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
%>
	
<body onload="CommandRedrawOK();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font>
			</center></td></tr>
	</table>
</body>
</html>
<% 

End sub
%>


