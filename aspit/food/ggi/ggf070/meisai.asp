<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*                : Rev 12.9.9  閉店対応 by 酒匂
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim agintRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	Dim agintHyojiKensu				'検索結果の表示件数
	Dim agintError					'ｴﾗｰ用変数

	Dim agstrTaisyobi_F				'対象年月日From
	Dim agstrTaisyobi_T				'対象年月日To
	Dim aglngKigyoCd				'企業CD
	Dim aglngTenpoCd				'店舗ｺｰﾄﾞ
	Dim aglngBumonCd				'部門ｺｰﾄﾞ
	Dim agintKensakuHoko			'検索方向
	Dim agintTenpoKbn				'店舗区分
	Dim agstrShimeYM_Last			'締年月	
	Dim agintTankaKbn				'単価計算区分(0:最終仕入単価、1:月別総平均単価)
	Dim agstrKessanD				'決算日
    Dim agstrKessanM				'決算月
    Dim agintNendoFlg				'年度ﾌﾗｸﾞ
    Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
    Dim agstrHeader					'対象期間
	Dim agstrTankaNm					

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>

<%
	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'パラメータ情報の取得
	call asGetParams
	
	'明細表示
	call asMeisaiHTML	
	
End sub
%>

<%
Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams() 
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/04 Ver 001 版数を001とする  by 中本
'************************************************************************
	
	'企業コード
	aglngKigyoCd = Session("wk_ComCD")

	'表示件数
	if Request("selHyojiKensuList") <> "" then
		agintHyojiKensu = Request("selHyojiKensuList")
	else
		agintHyojiKensu = Request("hidHyojiKensu")
	end if

	'対象年月日From
	if Request("hidTaisyobi_F") = "" then
		agstrTaisyobi_F = Request("TaisyoYear_F") _
					    & "/" & Right("00" & Request("TaisyoMonth_F"),2) _
  					    & "/" & Right("00" & Request("TaisyoDay_F"),2) 
 	else
		agstrTaisyobi_F = Request("hidTaisyobi_F")
	end if

	'対象年月日To
	if Request("hidTaisyobi_T") = "" then
		agstrTaisyobi_T = Request("TaisyoYear_T") _
					    & "/" & Right("00" & Request("TaisyoMonth_T"),2) _
  					    & "/" & Right("00" & Request("TaisyoDay_T"),2) 
 	else
		agstrTaisyobi_T = Request("hidTaisyobi_T")
	end if

	'店舗コード
	if Request("hidTenpoCd") = ""  then
		aglngTenpoCd = Request("selTenpo")
	else
		aglngTenpoCd = Request("hidTenpoCd")
	end if
	
	'部門コード
	if Request("hidBumonCd") = ""  then
		aglngBumonCd = Request("selBumon")
	else
		aglngBumonCd = Request("hidBumonCd")
	end if

	'検索方向
	if Request("hidKensakuHoko") = ""  then
		agintKensakuHoko = 0
	else
		agintKensakuHoko = Request("hidKensakuHoko")
	end if

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	
	'決算月、決算日
	agstrKessanD = Request("hidKessanD")
    agstrKessanM = Request("hidKessanM")
	'年ﾌﾗｸﾞ、月ﾌﾗｸﾞ
    agintNendoFlg = Request("hidNendoFlg")
    agintGetudoFlg = Request("hidGetudoFlg")

	'在庫締年月
	agstrShimeYM_Last = Request("hidYM_Shime_Last")
    
    '単価計算区分
    agintTankaKbn = Request("hidTankaKbn")
    
    '店舗区分
    agintTenpoKbn = Request("hidTenpoKbn")

End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSql 
	
	'SQL文作成
	call asMakeSql(apstrSql)

	'検索データの取得
	agblnResultFlg = cfMkSearchTbl(apstrSql,agintKensakuHoko,Cint(agintHyojiKensu),agintRcdNum,aglngTotalData,agstrTblData,True)

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		aglngTotalData = 0
		agintError = agblnResultFlg
		call asErrorHTML()
		exit sub
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call asErrorHTML()
		call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error","ggf070")
		exit sub
	case else
	'検索データ表示
		call asEditHTML
	end select	
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'************************************************************************
	'HTML作成
	%>
	
	<BODY onUnload="">
	<!--ボタン・件数部-->
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=720>
		<TR>
			<TD width=20% >　</TD>
			<TD width=60% align=center>
<%	'ページ判定処理
	select case agblnResultFlg
	
	'初回検索時,残りデータ無しの処理
	case BUTTON_NONE%>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD width=25%>　
					<LABEL style="WIDTH: 75px" width=75></LABEL></TD>
<%	'最後のページのときの処理
	case BUTTON_BACK%>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD  width=25% align=right>　
					<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					onclick="frmBeforedata.submit();"></TD>

<%	'途中のページのときの処理
	case BUTTON_BOTH%>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD  width=25% align=right>　
					<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					onclick="frmBeforedata.submit();"></TD>

<%	'最初のページのときの処理
	case BUTTON_NEXT%>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD width=25% align=right>　
					<LABEL style="WIDTH: 75px" width=75></LABEL></TD>
<%	end select%>

				<TD width=50% align=center>
					<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
						   bordercolor		=<% = GG_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GG_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GG_TABLE_BORDERCOLORLIGHT %>>
							<TR>		
							<TD NOWRAP ALIGN="center" bgcolor=<% = GG_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
								<FONT color=white>件（<% = agintRcdNum/agintHyojiKensu+1%> / <% = (Clng(aglngTotalData)+agintHyojiKensu-1)\agintHyojiKensu %>ページ）
								</FONT></TD>
							</TR>	
					</TABLE>	
				</TD>
				<TD width=25% align=left>

<%	if (agblnResultFlg = BUTTON_BOTH) or (agblnResultFlg = BUTTON_NEXT) then%>
				<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
				onclick="frmNextdata.submit();">
<%	end if%>
				</TD></TR></TABLE>			

<%	call asKekkaTbl	%>

	</TD>
	</TR>
		<FORM action="meisai.asp" method="post" name="frmBeforedata" target="fraIchiran">
			<INPUT type="hidden" name="hidKensakuHoko" value=2>									
			<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
			<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
			<INPUT type="hidden" name="hidHyojiKensu" value="<% = agintHyojiKensu %>">
			<INPUT type="hidden" name="hidTaisyobi_F" value="<% = agstrTaisyobi_F %>">
			<INPUT type="hidden" name="hidTaisyobi_T" value="<% = agstrTaisyobi_T %>">
			<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
			<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
			<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
			<INPUT type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
			<INPUT type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
			<INPUT type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
			<INPUT type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
			<INPUT type="hidden" name="hidTankaKbn" value="<% = agintTankaKbn %>">
			<INPUT type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
		</FORM>
		
		<!--次ボタン用フォーム-->
		<FORM action="meisai.asp" method="post" name="frmNextdata" target="fraIchiran">
			<INPUT type="hidden" name="hidKensakuHoko" value=1>
			<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
			<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
			<INPUT type="hidden" name="hidHyojiKensu" value="<% = agintHyojiKensu %>">
			<INPUT type="hidden" name="hidTaisyobi_F" value="<% = agstrTaisyobi_F %>">
			<INPUT type="hidden" name="hidTaisyobi_T" value="<% = agstrTaisyobi_T %>">
			<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
			<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
			<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
			<INPUT type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
			<INPUT type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
			<INPUT type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
			<INPUT type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
			<INPUT type="hidden" name="hidTankaKbn" value="<% = agintTankaKbn %>">
			<INPUT type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
		</FORM>
	</table>

	</BODY>
	</HTML>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 	
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngIdx		'ループカウンタ
		
%>
	<table WIDTH="660px" height="30px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
									bordercolor=<% = GG_TABLE_BORDERCOLOR %> 
									bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> 
									bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td noWrap width="100px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">廃棄日</font></td>
			<td noWrap width="220px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">店舗名</font></td>
			<td noWrap width="220px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">部門名</font></td>
			<td noWrap width="120px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">廃棄金額</font></td>
		</tr>
		
<%		for aplngIdx = 0 to ubound(agstrTblData,2)%>
				<tr height="15px">
					<td noWrap bgcolor=<% = GG_TABLE_FIELD %> ALIGN="center">
						<a href="JavaScript:parent.fraTitle.asOpenWin('<%= agstrTblData(0,aplngIdx) %>'
																	 ,<%=cfSetZero(agstrTblData(1,aplngIdx))%>
																	 ,'<%=cfSetSpace(agstrTblData(2,aplngIdx))%>'
																	 ,<%=cfSetZero(agstrTblData(3,aplngIdx))%>
																	 ,'<%=cfSetSpace(agstrTblData(4,aplngIdx))%>');"><%= agstrTblData(0,aplngIdx) %></a></td>
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="left"><%=cfSetSpace(agstrTblData(2,aplngIdx))%></td>
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="left">
<%					if cfSetZero(agstrTblData(3,aplngIdx)) = "0" then %>					
						未設定
<%					else%>
						<%=cfSetSpace(agstrTblData(4,aplngIdx))%>
<%					end if%></td>
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="right"><%= FormatNumber(cfSetZero(agstrTblData(5,aplngIdx)),0) %></td>
				</tr>
<%		next%>

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
	
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
	</table>
<%
end sub
%>

<%
Sub asMakeSql(apstrSQL)
'************************************************************************
'*  関数名　　: Sub asMakeSql() 
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrUNION			'UNION
	Dim aplngZaikoFlg		'参照ファイル・・・0：食材廃棄F　1：在庫履歴F
	
	Dim apstrDate_F
	Dim apstrDate_T	
	Dim apstrTaisyoDate_F
	Dim apstrTaisyoDate_T	
	Dim apstrTaisyoYM_F		'対象年月From
	Dim apstrTaisyoYM_T		'対象年月To
	Dim apstrYM

	'対象年月From取得
	call csGetGetudo(agstrTaisyobi_F,agstrKessanD,agintGetudoFlg,apstrTaisyoYM_F)
	call csGetGetudo(agstrTaisyobi_T,agstrKessanD,agintGetudoFlg,apstrTaisyoYM_T)
	
	'SQL------------------------------------------------------------------------------------------------------------------
	'最新締日<対象日Fromか？
	if agstrShimeYM_Last<apstrTaisyoYM_F then		
		aplngZaikoFlg = 0	'食材F参照
		call asMakeSql_Select(aplngZaikoFlg,agstrTaisyobi_F,agstrTaisyobi_T,0,apstrSQL)
	else
		aplngZaikoFlg = 1	'在庫履歴F参照

		'単価計算区分
		if agintTankaKbn = "0" then	
			agstrTankaNm = "当月末最終仕入出庫単価"
		else
			agstrTankaNm = "当月末月別総平均単価"
		end if

		'年月取得
		apstrYM = apstrTaisyoYM_F

		'対象日From～最新締日までを取得
		Do while apstrYM<=agstrShimeYM_Last 
			'対象年月度の開始日、終了日取得
			call csGetGetudoDate(apstrYM,agstrKessanD,agintGetudoFlg,apstrDate_F,apstrDate_T)
			'検索の対象期間
			if apstrDate_F < agstrTaisyobi_F then
				apstrTaisyoDate_F = agstrTaisyobi_F
			else
				apstrTaisyoDate_F = apstrDate_F
			end if
			if apstrDate_T > agstrTaisyobi_T then
				apstrTaisyoDate_T = agstrTaisyobi_T
			else
				apstrTaisyoDate_T = apstrDate_T
			end if
			'SQL作成
			call asMakeSql_Select(aplngZaikoFlg,apstrTaisyoDate_F,apstrTaisyoDate_T,apstrYM,apstrUNION)
			if apstrSQL <> "" then
				apstrSQL = apstrSQL & " UNION " & apstrUNION 
			else
				apstrSQL = apstrSQL & apstrUNION 
			end if
			'次月の年月取得
			call csGetGetudo(format(dateadd("m",1,apstrDate_F),"yyyy/mm/dd"),agstrKessanD,agintGetudoFlg,apstrYM)
		loop

		'最新締日<対象日Toか？
		if agstrShimeYM_Last<apstrTaisyoYM_T then	
			aplngZaikoFlg = 0	'食材F参照	
			'最新締年月度の開始日、終了日取得
			call csGetGetudoDate(agstrShimeYM_Last,agstrKessanD,agintGetudoFlg,apstrDate_F,apstrDate_T)
			'最新締日～対象日Toまでを取得
			call asMakeSql_Select(aplngZaikoFlg,format(dateadd("d",1,apstrDate_T),"yyyy/mm/dd"),agstrTaisyobi_T,0,apstrUNION)
			apstrSQL = apstrSQL & " UNION " & apstrUNION 
		end if
	end if	

	apstrSQL = apstrSQL & " ORDER BY G_食材廃棄F.廃棄日, G_食材廃棄F.店舗CD, G_食材廃棄F.部門CD "	

end sub
%>

<%
Sub asMakeSql_Select(aplngZaikoFlg,apstrDate_F,apstrDate_T,apstrYM,apstrSQL)
'************************************************************************
'*  関数名　　: Sub asMakeSql_Select() 
'*  版数　　　: 001
'*  機能概要　: WHERESQL作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'************************************************************************

	'SQL------------------------------------------------------------------------------------------------------------------
	apstrSQL = "SELECT G_食材廃棄F.廃棄日, G_食材廃棄F.店舗CD, M_店舗.店舗名称, G_食材廃棄F.部門CD, M_部門.部門名称 "
	'在庫履歴F参照時
	if aplngZaikoFlg = 1 then	
		apstrSQL = apstrSQL & ", Sum((G_在庫履歴F." & agstrTankaNm & ")*(G_食材廃棄F.廃棄数量)) AS 廃棄金額合計 "
	else
		apstrSQL = apstrSQL & ", Sum(G_食材廃棄F.廃棄金額) AS 廃棄金額合計 "
	end if
	apstrSQL = apstrSQL & "FROM ((G_食材廃棄F LEFT JOIN M_店舗 ON (G_食材廃棄F.店舗CD = M_店舗.店舗CD) "
	apstrSQL = apstrSQL & "AND (G_食材廃棄F.企業CD = M_店舗.企業CD)) "
	apstrSQL = apstrSQL & "LEFT JOIN M_部門 ON (G_食材廃棄F.部門CD = M_部門.部門CD) "
	apstrSQL = apstrSQL & "AND (G_食材廃棄F.店舗CD = M_部門.店舗CD) AND (G_食材廃棄F.企業CD = M_部門.企業CD)) "
	'在庫履歴F参照時
	if aplngZaikoFlg = 1 then	
		apstrSQL = apstrSQL & "LEFT JOIN G_在庫履歴F ON (G_在庫履歴F.企業食材CD = G_食材廃棄F.企業食材CD) "
		apstrSQL = apstrSQL & "AND (G_在庫履歴F.部門CD = G_食材廃棄F.部門CD) "
		apstrSQL = apstrSQL & "AND (G_在庫履歴F.店舗CD = G_食材廃棄F.店舗CD) "
		apstrSQL = apstrSQL & "AND (G_在庫履歴F.企業CD = G_食材廃棄F.企業CD) "
		apstrSQL = apstrSQL & "AND (G_在庫履歴F.年月='" & apstrYM & "') "
	end if

	apstrSQL = apstrSQL & "WHERE ((G_食材廃棄F.企業CD=" & aglngKigyoCd & ") " 
	
	'店舗指定時
	if aglngTenpoCd <> "NOSELECT" then
		apstrSQL = apstrSQL & "AND (G_食材廃棄F.店舗CD=" & aglngTenpoCd & ") "
	else
		apstrSQL = apstrSQL & "AND (G_食材廃棄F.店舗CD>=0) "
	end if
	'部門指定時
	if aglngBumonCd <> "NOSELECT" then
		apstrSQL = apstrSQL & "AND (G_食材廃棄F.部門CD=" & aglngBumonCd & ") "
	else
		apstrSQL = apstrSQL & "AND (G_食材廃棄F.部門CD>=0) "
	end if

	apstrSQL = apstrSQL & "AND (G_食材廃棄F.廃棄日>='" & apstrDate_F & "') "
	apstrSQL = apstrSQL & "AND (G_食材廃棄F.廃棄日<='" & apstrDate_T & "') " 
	apstrSQL = apstrSQL & "AND (G_食材廃棄F.廃棄区分=0) "		'ﾒﾆｭｰ廃棄分のみ
	apstrSQL = apstrSQL & ") GROUP BY G_食材廃棄F.廃棄日, G_食材廃棄F.店舗CD, M_店舗.店舗名称, "
	apstrSQL = apstrSQL & "G_食材廃棄F.部門CD, M_部門.部門名称, G_食材廃棄F.廃棄区分 "	

end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case agintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case ELSE
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
	'HTML作成
%>
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>

<script Language="JavaScript">
<!--
	parent.fraCmd.imgKensaku.disabled=false;
	parent.fraCmd.imgKensaku.src="../images/kensakukaishi.gif";
-->
</script>