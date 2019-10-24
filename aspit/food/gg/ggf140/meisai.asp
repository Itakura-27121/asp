<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/10 Ver 001 版数を001とする  by 中本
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
	Dim agstrTaisyoYM				'対象年月
	Dim aglngKigyoCd				'企業CD
	Dim agstrKensakuJyouken			'検索条件
	Dim aglngTenpoCd				'店舗ｺｰﾄﾞ
	Dim aglngBumonCd				'部門ｺｰﾄﾞ
	Dim aglngDaiBunruiCd			'大分類ｺｰﾄﾞ
	Dim aglngTyuuBunruiCd			'中分類ｺｰﾄﾞ
	Dim agintKensakuHoko			'検索方向
	Dim agintTenpoKbn				'店舗区分

	Dim agstrShimeYM_Last			'締年月	
	Dim agstrGetudo					'ｼｽﾃﾑ月度
	Dim agintTankaKbn				'単価計算区分(0:最終仕入単価、1:月別総平均単価)
	Dim agintEditFlg				'表示方法
	Dim agintError					'ｴﾗｰ用変数
	
	'レポート用変数
	Dim rptServer
	Dim fName
	Dim bRunSuccess
	Dim bHeaderAdded
	Dim iWhichRpt
	Dim agstrKessanD				'決算日
    Dim agstrKessanM				'決算月
    Dim agintNendoFlg				'年度ﾌﾗｸﾞ
    Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
    Dim agstrHeader					'対象期間
    Dim agstrDateF					'対象年月度の開始日
	Dim agstrDateT					'対象年月度の終了日
	
	DIm agstrMZaikoFlg				'在庫ｺﾝﾄﾛｰﾙﾏｽﾀの有り無し
	
    Dim agstrSessionID				'セッションID   
	Dim agstrSysDate				'システム日付
	
    Dim agstrProcID
    Dim agintLogonKigyoCd			'ﾛｸﾞｲﾝ企業CD
	Dim agstrUserID					'ﾕｰｻﾞｰID
	Dim agstrKigyoData
	Dim agstrKigyoTenpoCSV
	Dim agintCnt
	
	'取得データ列インデックス
	Const COL_SYOKUZAICD = 0		'企業食材CD
	Const COL_SYOKUZAINM = 1		'企業食材名
	Const COL_ZEN_SU = 2			'前月残数量
	Const COL_ZEN_KIN = 3			'前月残金額
	Const COL_NYU_SU = 4			'入庫数量
	Const COL_NYU_KIN = 5			'入庫金額
	Const COL_SYU_SU = 6			'当月残数量
	Const COL_TOU_KIN = 7			'当月残金額

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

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

function ajPrevOn(){
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

//-->
</script>

<%

	Call csGetCookie
	
	'メイン
	call asMain
	
sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/05/10 Ver 001 版数を001とする by oisi
'************************************************************************
	Dim xIdx
	Dim xKigyoData()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'パラメータ情報の取得
	call asGetParams
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(True, agstrSysDate)
	End If
	
	'対象期間編集
	Call asGetHiduke
	
	apcntStatus = 20
	Call csSetPGSTATUS_H()
	Call csSetPGSTATUS_Bar(2)
	
	'明細表示
	If agintEditFlg = 1 Then
		'企業情報取得
		If Not afGetKigyo(xKigyoData) Then 
			agintError = 1
			Call asErrorHTML
			Exit Sub
		End If
		agintTankaKbn = xKigyoData(4,0)		'単価計算区分
		If xKigyoData(5,0) = "" Then
			agstrShimeYM_Last = Format(Now,"yyyy/mm")		'締年月
		Else
			agstrShimeYM_Last = xKigyoData(5,0)				'締年月
		End If
		
		Call csSetPGSTATUS_F()
		Call csClsPGSTATUS()
	
		'明細表示
		Call asMeisaiHTML
	else
		
		For xIdx = 0 To UBound(agstrKigyoData)
			'企業CD
			aglngKigyoCd = agstrKigyoData(xIdx)
			'企業情報取得
			If afGetKigyo(xKigyoData) Then
				agintTankaKbn = xKigyoData(4,0)		'単価計算区分
				If xKigyoData(5,0) = "" Then
					agstrShimeYM_Last = Format(Now,"yyyy/mm")		'締年月
				Else
					agstrShimeYM_Last = xKigyoData(5,0)				'締年月
				End If
			
				'WKﾃｰﾌﾞﾙ作成
				If Not afCreateWkData Then Exit Sub
			End If
		Next
		
		Call csSetPGSTATUS_Bar(3)
		
		'棚卸出庫金額計算
		If Not afUpdateTanaoroshi Then Exit Sub
		
		Call csSetPGSTATUS_Bar(3)
		
		'企業CDL、企業名称L、企業名称R更新
		If Not afUpdateWorkDataDisplayName Then Exit Sub
		
		Call csSetPGSTATUS_Bar(3)
		
		'プレビュー表示
		Call afOpenRpt
	end if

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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 中本
'************************************************************************
	
	'セッションID
	agstrSessionID = session.SessionID
	'システム日付
	agstrSysDate = cfSetDatetime()
	'プロセスID
	agstrProcID = Right(Session("PROCID"),1)
	'ﾛｸﾞｲﾝﾕｰｻﾞID
	agstrUserID = Session("LogonID")
	'ログイン企業コード
    agintLogonKigyoCd = Session("wk_ComCD")
	
	'検索結果表示方法	
	agintEditFlg = Request("hidEditFlg")
	
    '店舗コード&企業コード
	if Request("hidTenpoCd") = ""  then
		If Request("selTenpo") = "000000000000" Or Request("selTenpo") = "NOSELECT" Then
			If Request("selKigyo") = 0 Then
				agstrKigyoTenpoCSV = Request("AllTenpoCSV")
				agstrKigyoData = Split(Request("AllKigyoCSV"),",")
			Else
				agstrKigyoTenpoCSV = Request("AllTenpoCSV")
				agstrKigyoData = Split(Request("selKigyo"),",")
			End If
		Else
			If agstrProcID = "0" Then
				aglngTenpoCd = Request("selTenpo")
				aglngKigyoCd = Session("wk_ComCD")
				agstrKigyoTenpoCSV = "'" & Request("selTenpo") & "'"
				agstrKigyoData = Split(Session("wk_ComCD"),",")
			Else
				aglngTenpoCd = CLng(Right(Request("selTenpo"),4))
				aglngKigyoCd = CLng(Left(Request("selTenpo"),8))
				agstrKigyoTenpoCSV = "'" & Request("selTenpo") & "'"
				agstrKigyoData = Split(Left(Request("selTenpo"),8),",")
			End If
		End If
	Else
		aglngTenpoCd = Request("hidTenpoCd")
		aglngKigyoCd = Request("hidKigyoCd")
		agstrKigyoTenpoCSV = Request("hidKigyoTenpoCSV")
	End If

	'表示件数
	if Request("selHyojiKensuList") <> "" then
		agintHyojiKensu = Request("selHyojiKensuList")
	else
		agintHyojiKensu = Request("hidHyojiKensu")
	end if

	'対象年月度
	if Request("hidTaisyoYM") = "" then
		agstrTaisyoYM = Request("TaisyoYear") _
						   & "/" & Right("00" & Request("TaisyoMonth"),2) 
	else
		agstrTaisyoYM = Request("hidTaisyoYM")
	end if
	
	'検索条件
	if Request("hidKensakuJyouken") = ""  then
		agstrKensakuJyouken = Request("radKensakuJyouken")
	else
		agstrKensakuJyouken = Request("hidKensakuJyouken")
	end if
	
	'部門コード
	if agstrKensakuJyouken = "1" then
		if Request("hidBumonCd") = ""  then
			aglngBumonCd = Request("selBumon")
		else
			aglngBumonCd = Request("hidBumonCd")
		end if
	else
		aglngBumonCd = "0"
	end if

	'食材大分類コード
	if Request("hidDaiBunruiCd") = ""  then
		aglngDaiBunruiCd = Request("selDaiBunrui")
	else
		aglngDaiBunruiCd = Request("hidDaiBunruiCd")
	end if

	'食材中分類コード
	if Request("hidTyuuBunruiCd") = ""  then
		aglngTyuuBunruiCd = Request("selTyuuBunrui")
	else
		aglngTyuuBunruiCd = Request("hidTyuuBunruiCd")
	end if

	'検索方向
	if Request("hidKensakuHoko") = ""  then
		agintKensakuHoko = 0
	else
		agintKensakuHoko = Request("hidKensakuHoko")
	end if

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	
	'在庫締年月
	agstrShimeYM_Last = Request("hidYM_Shime_Last")
	'ｼｽﾃﾑ月度
	agstrGetudo = Request("hidYM_Getsudo")
	
	'決算月、決算日
	agstrKessanD = Request("hidKessanD")
    agstrKessanM = Request("hidKessanM")
	'年ﾌﾗｸﾞ、月ﾌﾗｸﾞ
    agintNendoFlg = Request("hidNendoFlg")
    agintGetudoFlg = Request("hidGetudoFlg")
    
    '店舗区分
    agintTenpoKbn = Request("hidTenpoKbn")
	
	'在庫ｺﾝﾄﾛｰﾙMの有無(0:あり1:なし)
    agstrMZaikoFlg = request("hidMZaikoFlg")
    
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
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 中本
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
		exit sub
	case else
	'検索データ表示
		call asEditHTML
	end select
	
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%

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
'*  更新履歴　: 2002/01/17 Ver 001 版数を001とする  by 中本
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

		<FORM action="../ggf140/meisai.asp" method="post" name="frmBeforedata" target="fraMeisai">
			<INPUT type="hidden" name="hidKensakuHoko" value=2>
			<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
			<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
			<INPUT type="hidden" name="hidHyojiKensu" value="<% = agintHyojiKensu %>">
			<INPUT type="hidden" name="hidTaisyoYM" value="<% = agstrTaisyoYM %>">
			<INPUT type="hidden" name="hidKensakuJyouken" value="<% = agstrKensakuJyouken %>">
			<INPUT type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
			<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
			<INPUT type="hidden" name="hidKigyoTenpoCSV" value="<% = agstrKigyoTenpoCSV %>">
			<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
			<INPUT type="hidden" name="hidDaiBunruiCd" value="<% = aglngDaiBunruiCd %>">
			<INPUT type="hidden" name="hidTyuuBunruiCd" value="<% = aglngTyuuBunruiCd %>">
			<input type="hidden" name="hidKessanD" value="<%= agstrKessanD%>">
			<input type="hidden" name="hidKessanM" value="<%= agstrKessanM%>">
			<input type="hidden" name="hidNendoFlg" value="<%= agintNendoFlg%>">
			<input type="hidden" name="hidGetudoFlg" value="<%= agintGetudoFlg%>">
			<INPUT type="hidden" name="hidEditFlg" value="<% = agintEditFlg %>">
			<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
		    <input type="hidden" name="hidYM_Getsudo" value="<%= agstrGetudo%>">
			<INPUT type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
			<input type="hidden" name="hidMZaikoFlg" value="<%=agstrMZaikoFlg%>">
		</FORM>
		
		<!--次ボタン用フォーム-->
		<FORM action="../ggf140/meisai.asp" method="post" name="frmNextdata" target="fraMeisai">
			<INPUT type="hidden" name="hidKensakuHoko" value=1>
			<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
			<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
			<INPUT type="hidden" name="hidHyojiKensu" value="<% = agintHyojiKensu %>">
			<INPUT type="hidden" name="hidTaisyoYM" value="<% = agstrTaisyoYM %>">
			<INPUT type="hidden" name="hidKensakuJyouken" value="<% = agstrKensakuJyouken %>">
			<INPUT type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
			<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
			<INPUT type="hidden" name="hidKigyoTenpoCSV" value="<% = agstrKigyoTenpoCSV %>">
			<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
			<INPUT type="hidden" name="hidDaiBunruiCd" value="<% = aglngDaiBunruiCd %>">
			<INPUT type="hidden" name="hidTyuuBunruiCd" value="<% = aglngTyuuBunruiCd %>">
			<input type="hidden" name="hidKessanD" value="<%= agstrKessanD%>">
			<input type="hidden" name="hidKessanM" value="<%= agstrKessanM%>">
			<input type="hidden" name="hidNendoFlg" value="<%= agintNendoFlg%>">
			<input type="hidden" name="hidGetudoFlg" value="<%= agintGetudoFlg%>">
			<INPUT type="hidden" name="hidEditFlg" value="<% = agintEditFlg %>">
			<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
		    <input type="hidden" name="hidYM_Getsudo" value="<%= agstrGetudo%>">
			<INPUT type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
			<input type="hidden" name="hidMZaikoFlg" value="<%=agstrMZaikoFlg%>">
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
'*  更新履歴　: 2002/01/17 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngIdx	'ループカウンタ
	%>
	<table WIDTH="760px" height="30px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
									bordercolor=<% = GG_TABLE_BORDERCOLOR %> 
									bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> 
									bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td noWrap width="20%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center" >&nbsp;</td>
			<td noWrap width="20%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center" colspan="2"><font color="white">前月残</font></td>
			<td noWrap width="20%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center" colspan="2"><font color="white">入庫</font></td>
			<td noWrap width="20%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center" colspan="2"><font color="white">出庫</font></td>
			<td noWrap width="20%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center" colspan="2"><font color="white">当月残</font></td>
		</tr>
		<tr>
			<td noWrap width="20%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center"><font color="white">食材名</font></td>
			<td noWrap width="10%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center"><font color="white">数量</font></td>
			<td noWrap width="10%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center"><font color="white">金額</font></td>
			<td noWrap width="10%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center"><font color="white">数量</font></td>
			<td noWrap width="10%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center"><font color="white">金額</font></td>
			<td noWrap width="10%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center"><font color="white">数量</font></td>
			<td noWrap width="10%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center"><font color="white">金額</font></td>
			<td noWrap width="10%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center"><font color="white">数量</font></td>
			<td noWrap width="10%" height="15px" bgcolor=<% = GG_TABLE_TITLE %> 
											ALIGN="center"><font color="white">金額</font></td>
		</tr>
		
<%		for aplngIdx = 0 to ubound(agstrTblData,2)%>
				<tr height="15px">
					<td noWrap bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left">
						<a href="JavaScript:parent.fraTitle.asOpenWin('<%=agstrTaisyoYM%>'
																	 ,'<%=agstrKensakuJyouken%>'
																	 ,'<%=aglngTenpoCd%>'
																	 ,'<%=aglngBumonCd%>'
																	 ,'<%=aglngDaiBunruiCd%>'
																	 ,'<%=aglngTyuuBunruiCd%>'
																	 ,'<%=agstrTblData(COL_SYOKUZAICD,aplngIdx)%>'
																	  ,<%=agintTenpoKbn%>
																	 ,'<%=agstrGetudo%>'
																	 ,<%=aglngKigyoCd%> );"><%= cfSetSpace(agstrTblData(COL_SYOKUZAINM,aplngIdx)) %></a></td>
					<td noWrap bgcolor=<% = GG_TABLE_FIELD %> 
										ALIGN="right">
										<%= FormatNumber(cfSetZero(agstrTblData(COL_ZEN_SU,aplngIdx)),3,,,-1) %></td>
					<td noWrap bgcolor=<% = GG_TABLE_FIELD %> 
										ALIGN="right">
										<%= FormatNumber(cfSetZero(agstrTblData(COL_ZEN_KIN,aplngIdx)),0) %></td>
					<td noWrap bgcolor=<% = GG_TABLE_FIELD %> 
										ALIGN="right">
										<%= FormatNumber(cfSetZero(agstrTblData(COL_NYU_SU,aplngIdx)),3,,,-1) %></td>
					<td noWrap bgcolor=<% = GG_TABLE_FIELD %> 
										ALIGN="right">
										<%= FormatNumber(cfSetZero(agstrTblData(COL_NYU_KIN,aplngIdx)),0) %></td>
					<td noWrap bgcolor=<% = GG_TABLE_FIELD %> 
										ALIGN="right">
										<%= FormatNumber(cfSetZero(agstrTblData(COL_SYU_SU,aplngIdx)),3,,,-1) %></td>
					<td noWrap bgcolor=<% = GG_TABLE_FIELD %> 
										ALIGN="right">
										<%= FormatNumber(ccur(FormatNumber(cfSetZero(agstrTblData(COL_ZEN_KIN,aplngIdx)),0))+ccur(FormatNumber(cfSetZero(agstrTblData(COL_NYU_KIN,aplngIdx)),0))-ccur(FormatNumber(cfSetZero(agstrTblData(COL_TOU_KIN,aplngIdx)),0)),0) %></td>
					<td noWrap bgcolor=<% = GG_TABLE_FIELD %> 
										ALIGN="right">
										<%= FormatNumber(ccur(cfSetZero(agstrTblData(COL_ZEN_SU,aplngIdx)))+ccur(cfSetZero(agstrTblData(COL_NYU_SU,aplngIdx)))-ccur(cfSetZero(agstrTblData(COL_SYU_SU,aplngIdx))),3,,,-1) %></td>
					<td noWrap bgcolor=<% = GG_TABLE_FIELD %> 
										ALIGN="right">
										<%= FormatNumber(cfSetZero(agstrTblData(COL_TOU_KIN,aplngIdx)),0) %></td>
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
'*  機能概要　: 検索SQL文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrTblNm					
	Dim apstrMonth
	Dim apstrLastMonth
	Dim apintShimeFlg 
	Dim apstrSQL_slct
	const apRIREKI = 1	

	apintShimeFlg = 0

	'締処理済みか？
	if agstrShimeYM_Last>=agstrTaisyoYM and agstrMZaikoFlg = 0 then
		apstrTblNm = "G_在庫履歴F"
		apintShimeFlg = apRIREKI
		apstrLastMonth = "前月"
		apstrMonth = "当月"
		call asMakeSql_Select(apstrSQL_slct,apintShimeFlg,agstrTaisyoYM,apstrLastMonth,apstrMonth)
		apstrSQL = apstrSQL_slct
		apstrSQL = apstrSQL & " ORDER BY M_企業食材.大分類CD,M_企業食材.中分類CD," & apstrTblNm & ".企業食材CD"
	else
		apstrTblNm = "G_在庫F"
		'当月／翌月情報のどちらを参照するか？
		if agstrMZaikoFlg = 1 then
			'在庫履歴ﾌｧｲﾙ参照時
			apstrSQL = "select 企業食材CD,企業食材名称,SUM(棚卸数),SUM(棚卸金額),SUM(入庫数)"
			apstrSQL = apstrSQL & " ,SUM(入庫金額),SUM(出庫数),SUM(当月残金額),大分類CD,中分類CD "
			apstrSQL = apstrSQL & " FROM ("
			
			apstrLastMonth = "前月"
			apstrMonth = "当月"
			'SELECT句（ｼｽﾃﾑ年月で当月の項目より取得）--------------------------------------------------------------------------------------------
			call asMakeSql_Select(apstrSQL_slct,apintShimeFlg,agstrTaisyoYM,apstrLastMonth,apstrMonth)
			apstrSQL = apstrSQL & apstrSQL_slct
			apstrSQL = apstrSQL & " UNION "
			apstrLastMonth = "当月"
			apstrMonth = "翌月"
			'SELECT句（ｼｽﾃﾑ年月-1ヶ月で翌月の項目より取得）--------------------------------------------------------------------------------------------
			call asMakeSql_Select(apstrSQL_slct,apintShimeFlg,format(dateadd("m",-1,agstrTaisyoYM & "/01"),"yyyy/mm"),apstrLastMonth,apstrMonth)
			apstrSQL = apstrSQL & apstrSQL_slct
			
			apstrSQL = apstrSQL & " ) as aaa group by 企業食材CD,企業食材名称,大分類CD,中分類CD"
			apstrSQL = apstrSQL & " ORDER BY 大分類CD,中分類CD,企業食材CD"
		else
			'在庫ﾌｧｲﾙ参照時
			if format(dateadd("m",2,agstrShimeYM_Last & "/01"),"yyyy/mm")>agstrTaisyoYM then
				'締年月の翌々月＞対象年月だったら当月の項目より取得
				apstrLastMonth = "前月"
				apstrMonth = "当月"
				call asMakeSql_Select(apstrSQL_slct,apintShimeFlg,agstrTaisyoYM,apstrLastMonth,apstrMonth)
			else
				'締年月の翌々月＜＝対象年月だったら翌月の項目より取得
				apstrLastMonth = "当月"
				apstrMonth = "翌月"
				call asMakeSql_Select(apstrSQL_slct,apintShimeFlg,format(dateadd("m",-1,agstrTaisyoYM & "/01"),"yyyy/mm"),apstrLastMonth,apstrMonth)
			end if
			'SELECT句--------------------------------------------------------------------------------------------
			apstrSQL = apstrSQL_slct
			apstrSQL = apstrSQL & " ORDER BY M_企業食材.大分類CD,M_企業食材.中分類CD," & apstrTblNm & ".企業食材CD"
		end if
	end if

end sub
%>

<%
Sub asMakeSql_Select(apstrSQL,apintShimeFlg,apstrZaikoYM,apstrLastMonth,apstrMonth)
'************************************************************************
'*  関数名　　: Sub asMakeSql_Select()
'*  版数　　　: 001
'*  機能概要　: 検索SQL文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrTblNm
	Dim apstrTankaNm		'単価名
	Dim apstrTankaNm_Tana	'棚卸金額計算時の単価
	Dim apstrWhere			'Where句
	Dim apstrSUM
	Dim apstrZen_SuSQL		'前月残数量
	Dim apstrZen_TankaSQL	'前月残の単価
	Dim apstrTou_SuSQL		'当月残数量
	Dim apstrTou_TankaSQL	'当月残の単価
	const apRIREKI = 1

	if apintShimeFlg = apRIREKI then
		apstrTblNm = "G_在庫履歴F"
	else
		apstrTblNm = "G_在庫F"
	end if
	
	if agintTankaKbn = "0" then	'単価計算区分
		apstrTankaNm = "末最終仕入出庫単価"
		apstrTankaNm_Tana = "末最終仕入単価"
	else
		apstrTankaNm = "末月別総平均単価"
		apstrTankaNm_Tana = "末月別総平均単価"
	end if

	'部門別で部門指定ありか？
	if agstrKensakuJyouken = "1" and aglngBumonCd <> "NOSELECT" then	
		apstrSUM = ""		
	else	
		apstrSUM = "SUM"	'集計値を表示
	end if

	'前月末
	if apstrLastMonth = "前月" then
		'前月残数量
		apstrZen_SuSQL = "(" & apstrTblNm & ".前月末棚卸数)"
		'前月残単価
		apstrZen_TankaSQL = apstrTankaNm_Tana
	else
		'前月残数量
		apstrZen_SuSQL = "(" & apstrTblNm & ".前月末棚卸数+" & apstrTblNm & ".当月仕入入庫数+"
		apstrZen_SuSQL = apstrZen_SuSQL & apstrTblNm & ".当月本部移動入庫数+" & apstrTblNm & ".当月移動入庫数-"
		apstrZen_SuSQL = apstrZen_SuSQL & apstrTblNm & ".当月移動出庫数-" & apstrTblNm & ".当月売上出庫数-"
		apstrZen_SuSQL = apstrZen_SuSQL & apstrTblNm & ".当月入力出庫数-" & apstrTblNm & ".当月ﾒﾆｭｰ廃棄数-"
		apstrZen_SuSQL = apstrZen_SuSQL & apstrTblNm & ".当月食材廃棄数-" & apstrTblNm & ".当月棚卸出庫数)"
		'前月残単価
		apstrZen_TankaSQL = "末最終仕入単価"
	end if
	'当月末
	if apintShimeFlg = apRIREKI then
		'当月残数量
		apstrTou_SuSQL = apstrTblNm & ".当月末棚卸数"
		'当月残単価
		apstrTou_TankaSQL = apstrTankaNm_Tana
	else
		'当月残数量
		apstrTou_SuSQL = apstrTblNm & ".前月末棚卸数+" & apstrTblNm & ".当月仕入入庫数+"
		apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".当月本部移動入庫数+" & apstrTblNm & ".当月移動入庫数-"
		apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".当月移動出庫数-" & apstrTblNm & ".当月売上出庫数-"
		apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".当月入力出庫数-" & apstrTblNm & ".当月ﾒﾆｭｰ廃棄数-"
		apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".当月食材廃棄数-" & apstrTblNm & ".当月棚卸出庫数"
		if apstrLastMonth = "当月" then
			apstrTou_SuSQL = apstrTou_SuSQL & "+" & apstrTblNm & ".翌月仕入入庫数+"
			apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".翌月本部移動入庫数+" & apstrTblNm & ".翌月移動入庫数-"
			apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".翌月移動出庫数-" & apstrTblNm & ".翌月売上出庫数-"
			apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".翌月入力出庫数-" & apstrTblNm & ".翌月ﾒﾆｭｰ廃棄数-"
			apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".翌月食材廃棄数-" & apstrTblNm & ".翌月棚卸出庫数"
		end if
		'当月残単価
		apstrTou_TankaSQL = "末最終仕入単価"
	end if	

	'SELECT句--------------------------------------------------------------------------------------------
	if apintShimeFlg = apRIREKI then
		apstrSQL = "SELECT G_在庫履歴F.企業食材CD, ISNULL(M_企業食材.企業食材名称,'未設定') as 企業食材名称"
		'前月残
		apstrSQL = apstrSQL & "," & apstrSUM & "(G_在庫履歴F.前月末棚卸数) as 棚卸数"
		apstrSQL = apstrSQL & "," & apstrSUM & "((G_在庫履歴F.前月" & apstrTankaNm_Tana & ")*(G_在庫履歴F.前月末棚卸数)) as 棚卸金額"
		'入庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(G_在庫履歴F.当月仕入入庫数+G_在庫履歴F.当月本部移動入庫数+G_在庫履歴F.当月移動入庫数) as 入庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "(G_在庫履歴F.当月仕入入庫金額+G_在庫履歴F.当月本部移動入庫金額+G_在庫履歴F.当月移動入庫金額) as 入庫金額"
		'出庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(G_在庫履歴F.当月移動出庫数+G_在庫履歴F.当月売上出庫数+G_在庫履歴F.当月入力出庫数+" 
		apstrSQL = apstrSQL & "G_在庫履歴F.当月ﾒﾆｭｰ廃棄数+G_在庫履歴F.当月食材廃棄数+G_在庫履歴F.当月棚卸出庫数) as 出庫数"
	else
		apstrSQL = "SELECT G_在庫F.企業食材CD, ISNULL(M_企業食材.企業食材名称,'未設定') as 企業食材名称"
		'前月残
		if apstrLastMonth = "前月" then	'前月データ取得時
			apstrSQL = apstrSQL & "," & apstrSUM & "(G_在庫F.前月末棚卸数) as 棚卸数"
			apstrSQL = apstrSQL & "," & apstrSUM & "((G_在庫F.前月" & apstrTankaNm_Tana & ")*(G_在庫F.前月末棚卸数)) as 棚卸金額"
		else
			apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrZen_SuSQL & ") as 棚卸数"
			apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrLastMonth & apstrZen_TankaSQL & "*" & apstrZen_SuSQL & ") as 棚卸金額"
		end if
		'入庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(G_在庫F." & apstrMonth & "仕入入庫数+G_在庫F." & apstrMonth & "本部移動入庫数+G_在庫F." & apstrMonth & "移動入庫数) as 入庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "(G_在庫F." & apstrMonth & "仕入入庫金額+G_在庫F." & apstrMonth & "本部移動入庫金額+G_在庫F." & apstrMonth & "移動入庫金額) as 入庫金額"
		'出庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(G_在庫F." & apstrMonth & "移動出庫数+G_在庫F." & apstrMonth & "売上出庫数+G_在庫F." & apstrMonth & "入力出庫数+" 
		apstrSQL = apstrSQL & "G_在庫F." & apstrMonth & "ﾒﾆｭｰ廃棄数+G_在庫F." & apstrMonth & "食材廃棄数+G_在庫F." & apstrMonth & "棚卸出庫数) as 出庫数"
	end if

	'当月残
	apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & apstrTou_TankaSQL & "*" & "(" & apstrTou_SuSQL & ")) as 当月残金額"

	apstrSQL = apstrSQL & ",M_企業食材.大分類CD,M_企業食材.中分類CD"
	
	'FROM句--------------------------------------------------------------------------------------------
'	apstrSQL = apstrSQL & " FROM " & apstrTblNm & " INNER JOIN M_企業食材 ON (" 
	apstrSQL = apstrSQL & " FROM " & apstrTblNm & " LEFT JOIN M_企業食材 ON (" 
	apstrSQL = apstrSQL & apstrTblNm & ".企業食材CD=M_企業食材.企業食材CD) AND (" & apstrTblNm & ".企業CD=M_企業食材.企業CD) "

	'WHERE句--------------------------------------------------------------------------------------------
	apstrWhere = apstrWhere & " Where " & apstrTblNm & ".企業CD=" & aglngKigyoCd
	apstrWhere = apstrWhere & "   AND " & apstrTblNm & ".店舗CD=" & aglngTenpoCd
	'部門別で部門CD指定時のみ
	if agstrKensakuJyouken = "1" and aglngBumonCd <> "NOSELECT" then	
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".部門CD=" & aglngBumonCd
	else
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".部門CD>=0"
	end if
'	apstrWhere = apstrWhere & " AND " & apstrTblNm & ".企業CD=M_企業食材.企業CD" 
'	apstrWhere = apstrWhere & " AND " & apstrTblNm & ".企業食材CD=M_企業食材.企業食材CD" 
    '食材大分類CD指定時のみ
    if aglngDaiBunruiCd <> "NOSELECT" And aglngDaiBunruiCd <> Empty then	
		apstrWhere = apstrWhere & " AND M_企業食材.大分類CD='" & aglngDaiBunruiCd & "'" 
	end if
	'食材中分類CD指定時のみ
    if aglngTyuuBunruiCd <> "NOSELECT" And aglngTyuuBunruiCd <> Empty then	
		apstrWhere = apstrWhere & " AND M_企業食材.中分類CD='" & aglngTyuuBunruiCd & "'"
	end if
	'年月指定
	apstrWhere = apstrWhere & " AND " & apstrTblNm & ".年月='" & apstrZaikoYM & "'"
	apstrWhere = apstrWhere & " AND M_企業食材.半製品区分=0"
	apstrSQL = apstrSQL & apstrWhere

	'GROUP BY句--------------------------------------------------------------------------------------------
	'店舗別または部門別で部門指定の無い場合は集計
	if agstrKensakuJyouken = "0" or aglngBumonCd = "NOSELECT" then	
		apstrSQL = apstrSQL & " GROUP BY " 
		apstrSQL = apstrSQL & apstrTblNm & ".企業食材CD,M_企業食材.企業食材名称,M_企業食材.大分類CD,M_企業食材.中分類CD"
	end if
end sub
%>


<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: ﾚﾎﾟｰﾄ表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim xobjSvf		'帳票エンジン
Dim apstrSQL				'検索SQL文
Dim apstrSQL2				'検索SQL文
Dim aplngMeisaiCnt
Dim apstrMeisaiTbl()

	afOpenRpt = false

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

'	apstrSql = "SELECT SESSIONID,作成日時,店舗CD,店舗名称,部門CD,部門名称,大分類CD,大分類名称,中分類CD,中分類名称,企業食材CD,企業食材名称" 
'	apstrSql = apstrSql & ",単位名称,出庫単価,前月残数量,前月残金額,仕入入庫数,仕入入庫金額,移動入庫数,移動入庫金額"
'	apstrSql = apstrSql & ",売上出庫数,売上出庫金額,入力出庫数,入力出庫金額,移動出庫数,移動出庫金額,廃棄出庫数,廃棄出庫金額"
'	apstrSql = apstrSql & ",棚卸出庫数,当月残数量,当月残金額"
	apstrSql = "SELECT *," & agstrKensakuJyouken & " AS 検索条件"
	apstrSql = apstrSql & " FROM SVG_食材入出庫一覧" 
	apstrSql = apstrSql & " WHERE SESSIONID='" & agstrSessionID & "'"
	apstrSql = apstrSql & " AND 作成日時='" & agstrSysDate & "'"

	select case cfMkArraySearchData(apstrSql,aplngMeisaiCnt,apstrMeisaiTbl,True)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = SQL_DATA_NONE
		call asErrorHTML()
		exit function
	end select
	
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
'SVF作成
'★★★★ここから★★★★★
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "ggf140_1.xml"
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%

	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSysDate)
	End If

	if bRunSuccess then ' 成功
'		'ActiveX Controlのコードを作成します。
'		call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(2);")
	else '<!-- rptServer.RunReport() 失敗 -->
		call SendRunReportError()
	end if
			
'	Set rptServer = Nothing

	call CloseAndCleanup()

	'★★★★ここまで★★★★★

	afOpenRpt = true

end function
%>

<%
Sub asMakeSql_rpt(apstrSQL,apstrSQL2)
'************************************************************************
'*  関数名　　: Sub asMakeSql_rpt() 
'*  版数　　　: 001
'*  機能概要　: 食材入出庫一覧用検索SQL文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrTblNm					
	Dim apstrMonth
	Dim apstrLastMonth
	Dim apintShimeFlg 
	Dim apstrSQL_slct
	const apRIREKI = 1	

	apintShimeFlg = 0

	'締処理済みか？
	if agstrShimeYM_Last>=agstrTaisyoYM and agstrMZaikoFlg = 0 then
		apstrTblNm = "G_在庫履歴F"
		apintShimeFlg = apRIREKI
		apstrLastMonth = "前月"
		apstrMonth = "当月"
		Call asMakeSql_rpt_Select(apstrSQL_slct,apintShimeFlg,agstrTaisyoYM,apstrLastMonth,apstrMonth)
		apstrSQL = apstrSQL_slct
	else
		'在庫ﾌｧｲﾙ参照時
		apstrTblNm = "G_在庫F"

		'締未処理時
		if agstrMZaikoFlg = 1 then
			apstrSQL = "select SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,企業名称R"
			apstrSQL = apstrSQL & ",部門CD,部門名称"
			apstrSQL = apstrSQL & ",大分類CD,大分類名称,中分類CD,中分類名称"
			apstrSQL = apstrSQL & ",企業食材CD,企業食材名称,単位名称,SUM(出庫単価) as 出庫単価,SUM(前月残数量) as 前月残数量,SUM(前月残金額) as 前月残金額"
			apstrSQL = apstrSQL & ",SUM(仕入入庫数) as 仕入入庫数,SUM(仕入入庫金額) as 仕入入庫金額,SUM(移動入庫数) as 移動入庫数"
			apstrSQL = apstrSQL & ",SUM(移動入庫金額) as 移動入庫金額,SUM(売上出庫数) as 売上出庫数,SUM(売上出庫金額) as 売上出庫金額"
			apstrSQL = apstrSQL & ",SUM(入力出庫数) as 入力出庫数,SUM(入力出庫金額) as 入力出庫金額,SUM(移動出庫数) as 移動出庫数"
			apstrSQL = apstrSQL & ",SUM(移動出庫金額) as 移動出庫金額,SUM(廃棄出庫数) as 廃棄出庫数,SUM(廃棄出庫金額) as 廃棄出庫金額"
			apstrSQL = apstrSQL & ",SUM(棚卸出庫数) as 棚卸出庫数,SUM(当月残数量) as 当月残数量,SUM(当月残金額) as 当月残金額,年月"
			apstrSQL = apstrSQL & " FROM ("
			
			apstrLastMonth = "前月"
			apstrMonth = "当月"
			'SELECT句（ｼｽﾃﾑ年月で当月の項目より取得）--------------------------------------------------------------------------------------------
			Call asMakeSql_rpt_Select(apstrSQL_slct,apintShimeFlg,agstrTaisyoYM,apstrLastMonth,apstrMonth)
			apstrSQL = apstrSQL & apstrSQL_slct
			apstrSQL = apstrSQL & " UNION "
			apstrLastMonth = "当月"
			apstrMonth = "翌月"
			
			'SELECT句（ｼｽﾃﾑ年月-1ヶ月で翌月の項目より取得）--------------------------------------------------------------------------------------------
			Call asMakeSql_rpt_Select(apstrSQL_slct,apintShimeFlg,format(dateadd("m",-1,agstrTaisyoYM),"yyyy/mm"),apstrLastMonth,apstrMonth)
			apstrSQL2 = apstrSQL_slct
			
			apstrSQL2 = apstrSQL2 & ") as aaa group by SESSIONID,作成日時,店舗CD,店舗名称,企業食材CD,企業食材名称,単位名称,大分類CD,大分類名称,中分類CD,中分類名称"
			apstrSQL2 = apstrSQL2 & ",部門CD,部門名称"
		else
			'当月／翌月情報のどちらを参照するか？
			if format(dateadd("m",2,agstrShimeYM_Last & "/01"),"yyyy/mm")>agstrTaisyoYM then
				'締年月の翌々月＞対象年月だったら当月の項目より取得
				apstrLastMonth = "前月"
				apstrMonth = "当月"
				Call asMakeSql_rpt_Select(apstrSQL_slct,apintShimeFlg,agstrTaisyoYM,apstrLastMonth,apstrMonth)
			else
				'締年月の翌々月＜＝対象年月だったら翌月の項目より取得
				apstrLastMonth = "当月"
				apstrMonth = "翌月"
				Call asMakeSql_rpt_Select(apstrSQL_slct,apintShimeFlg,format(dateadd("m",-1,agstrTaisyoYM & "/01"),"yyyy/mm"),apstrLastMonth,apstrMonth)
			end if
			'SELECT句--------------------------------------------------------------------------------------------
			apstrSQL = apstrSQL_slct
		end if
	end if

	'ORDER句--------------------------------------------------------------------------------------------
	if agstrMZaikoFlg = 0 then
		apstrSQL2 = apstrSQL2 & " ORDER BY "
		apstrSQL2 = apstrSQL2 & apstrTblNm & ".店舗CD,"
		if agstrKensakuJyouken = "1" then	
			apstrSQL2 = apstrSQL2 & apstrTblNm & ".部門CD,"
		end if
		apstrSQL2 = apstrSQL2 & "M_企業食材.大分類CD,M_企業食材.中分類CD," & apstrTblNm & ".企業食材CD"
	else
		apstrSQL2 = apstrSQL2 & " ORDER BY "
		apstrSQL2 = apstrSQL2 & "店舗CD,"
		if agstrKensakuJyouken = "1" then	
			apstrSQL2 = apstrSQL2 & "部門CD,"
		end if
		apstrSQL2 = apstrSQL2 & "M_企業食材.大分類CD,M_企業食材.中分類CD," & apstrTblNm & ".企業食材CD"

	end if
end sub
%>

<%
Sub asMakeSql_rpt_Select(apstrSQL,apintShimeFlg,apstrZaikoYM,apstrLastMonth,apstrMonth)
'************************************************************************
'*  関数名　　: Sub asMakeSql_rpt_Select() 
'*  版数　　　: 001
'*  機能概要　: 食材入出庫一覧用検索SQL文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrTblNm					
	Dim apstrTankaNm					
	Dim apstrTankaNm_Tana					
	Dim apstrWhere			'Where句
	Dim apstrSUM			'店舗別の場合は店舗毎に集計
	Dim apstrNengetsu_WK
	Dim apstrZen_SuSQL		'前月残数量
	Dim apstrZen_TankaSQL	'前月残の単価
	Dim apstrTou_SuSQL		'当月残数量
	Dim apstrTou_TankaSQL	'当月残の単価
	const apRIREKI = 1	

	'締処理済みか？
	if apintShimeFlg=apRIREKI then
		apstrTblNm = "G_在庫履歴F"	'在庫履歴ファイルを照会
	else
		apstrTblNm = "G_在庫F"		'在庫ファイルを照会
	end if

	if agintTankaKbn = "0" then	'単価計算区分
		apstrTankaNm = "末最終仕入出庫単価"
		apstrTankaNm_Tana = "末最終仕入単価"
	else
		apstrTankaNm = "末月別総平均単価"
		apstrTankaNm_Tana = "末月別総平均単価"
	end if

	'部門別か？
	if agstrKensakuJyouken = "1" then	
		apstrSUM = ""		'部門毎
	else	
		apstrSUM = "SUM"	'店舗毎（集計）
	end if

	'SELECT句--------------------------------------------------------------------------------------------
	apstrSQL = "SELECT " 
	apstrSQL = apstrSQL & "'" & agstrSessionID & "' as SESSIONID"
	apstrSQL = apstrSQL & ",'" & agstrSysDate & "' as 作成日時"
	apstrSQL = apstrSQL & "," & aglngKigyoCd & " as 企業CD"
	apstrSQL = apstrSQL & ",'0' as 企業CDL,'' as 企業名称L"
	apstrSQL = apstrSQL & "," & apstrTblNm & ".店舗CD,M_店舗.店舗名称"
	apstrSQL = apstrSQL & ",'' as 企業名称R"
	if agstrKensakuJyouken = "1" then	
		apstrSQL = apstrSQL & "," & apstrTblNm & ".部門CD,M_部門.部門名称"
	else
		apstrSQL = apstrSQL & ",0 as 部門CD,'' as 部門名称"
	end if
	apstrSQL = apstrSQL & ",ISNULL(M_企業食材.大分類CD,0) as 大分類CD,M_大分類.大分類名称,ISNULL(M_企業食材.中分類CD,0) as 中分類CD,M_中分類.中分類名称"
	apstrSQL = apstrSQL & "," & apstrTblNm & ".企業食材CD, M_企業食材.企業食材名称,M_単位.単位名称"

	'出庫単価
	'前月末
	if apstrLastMonth = "前月" then
		'前月残数量
		apstrZen_SuSQL = "(" & apstrTblNm & ".前月末棚卸数)"
		'前月残単価
		apstrZen_TankaSQL = apstrTankaNm_Tana
	else
		'前月残数量
		apstrZen_SuSQL = "(" & apstrTblNm & ".前月末棚卸数+" & apstrTblNm & ".当月仕入入庫数+"
		apstrZen_SuSQL = apstrZen_SuSQL & apstrTblNm & ".当月本部移動入庫数+" & apstrTblNm & ".当月移動入庫数-"
		apstrZen_SuSQL = apstrZen_SuSQL & apstrTblNm & ".当月移動出庫数-" & apstrTblNm & ".当月売上出庫数-"
		apstrZen_SuSQL = apstrZen_SuSQL & apstrTblNm & ".当月入力出庫数-" & apstrTblNm & ".当月ﾒﾆｭｰ廃棄数-"
		apstrZen_SuSQL = apstrZen_SuSQL & apstrTblNm & ".当月食材廃棄数-" & apstrTblNm & ".当月棚卸出庫数)"
		'前月残単価
		apstrZen_TankaSQL = "末最終仕入単価"
	end if
	'当月末
	if apintShimeFlg = apRIREKI then
		'当月残数量
		apstrTou_SuSQL = apstrTblNm & ".当月末棚卸数"
		'当月残単価
		apstrTou_TankaSQL = apstrTankaNm_Tana
	else
		'当月残数量
		apstrTou_SuSQL = apstrTblNm & ".前月末棚卸数+" & apstrTblNm & ".当月仕入入庫数+"
		apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".当月本部移動入庫数+" & apstrTblNm & ".当月移動入庫数-"
		apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".当月移動出庫数-" & apstrTblNm & ".当月売上出庫数-"
		apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".当月入力出庫数-" & apstrTblNm & ".当月ﾒﾆｭｰ廃棄数-"
		apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".当月食材廃棄数-" & apstrTblNm & ".当月棚卸出庫数"
		if apstrLastMonth = "当月" then
			apstrTou_SuSQL = apstrTou_SuSQL & "+" & apstrTblNm & ".翌月仕入入庫数+"
			apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".翌月本部移動入庫数+" & apstrTblNm & ".翌月移動入庫数-"
			apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".翌月移動出庫数-" & apstrTblNm & ".翌月売上出庫数-"
			apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".翌月入力出庫数-" & apstrTblNm & ".翌月ﾒﾆｭｰ廃棄数-"
			apstrTou_SuSQL = apstrTou_SuSQL & apstrTblNm & ".翌月食材廃棄数-" & apstrTblNm & ".翌月棚卸出庫数"
		end if
		'当月残単価
		apstrTou_TankaSQL = "末最終仕入単価"
	end if	
	apstrSQL = apstrSQL & ",(CASE WHEN " & apstrSUM & "(" & apstrZen_SuSQL & "+" & apstrTblNm & "." & apstrMonth & "仕入入庫数+"
	apstrSQL = apstrSQL & apstrTblNm & "." & apstrMonth & "本部移動入庫数+" & apstrTblNm & "." & apstrMonth & "移動入庫数-"
	apstrSQL = apstrSQL & apstrTblNm & "." & apstrMonth & "移動出庫数-"
	apstrSQL = apstrSQL & "(" & apstrTou_SuSQL & "))=0 THEN 0 "
	apstrSQL = apstrSQL & "ELSE (" & apstrSUM & "(" & apstrTblNm & "." & apstrLastMonth & apstrZen_TankaSQL & "*" & apstrZen_SuSQL & "+" 
	apstrSQL = apstrSQL & apstrTblNm & "." & apstrMonth & "仕入入庫金額+"
	apstrSQL = apstrSQL & apstrTblNm & "." & apstrMonth & "本部移動入庫金額+" & apstrTblNm & "." & apstrMonth & "移動入庫金額-"
	apstrSQL = apstrSQL & apstrTblNm & "." & apstrMonth & "移動出庫金額-"
	apstrSQL = apstrSQL & apstrTblNm & "." & apstrMonth & apstrTou_TankaSQL & "*" & "(" & apstrTou_SuSQL & ")))/"
	apstrSQL = apstrSQL & apstrSUM & "(" & apstrZen_SuSQL & "+" & apstrTblNm & "." & apstrMonth & "仕入入庫数+"
	apstrSQL = apstrSQL & apstrTblNm & "." & apstrMonth & "本部移動入庫数+" & apstrTblNm & "." & apstrMonth & "移動入庫数-"
	apstrSQL = apstrSQL & apstrTblNm & "." & apstrMonth & "移動出庫数-"
	apstrSQL = apstrSQL & "(" & apstrTou_SuSQL & ")) END) as 出庫単価"

	if apintShimeFlg = apRIREKI then
		'前月残
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrLastMonth & "末棚卸数) as 前月残数量"
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrLastMonth & apstrTankaNm_Tana & "*" & apstrTblNm & ".前月末棚卸数) as 前月残金額"
		'仕入入庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "仕入入庫数) as 仕入入庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "仕入入庫金額) as 仕入入庫金額"
		'移動入庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "本部移動入庫数+" & apstrTblNm & "." & apstrMonth & "移動入庫数) as 移動入庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "本部移動入庫金額+" & apstrTblNm & "." & apstrMonth & "移動入庫金額) as 移動入庫金額"
		'売上出庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "売上出庫数) as 売上出庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & apstrTankaNm & "*" & apstrTblNm & "." & apstrMonth & "売上出庫数) as 売上出庫金額"
		'入力出庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "入力出庫数) as 入力出庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & apstrTankaNm & "*" & apstrTblNm & "." & apstrMonth & "入力出庫数) as 入力出庫金額"
		'移動出庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "移動出庫数) as 移動出庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "移動出庫金額) as 移動出庫金額"
		'廃棄出庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "ﾒﾆｭｰ廃棄数+" & apstrTblNm & "." & apstrMonth & "食材廃棄数) as 廃棄出庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "((" & apstrTblNm & "." & apstrMonth & apstrTankaNm & ")*(" & apstrTblNm & "." & apstrMonth & "ﾒﾆｭｰ廃棄数+" & apstrTblNm & "." & apstrMonth & "食材廃棄数)) as 廃棄出庫金額"
		'棚卸出庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "棚卸出庫数) as 棚卸出庫数"
	else
		'前月残
		if apstrLastMonth = "前月" then	'前月データ取得時
			apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & ".前月末棚卸数) as 前月残数量"
			apstrSQL = apstrSQL & "," & apstrSUM & "((" & apstrTblNm & "." & apstrLastMonth & apstrTankaNm_Tana & ")*(" & apstrTblNm & ".前月末棚卸数)) as 前月残金額"
		else
			apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrZen_SuSQL & ") as 前月残数量"
			apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrLastMonth & apstrZen_TankaSQL & "*" & apstrZen_SuSQL & ") as 前月残金額"
		end if
		'仕入入庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "仕入入庫数)  as 仕入入庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "仕入入庫金額) as 仕入入庫金額"
		'移動入庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "本部移動入庫数+" & apstrTblNm & "." & apstrMonth & "移動入庫数) as 移動入庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "本部移動入庫金額+" & apstrTblNm & "." & apstrMonth & "移動入庫金額) as 移動入庫金額"
		'売上出庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "売上出庫数) as 売上出庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "売上出庫金額) as 売上出庫金額"
		'入力出庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "入力出庫数) as 入力出庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "入力出庫金額) as 入力出庫金額"
		'移動出庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "移動出庫数) as 移動出庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "移動出庫金額) as 移動出庫金額"
		'廃棄出庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "ﾒﾆｭｰ廃棄数+" & apstrTblNm & "." & apstrMonth & "食材廃棄数) as 廃棄出庫数"
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "ﾒﾆｭｰ廃棄金額+" & apstrTblNm & "." & apstrMonth & "食材廃棄金額) as 廃棄出庫金額"
		'棚卸出庫
		apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & "棚卸出庫数) as 棚卸出庫数"
	end if	

	'当月残
	apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTou_SuSQL & ") as 当月残数量"
	apstrSQL = apstrSQL & "," & apstrSUM & "(" & apstrTblNm & "." & apstrMonth & apstrTou_TankaSQL & "*" & "(" & apstrTou_SuSQL & ")) as 当月残金額"
	apstrSQL = apstrSQL & ",'" & agstrHeader & "' as 年月"
	
	'FROM句--------------------------------------------------------------------------------------------
	apstrSQL = apstrSQL & " FROM ((((((" 
	apstrSQL = apstrSQL & apstrTblNm & " LEFT JOIN M_店舗 ON (" & apstrTblNm & ".店舗CD = M_店舗.店舗CD) AND (" & apstrTblNm & ".企業CD = M_店舗.企業CD))"
	apstrSQL = apstrSQL & " LEFT JOIN M_部門 ON (" & apstrTblNm & ".部門CD = M_部門.部門CD) AND (" & apstrTblNm & ".店舗CD = M_部門.店舗CD) AND (" & apstrTblNm & ".企業CD = M_部門.企業CD))"
	apstrSQL = apstrSQL & " LEFT JOIN M_企業食材 ON (" 
	apstrSQL = apstrSQL & apstrTblNm & ".企業食材CD=M_企業食材.企業食材CD) AND (" & apstrTblNm & ".企業CD=M_企業食材.企業CD)) "
	apstrSQL = apstrSQL & "LEFT JOIN M_大分類 ON (M_大分類.大分類CD=M_企業食材.大分類CD) AND (M_大分類.企業CD=M_企業食材.企業CD)) "
	apstrSQL = apstrSQL & "LEFT JOIN M_中分類 ON (M_中分類.中分類CD=M_企業食材.中分類CD) "
	apstrSQL = apstrSQL & "AND (M_中分類.大分類CD=M_企業食材.大分類CD) AND (M_中分類.企業CD=M_企業食材.企業CD)) "
	apstrSQL = apstrSQL & "LEFT JOIN VM_企業店舗食材 ON VM_企業店舗食材.企業CD = " & apstrTblNm & ".企業CD " 
	apstrSQL = apstrSQL & "AND VM_企業店舗食材.店舗CD = " & apstrTblNm & ".店舗CD AND VM_企業店舗食材.企業食材CD = " & apstrTblNm & ".企業食材CD) "
	apstrSQL = apstrSQL & "LEFT JOIN M_単位 ON (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrDateT & "' THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END) = M_単位.単位CD"

	'WHERE句--------------------------------------------------------------------------------------------
	apstrWhere = " Where 1=1 "
	Select Case agstrProcID
		Case "0"
			'通常機能の場合
			apstrWhere = apstrWhere & " AND " & apstrTblNm & ".企業CD=" & agintLogonKigyoCd
			apstrWhere = apstrWhere & "   AND M_店舗.店舗CD IN (" & agstrKigyoTenpoCSV & ")"
		Case "1", "2"
			'ｼﾞｰｻﾞｰ機能の場合
			If aglngKigyoCd <> "0" Then
				apstrWhere = apstrWhere & " AND " & apstrTblNm & ".企業CD=" & aglngKigyoCd
			End If
			apstrWhere = apstrWhere & "   AND Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8)"
			apstrWhere = apstrWhere & "       + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & agstrKigyoTenpoCSV & ")"
		Case "3"
			'SVR機能の場合
			If aglngKigyoCd <> "0" Then
				apstrWhere = apstrWhere & " AND " & apstrTblNm & ".企業CD=" & aglngKigyoCd
			End If
			apstrWhere = apstrWhere & "   AND Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8)"
			apstrWhere = apstrWhere & "       + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & agstrKigyoTenpoCSV & ")"
	End Select
	'部門別で部門CD指定ありか？
	if agstrKensakuJyouken = "1" and aglngBumonCd <> "NOSELECT" then	
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".部門CD=" & aglngBumonCd
	else
		apstrWhere = apstrWhere & " AND " & apstrTblNm & ".部門CD>=0"
	end if
    '食材大分類CD指定時のみ
    if aglngDaiBunruiCd <> "NOSELECT" And aglngDaiBunruiCd <> Empty then	
		apstrWhere = apstrWhere & " AND M_企業食材.大分類CD='" & aglngDaiBunruiCd & "'" 
	end if
	'食材中分類CD指定時のみ
    if aglngTyuuBunruiCd <> "NOSELECT" And aglngTyuuBunruiCd <> Empty then	
		apstrWhere = apstrWhere & " AND M_企業食材.中分類CD='" & aglngTyuuBunruiCd & "'"
	end if
	'年月指定
	apstrWhere = apstrWhere & " AND " & apstrTblNm & ".年月='" & apstrZaikoYM & "'"
	apstrWhere = apstrWhere & " AND M_企業食材.半製品区分=0"

	apstrSQL = apstrSQL & apstrWhere

	'GROUP BY句--------------------------------------------------------------------------------------------
	'店舗別の場合は集計
	if agstrKensakuJyouken = "0" then	
		apstrSQL = apstrSQL & " GROUP BY " & apstrTblNm & ".店舗CD,M_店舗.店舗名称"
		apstrSQL = apstrSQL & ",M_企業食材.大分類CD,M_大分類.大分類名称,M_企業食材.中分類CD,M_中分類.中分類名称"
		apstrSQL = apstrSQL & "," & apstrTblNm & ".企業食材CD, M_企業食材.企業食材名称,M_単位.単位名称"
	end if

end sub
%>

<%
function afGetTankaKbn()
'************************************************************************
'*  関数名　　: function afGetTankaKbn() 
'*  版数　　　: 001
'*  機能概要　: 単価計算区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/17 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSQL				'SQL文字列
	
	'締年月を抽出
	apstrSQL = " SELECT 単価計算区分 FROM M_在庫ｺﾝﾄﾛｰﾙ" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfGetSearchData(apstrSQL,agintTankaKbn,True)
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = SQL_DATA_NONE
		call asErrorHTML()
		exit function
	case SQL_SUCCESS
	end select
		
	afGetTankaKbn = true

End function
%>

<%
sub asGetHiduke
'************************************************************************
'*  関数名　　: sub asGetHiduke()
'*  版数　　　: 001
'*  機能概要　: 対象日付編集
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/01/24 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintF	
	Dim apintT	

	'対象年月度の開始日、終了日取得
	call csGetGetudoDate(agstrTaisyoYM,agstrKessanD,agintGetudoFlg,agstrDateF,agstrDateT)

	'ﾍｯﾀﾞ
	agstrHeader = left(agstrTaisyoYM,4) & "年" & right(agstrTaisyoYM,2) & "月度" 

	agstrHeader = agstrHeader & _
				  " (" & _
				  left(agstrDateF,4) & "年" & _
			 	  mid(agstrDateF,6,2) & "月" & _
				  right("00" & agstrDateF,2) & "日" & _
				  " ～ " & _
				  left(agstrDateT,4) & "年" & _
				  mid(agstrDateT,6,2) & "月" & _
				  right(agstrDateT,2) & "日" & _
				  ")"
end Sub
%>

<%
Function afGetKigyo(xpArray())
'************************************************************************
'*  関数名　　: Function afGetKigyo(xpArray) 
'*  版数　　　: 001
'*  機能概要　: 企業情報取得
'*  引数　　　: xpArray()
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2004/08/27 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt

	afGetKigyo = False
	
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       M_企業.企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & "     , 決算日"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "     , 単価計算区分"
	xSql = xSql & "     , 締年月"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & "    ON M_企業.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	xSql = xSql & " WHERE 1 = 1"
	Select Case agstrProcID
		Case "0"
			'通常機能の場合
			xSql = xSql & "   AND M_店舗.企業CD = " & agintLogonKigyoCd
			xSql = xSql & "   AND M_店舗.店舗CD IN (" & agstrKigyoTenpoCSV & ")"
		Case "1", "2"
			'ｼﾞｰｻﾞｰ機能の場合
			If aglngKigyoCd <> "0" Then
				xSql = xSql & "   AND M_企業.企業CD = " & aglngKigyoCd
			End If
			xSql = xSql & "   AND Right('00000000' + Convert(Varchar, M_企業.企業CD), 8)"
			xSql = xSql & "       + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & agstrKigyoTenpoCSV & ")"
		Case "3"
			'SVR機能の場合
			If aglngKigyoCd <> "0" Then
				xSql = xSql & "   AND M_企業.企業CD = " & aglngKigyoCd
			End If
			xSql = xSql & "   AND Right('00000000' + Convert(Varchar, M_企業.企業CD), 8)"
			xSql = xSql & "       + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & agstrKigyoTenpoCSV & ")"
	End Select
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xpArray, True)
		Case SQL_NG
			agintError = SQL_NG
			Call asErrorHTML
			Call csOutputLogTxt(err.number, "afGetKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			'agintError = SQL_DATA_NONE
			'Call asErrorHTML
			Exit Function
	End Select
	
	afGetKigyo = True
End Function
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
	
	If CInt(agintError) <> SQL_NG Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, agstrSysDate)
		End If
	End If
	
	'エラー分別
	select case agintError
		case 1
			apstrMsg = "在庫基本マスタに必要なデータが存在しませんでした"
		Case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		Case SQL_NG
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		Case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		Case Else
			apstrMsg = "WKテーブルの作成に失敗しました"
	end select
	
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
<%	if agintEditFlg = 1 then%>
		<body onload="ajPrevOn();">
<%	else%>
		<body onload="ajPrevOn();//setTimeout('csClrRPTSTATUS()',3000);">
<%	end if%>	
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

<%
function afCreateWkData()
'************************************************************************
'*  関数名　　: function afCreateWkData()
'*  版数　　　: 001
'*  機能概要　: ワーク作成
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apobjCommand            'ｺﾏﾝﾄﾞ
    Dim apstrSQL                'SQL文
    Dim apstrSQL2
    Dim xSql
    Dim apstrSyoriGetsudoFrom   '処理月度
    Dim apstrMinGetsudo         '年月

    afCreateWkData=false

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'SQL文作成
	call asMakeSql_rpt(apstrSQL,apstrSQL2)	

    'DB接続
    call cfConnectDatabase
	
	xSql = "INSERT INTO SVG_食材入出庫一覧 ("
	xSql = xSql & " SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,企業名称R"
	xSql = xSql & ",部門CD,部門名称,大分類CD,大分類名称,中分類CD,中分類名称,企業食材CD,企業食材名称"
	xSql = xSql & ",単位名称,出庫単価,前月残数量,前月残金額,仕入入庫数,仕入入庫金額,移動入庫数,移動入庫金額"
	xSql = xSql & ",売上出庫数,売上出庫金額,入力出庫数,入力出庫金額,移動出庫数,移動出庫金額,廃棄出庫数,廃棄出庫金額"
	xSql = xSql & ",棚卸出庫数,当月残数量,当月残金額,年月)"
	xSql = xSql & apstrSQL
	xSql = xSql & apstrSQL2
	
	'SQL実行
	Call cfConnectDatabase
	Call cfExecSql(xSql)
	Call cfCloseDatabase
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afCreateWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		Exit Function
	End If

    afCreateWkData = true

end function

Function afUpdateTanaoroshi()
'************************************************************************
'*  関数名　　: function afUpdateTanaoroshi()
'*  版数　　　: 001
'*  機能概要　: 棚卸出庫金額更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2010/05/13 Ver 001 版数を001とする by oisi
'************************************************************************
    Dim xSql                'SQL文
	
	afUpdateTanaoroshi = False
	
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	xSql = "UPDATE SVG_食材入出庫一覧 SET"
	xSql = xSql & " 棚卸出庫金額 = 前月残金額 + 仕入入庫金額 + 移動入庫金額"
	xSql = xSql & " - 売上出庫金額 - 入力出庫金額 - 移動出庫金額 - 廃棄出庫金額 - 当月残金額"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSysDate & "'"

	'SQL実行
	Call cfConnectDatabase
	Call cfExecSql(xSql)
	Call cfCloseDatabase
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateTanaoroshi(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		Exit Function
	End If
	
	afUpdateTanaoroshi = True
	
End Function

Function afUpdateWorkDataDisplayName()
'************************************************************************
'*  関数名		: afUpdateWorkDataDisplayName() 
'*  版数		: 001
'*  機能概要	: ワークデータの表示企業/店舗名を更新
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*				: 2010/03/23 Rev10.4.16 SVF対応 by oisi
'************************************************************************
	Dim xSqlCommon
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM

On Error Resume Next
	
    afUpdateWorkDataDisplayName = False
    
	'帳票表示設定を取得
	If Not cfGetRptDispConf(agintLogonKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVG_食材入出庫一覧", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, True) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVG_食材入出庫一覧"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVG_食材入出庫一覧"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrSysDate & "'"
	'SQL実行
	Call cfConnectDatabase
	Call cfExecSql(xSql)
	Call cfCloseDatabase
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		Exit Function
	End If
	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function

%>
