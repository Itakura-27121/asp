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
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 締対象表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/24 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim aplngFcKigyo		'FCジー企業CD
Dim aplngKigyoCd		'ﾛｸﾞｲﾝ企業CD
Dim apstrCommandPhase	'実行ﾌｪｰｽﾞ
Dim aglngShorikai		'処理回数
Dim apstrTaisyoData()	'締対象格納
Dim apintTaisyoCnt		'締対象件数
Dim apstrWkTime			'作成日時
Dim apstrShimeYM		'締年月

Const COL_KIGYO=0
Const COL_SHIIRE=1
Const COL_SHIIRENM=2
Const COL_SHIMEDATE=3
Const COL_SHIMEBI=4
Const COL_SHIMEKBN=5
Const COL_OLDSHIME=6
Const COL_MINSHIIRE=7
Const COL_MINSHIHARAI=8
Const COL_BIKO=9
Const COL_KIGYONM=10
Const COL_FLG=11
Const COL_STATUS=12
Const COL_ISAN=13

Const NOT_EXECUTE_COLOR = "DarkGray"

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//検索実行後のコマンド画面の変更処理(検索データ有り)
function jfCommandRedrawOK(pEnable)
{
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKensaku.disabled=false;
	if (pEnable==true){
		parent.fraCommand.imgExec.src="../images/jikko_disable.gif"}
	else{
		parent.fraCommand.imgExec.src="../images/jikko.gif";}
	parent.fraCommand.imgExec.disabled=pEnable;
}

//検索画面初期時のコマンド画面、明細画面の変更処理（実行中）
function jfCommandRedrawNone()
{
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
	parent.fraCommand.imgKensaku.disabled=true;
	parent.fraCommand.imgExec.src="../images/jikko_disable.gif";
	parent.fraCommand.imgExec.disabled=true;
}


//-->
</script>
</head>
<%
	'メイン
	call Main
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'明細表示
	call asMain
	'DB接続解除
	call cfCloseDatabase

End sub
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/23 Ver 001 版数を001とする  by 山村
'************************************************************************

	'データベース接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(90)
	end if

	'ﾛｸﾞｲﾝ企業CD
	aplngKigyoCd = Session("Wk_ComCd")
	
	'引継ﾌｪｲｽﾞ
	apstrCommandPhase = Request("hidCommandPhase")  
	'引継処理回
	aglngShorikai = Request("hidShorikaisu")  
	'締年月
	apstrShimeYM = Request("Shime_Year") & "/" & Request("Shime_Month") 

	
	if Request("hidWkTime")="" then
		apstrWkTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	else
		apstrWkTime=Request("hidWkTime")
	end if
	
	select case apstrCommandPhase
	case "EXECUTE"
	'実行
		if Not(afUpdWk) then exit sub
		if Not(afExecuteDone) then exit sub
		call asEditHTML
	case "DOING"
	'実行中or実行終了
		if Not(afExecuteDone) then exit sub
		call asEditHTML
	case else
	'初期表示
		if Not(afGetTaisyo) then exit sub
		if Request("radDiplay")="1" then
			call asEditHTML2
		else
			call asEditHTML
		end if
	end select
	
end sub
%>

<%
function afGetTaisyo()
'************************************************************************
'*  関数名　　: function afGetTaisyo() 
'*  版数　　　: 001
'*  機能概要　: 締対象データの取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功,false:失敗
'*  備考　　　:
'*  更新履歴　: 2006/08/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql				'SQL
Dim xIsankin			'違算金額
Dim xIdx				'ｲﾝﾃﾞｯｸｽ
Dim xTemp()				'Temp
Dim xCnt				'件数
Dim xZenKaiShime		'前月買掛締日

On Error Resume Next

	afGetTaisyo=false
	
	xSql = "SELECT"
	xSql = xSql & " '" & Session.SessionID & "','" & apstrWkTime & "',M_企業仕入先.企業CD,M_企業.企業名称"
	xSql = xSql & ",M_企業仕入先.仕入先CD,仕入先略称,'" & apstrShimeYM & "'+'/'+RIGHT('0' + CONVERT(varchar, M_企業仕入先.締日), 2)"
	xSql = xSql & ",IsNull(TMP_買掛締.締区分,0),IsNull(TMP_過去買掛締.買掛締日,''),IsNull(TMP_最小仕入.最小精算仕入日,'9999/99/99')"
	xSql = xSql & ",IsNull(TMP_最小支払.最小支払日,'9999/99/99'),IsNull(TMP_買掛結果.処理ﾒｯｾｰｼﾞ,'')"
	xSql = xSql & " FROM M_企業仕入先"
	xSql = xSql & " INNER JOIN (SELECT M_店舗仕入先選択.企業CD,M_店舗仕入先選択.仕入先CD FROM M_店舗仕入先選択"
	xSql = xSql &             " INNER JOIN (SELECT 企業CD,店舗CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd & ") WK_FC店舗"
	xSql = xSql &             " ON M_店舗仕入先選択.企業CD=WK_FC店舗.企業CD"
	xSql = xSql &             " AND M_店舗仕入先選択.店舗CD=WK_FC店舗.店舗CD) WK_FC企業"
	xSql = xSql &    " ON M_企業仕入先.企業CD=WK_FC企業.企業CD"
	xSql = xSql &   " AND M_企業仕入先.仕入先CD=WK_FC企業.仕入先CD"
	xSql = xSql & " INNER JOIN (SELECT FCｵｰﾅｰ企業CD FROM M_FC管理 WHERE 企業CD=" & aplngKigyoCd & " AND 仕入請求率<>0) M_FC管理"
	xSql = xSql &    " ON M_企業仕入先.企業CD=M_FC管理.FCｵｰﾅｰ企業CD"
	'企業
	xSql = xSql & " LEFT JOIN M_企業 ON M_企業仕入先.企業CD=M_企業.企業CD"
	'締ﾁｪｯｸ
	xSql = xSql & " LEFT JOIN (SELECT S_買掛締F.企業CD,S_買掛締F.仕入先CD,1 締区分 FROM S_買掛締F"
	xSql = xSql &            " INNER JOIN M_企業仕入先 ON S_買掛締F.企業CD=M_企業仕入先.企業CD AND S_買掛締F.仕入先CD=M_企業仕入先.仕入先CD"
	xSql = xSql &            " WHERE S_買掛締F.買掛締年月日>='" & apstrShimeYM & "'+'/'+RIGHT('0' + CONVERT(varchar, M_企業仕入先.締日), 2)"
	xSql = xSql &            " GROUP BY S_買掛締F.企業CD,S_買掛締F.仕入先CD) TMP_買掛締"
	xSql = xSql &  " ON M_企業仕入先.企業CD=TMP_買掛締.企業CD"
	xSql = xSql & " AND M_企業仕入先.仕入先CD=TMP_買掛締.仕入先CD"
	'過去締ﾁｪｯｸ
	xSql = xSql & " LEFT JOIN (SELECT S_買掛締F.企業CD,S_買掛締F.仕入先CD,MAX(買掛締年月日) 買掛締日 FROM S_買掛締F"
	xSql = xSql &            " INNER JOIN M_企業仕入先 ON S_買掛締F.企業CD=M_企業仕入先.企業CD AND S_買掛締F.仕入先CD=M_企業仕入先.仕入先CD"
	xSql = xSql &            " WHERE S_買掛締F.買掛締年月日<'" & apstrShimeYM & "'+'/'+RIGHT('0' + CONVERT(varchar, M_企業仕入先.締日), 2)"
	xSql = xSql &            " GROUP BY S_買掛締F.企業CD,S_買掛締F.仕入先CD) TMP_過去買掛締"
	xSql = xSql &  " ON M_企業仕入先.企業CD=TMP_過去買掛締.企業CD"
	xSql = xSql & " AND M_企業仕入先.仕入先CD=TMP_過去買掛締.仕入先CD"
	'過去仕入ﾁｪｯｸ
	xSql = xSql & " LEFT JOIN (SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.仕入先CD,MIN(精算仕入日) 最小精算仕入日 FROM S_仕入伝票HF"
	xSql = xSql &            " INNER JOIN M_企業仕入先 ON S_仕入伝票HF.企業CD=M_企業仕入先.企業CD AND S_仕入伝票HF.仕入先CD=M_企業仕入先.仕入先CD"
	xSql = xSql &            " WHERE S_仕入伝票HF.精算仕入日<='" & apstrShimeYM & "'+'/'+RIGHT('0' + CONVERT(varchar, M_企業仕入先.締日), 2)"
	xSql = xSql &            " GROUP BY S_仕入伝票HF.企業CD,S_仕入伝票HF.仕入先CD) TMP_最小仕入"
	xSql = xSql &  " ON M_企業仕入先.企業CD=TMP_最小仕入.企業CD"
	xSql = xSql & " AND M_企業仕入先.仕入先CD=TMP_最小仕入.仕入先CD"
	'過去支払ﾁｪｯｸ
	xSql = xSql & " LEFT JOIN (SELECT K_支払伝票HF.企業CD,K_支払伝票HF.仕入先CD,MIN(K_支払伝票HF.支払日) 最小支払日 FROM K_支払伝票HF"
	xSql = xSql &            " INNER JOIN M_企業仕入先 ON K_支払伝票HF.企業CD=M_企業仕入先.企業CD AND K_支払伝票HF.仕入先CD=M_企業仕入先.仕入先CD"
	xSql = xSql &            " WHERE K_支払伝票HF.支払日<='" & apstrShimeYM & "'+'/'+RIGHT('0' + CONVERT(varchar, M_企業仕入先.締日), 2)"
	xSql = xSql &            " GROUP BY K_支払伝票HF.企業CD,K_支払伝票HF.仕入先CD) TMP_最小支払"
	xSql = xSql &  " ON M_企業仕入先.企業CD=TMP_最小支払.企業CD"
	xSql = xSql & " AND M_企業仕入先.仕入先CD=TMP_最小支払.仕入先CD"
	'処理結果ﾁｪｯｸ
	xSql = xSql & " LEFT JOIN (SELECT WS_買掛締め管理.企業CD,WS_買掛締め管理.仕入先CD,処理ﾒｯｾｰｼﾞ FROM WS_買掛締め管理"
	xSql = xSql &            " INNER JOIN M_企業仕入先 ON WS_買掛締め管理.企業CD=M_企業仕入先.企業CD AND WS_買掛締め管理.仕入先CD=M_企業仕入先.仕入先CD"
	xSql = xSql &            " WHERE WS_買掛締め管理.締年月日='" & apstrShimeYM & "'+'/'+RIGHT('0' + CONVERT(varchar, M_企業仕入先.締日), 2)"
	xSql = xSql &            " GROUP BY WS_買掛締め管理.企業CD,WS_買掛締め管理.仕入先CD,処理ﾒｯｾｰｼﾞ) TMP_買掛結果"
	xSql = xSql &  " ON M_企業仕入先.企業CD=TMP_買掛結果.企業CD"
	xSql = xSql & " AND M_企業仕入先.仕入先CD=TMP_買掛結果.仕入先CD"	
	'WHERE
	xSql = xSql & " WHERE Not(TMP_最小仕入.最小精算仕入日 Is Null And TMP_最小支払.最小支払日 Is Null)"
	if Request("selFcKigyo")<>"NOSELECT" then
		xSql = xSql &   " AND M_企業仕入先.企業CD=" & Request("selFcKigyo")
	end if
	if LEFT(Request("selShimebiList"),8)<>"NOSELECT" then
		xSql = xSql &   " AND M_企業仕入先.締日 IN (" & LEFT(Request("selShimebiList"),8) & ")"
	end if
	xSql = xSql & " GROUP BY M_企業仕入先.企業CD,M_企業仕入先.企業CD,M_企業仕入先.仕入先CD,M_企業仕入先.締日,仕入先略称,TMP_買掛締.締区分,TMP_過去買掛締.買掛締日"
	xSql = xSql &          ",TMP_最小仕入.最小精算仕入日,TMP_最小支払.最小支払日,TMP_買掛結果.処理ﾒｯｾｰｼﾞ,M_企業.企業名称"
	
	select case cfMkArraySearchData(xSql,apintTaisyoCnt,apstrTaisyoData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select
		
	for xIdx=0 to apintTaisyoCnt-1
		
		xIsankin=0
		if cint(apstrTaisyoData(7,xIdx)) = 0 then
		'買掛締前の場合のみ違算金額を求める
			'前月締取得
			xZenKaiShime=Left(Format(DateAdd("m",-1,Left(apstrTaisyoData(6,xIdx),8) & "01"),"yyyy/mm/dd"),8) & Right(apstrTaisyoData(6,xIdx),2)
			if LEFT(xZenKaiShime,7)=LEFT(apstrTaisyoData(8,xIdx),7) then
				xZenKaiShime=apstrTaisyoData(8,xIdx)
			end if
		
			'違算金額取得
			xSql = "SELECT IsNull(売掛金,0)-IsNull(買掛金,0)"
			xSql = xSql & " FROM M_FC管理"
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,SUM(CASE WHEN 伝票区分=1 THEN -店舗伝票合計金額 ELSE 店舗伝票合計金額 END) 買掛金 FROM S_仕入伝票HF"
			xSql = xSql &             " WHERE 企業CD=" & apstrTaisyoData(2,xIdx)
			xSql = xSql &               " AND 仕入先CD=" & apstrTaisyoData(4,xIdx)
			xSql = xSql &               " AND 精算仕入日>'" & xZenKaiShime & "'"
			xSql = xSql &               " AND 精算仕入日<='" & apstrTaisyoData(6,xIdx) & "'"
			xSql = xSql &             " GROUP BY 企業CD) TMP_仕入"
			xSql = xSql &   " ON M_FC管理.FCｵｰﾅｰ企業CD=TMP_仕入.企業CD"
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,SUM(CASE WHEN 伝票区分=1 THEN -店舗伝票合計金額 ELSE 店舗伝票合計金額 END) 売掛金 FROM S_売上伝票HF"
			xSql = xSql &            " WHERE 企業CD=" & apstrTaisyoData(2,xIdx)
			xSql = xSql &            " AND 仕入先CD=" & apstrTaisyoData(4,xIdx)
			xSql = xSql &            " AND 売上日>'" & xZenKaiShime & "'"
			xSql = xSql &            " AND 売上日<='" & apstrTaisyoData(6,xIdx) & "'"
			xSql = xSql &        " GROUP BY 企業CD) TMP_売上"
			xSql = xSql &   " ON M_FC管理.FCｵｰﾅｰ企業CD=TMP_売上.企業CD"
			xSql = xSql & " WHERE M_FC管理.企業CD=" & aplngKigyoCd
			xsql = xSql &   " AND M_FC管理.FCｵｰﾅｰ企業CD=" & apstrTaisyoData(2,xIdx)
			select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
			case SQL_SUCCESS
				xIsankin=xtemp(0,0)
			case SQL_NG
			'Dbエラー時処理
				call asErrorHTML(SQL_NG)
				exit function
			end select
		end if
		
		xSql = "INSERT INTO WK_買掛締対象 ("
		xSql = xSql & " SESSIONID,作成日時,企業CD,企業名称,仕入先CD,仕入先名称,締年月日,買掛締区分,過去買掛締,最小仕入日,最小支払日,違算金額,備考)"
		xSql = xSql & " VALUES ("
		xSql = xSql & " '" & apstrTaisyoData(0,xIdx) & "'"
		xSql = xSql & ",'" & apstrTaisyoData(1,xIdx) & "'"
		xSql = xSql & "," & apstrTaisyoData(2,xIdx) 
		xSql = xSql & ",'" & apstrTaisyoData(3,xIdx) & "'"
		xSql = xSql & "," & apstrTaisyoData(4,xIdx) 
		xSql = xSql & ",'" & apstrTaisyoData(5,xIdx) & "'"
		xSql = xSql & ",'" & apstrTaisyoData(6,xIdx) & "'"
		xSql = xSql & "," & apstrTaisyoData(7,xIdx) 
		xSql = xSql & ",'" & apstrTaisyoData(8,xIdx) & "'" 
		xSql = xSql & ",'" & apstrTaisyoData(9,xIdx) & "'"
		xSql = xSql & ",'" & apstrTaisyoData(10,xIdx) & "'"
		xSql = xSql & "," & xIsankin
		if ccur(xIsankin)=0 then
			xSql = xSql & ",'" & apstrTaisyoData(11,xIdx) & "')"
		else
			xSql = xSql & ",'違算金額： " & FormatNumber(xIsankin,0) & "円')"
		end if	
		objConn.execute xSql
		if err<>0 then
			call asErrorHTML(SQL_NG)
			exit function
		end if
	next

	xSql = " SELECT 企業CD,仕入先CD,仕入先名称,締年月日,CASE WHEN RIGHT(締年月日,2)=99 THEN '月末' ELSE RIGHT(締年月日,2) END"
	xSql = xSql & ",買掛締区分,過去買掛締,最小仕入日,最小支払日,備考,企業名称"
	xSql = xSql & ",0,0,違算金額"
	xSql = xSql & " FROM WK_買掛締対象"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrWkTime & "'"
	select case cfMkArraySearchData(xSql,apintTaisyoCnt,apstrTaisyoData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	afGetTaisyo=true
	
End function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成(企業-仕入先)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xRow			'ｲﾝﾃﾞｯｸｽ
Dim xShime			'種類(項目)
Dim xBiko			'備考
Dim xBgColor		'背景色
Dim xFrColor		'字色
Dim xCheck			'選択
Dim xZenShimeMonth	'前回買掛締月
Dim xShimeFrom		'今回買掛締期間
Dim xShimeTo		'今回買掛締期間
Dim xBk_Kigyo		'企業CDﾊﾞｯｸｱｯﾌﾟ
Dim xEnable			'使用可否

%>
	
<body>

	<form method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
<%	select case apstrCommandPhase
	case "" 	'初期検索時のみ
%>
	<table WIDTH="100%" height="26px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr height="23px">
		<td noWrap ALIGN="Right">
			<INPUT type="button" value="全件選択" name="btnChecked_All" style="WIDTH: 90px" disabled onclick="afSentakuChecked(true)"></td>
		<td width="10px"></td>
		<td noWrap ALIGN="Left">
			<INPUT type="button" value="全件選択解除" name="btnChecked_None" style="WIDTH: 90px" disabled onclick="afSentakuChecked(false)"></td>
	</tr>
	</table>
<%	case "DOING","EXECUTE"
%>
	<meta HTTP-EQUIV="Refresh" CONTENT="10;URL=meisai.asp
				?hidCommandPhase=DOING
				&amp;Shime_Year=<%=Request("Shime_Year")%>
				&amp;Shime_Month=<%=Request("Shime_Month") %>
				&amp;hidWkTime=<%=apstrWkTime %>
				&amp;hidShimePatern=<%=Request("hidShimePatern")%>">
	<center>１０秒おきに自動的に更新されます。</center>
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="300px"
	 bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
	<tr height="23px" bgcolor="<% = BUYING_TABLE_FIELD %>">
		<td><marquee><b><font color=red><%=Request("Shime_Year") & "年" & Request("Shime_Month") & "月処理中・・・"%></font></b></marquee></td></tr>
	</table>
<%	end select	%>
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="750px"
	 bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
		<tr height="23px" bgcolor="<% = BUYING_TABLE_TITLE %>">
			<td noWrap width="7%" ALIGN="center"><font color="white">選択</font></td>
			<td noWrap width="50%" ALIGN="center"><font color="white">仕入先名</font></td>
			<td noWrap width="8%" ALIGN="center"><font color="white">種類</font></td>
			<td noWrap width="8%" ALIGN="center"><font color="white">締日</font></td>
			<td noWrap width="27%" ALIGN="center"><font color="white">備考</font></td>
		</tr>
<%
	xBk_Kigyo=0
	xEnable="true"
	for xRow=0 to apintTaisyoCnt-1

		'初期値ｾｯﾄ	
		xBgColor=NOT_EXECUTE_COLOR
		xFrColor="white"
		xBiko=cfSetSpace(apstrTaisyoData(COL_BIKO,xRow))
		if cint(apstrTaisyoData(COL_SHIMEKBN,xRow))=1 then
		'締済みﾁｪｯｸ
			xShime="締済"
			xCheck="&nbsp;"
		else 
			if right(apstrTaisyoData(COL_SHIMEDATE,xRow),2)="99" then
				xShimeFrom=left(apstrTaisyoData(COL_SHIMEDATE,xRow),8) & "01"
			else
				xShimeFrom=Format(DateAdd("d",1,DateAdd("m",-1,apstrTaisyoData(COL_SHIMEDATE,xRow))),"yyyy/mm/dd")
			end if
			xShimeTo=apstrTaisyoData(COL_SHIMEDATE,xRow)
			'前回買掛締ﾁｪｯｸ
			if apstrTaisyoData(COL_OLDSHIME,xRow)="" then
			'前回締無
				if apstrTaisyoData(COL_MINSHIIRE,xRow)<xShimeFrom or apstrTaisyoData(COL_MINSHIHARAI,xRow)<xShimeFrom then
				'前月度以前のデータ有(仕入,支払)
					xShime="前無"
					xCheck="&nbsp;"
				else
					xBgColor=BUYING_TABLE_FIELD
					xFrColor="black"
					xShime="&nbsp;"
				end if
			else
			'前回締有
				xZenShimeMonth=left(Format(DateAdd("m",-1,apstrShimeYM & "/01"),"yyyy/mm/dd"),7)
				if left(apstrTaisyoData(COL_OLDSHIME,xRow),7)<xZenShimeMonth then
					xShime="前無"
					xCheck="&nbsp;"
				else
					if apstrTaisyoData(COL_SHIMEDATE,xRow)>left(apstrWkTime,10) then 
						xShime="　"
					else
						xBgColor=BUYING_TABLE_FIELD
						xFrColor="black"
						xShime="&nbsp;"
					end if
				end if
			end if
		end if	
		
		if xShime="&nbsp;" then
		'締処理可能
			if apstrTaisyoData(COL_FLG,xRow)="1" then
				xCheck="checked disabled"
				if apstrTaisyoData(COL_STATUS,xRow)="1" then
					xBiko="<marquee><b><font color=blue>処理中・・・</font></b></marquee>"
				end if
			else
				if apstrCommandPhase="" then
					xCheck=""
				else
					xCheck="disabled"
				end if
			end if
			xCheck="<input type=checkbox name='chk" & apstrTaisyoData(COL_KIGYO,xRow) & "' value='" & apstrTaisyoData(COL_SHIIRE,xRow) & "' " & xCheck & ">"
			xEnable="false"
		else
			xCheck="&nbsp;"
		end if	
		if clng(xBk_Kigyo)<>clng(apstrTaisyoData(COL_KIGYO,xRow)) then
			xBk_Kigyo=apstrTaisyoData(COL_KIGYO,xRow)
%>
		<tr height="20px" bgcolor=Peru>
			<td noWrap ALIGN="left" colspan="5" ><b><%=apstrTaisyoData(COL_KIGYONM,xRow)%></b>
				<input type="hidden" name="hidFcKigyo" value="<%=apstrTaisyoData(COL_KIGYO,xRow)%>">
			</td></tr>

<%		end if
%>
		<tr height="24px" bgcolor="<% = xBgColor %>">
			<td noWrap ALIGN="center"><%=xCheck%></td>
			<td noWrap ALIGN="left"><font color="<%=xFrColor%>"><%= cfSetSpace(apstrTaisyoData(COL_SHIIRENM,xRow)) %></font></td>
			<td noWrap ALIGN="center"><font color="<%=xFrColor%>"><%=cfSetSpace(xShime)%></font></td>
			<td noWrap ALIGN="center"><font color="<%=xFrColor%>"><%= apstrTaisyoData(COL_SHIMEBI,xRow) %></font></td>
			<td noWrap ALIGN="left"><font color="<%=xFrColor%>"><%= xBiko %></font></td>
		</tr>
<%	next	
	
%>
	</table>
		<input type="hidden" name="Shime_Year" value="<%=Request("Shime_Year")%>">
		<input type="hidden" name="Shime_Month" value="<%=Request("Shime_Month")%>">
		<input type="hidden" name="hidShimePatern" value="<%=Request("hidShimePatern")%>">
		<input type="hidden" name="hidCommandPhase" value="EXECUTE">
		<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
	</form>
	
</body>
<script Language="JavaScript">
<!--
<%	select case apstrCommandPhase
	case "" 	%>
	frmIchiran.btnChecked_All.disabled = <%=xEnable%>
	frmIchiran.btnChecked_None.disabled = <%=xEnable%>
	jfCommandRedrawOK(<%=xEnable%>);
<%  case "DONE"	%>
	jfCommandRedrawOK(true);
<%  case else	%>
	jfCommandRedrawNone();
<%  end select	%>

//全行チェック(on/off)
function afSentakuChecked(apFlg)
{
	if (frmIchiran.hidFcKigyo.length>1){ 
		for (jIdx=0;jIdx<frmIchiran.hidFcKigyo.length;jIdx++){
			if (frmIchiran.elements["chk" + frmIchiran.hidFcKigyo[jIdx].value]=="[object]"){
				if (frmIchiran.elements["chk" + frmIchiran.hidFcKigyo[jIdx].value].length>1){
					for (jIdx2=0;jIdx2<frmIchiran.elements["chk" + frmIchiran.hidFcKigyo[jIdx].value].length;jIdx2++){
						frmIchiran.elements["chk" + frmIchiran.hidFcKigyo[jIdx].value][jIdx2].checked = apFlg;
					}
				}else{
					frmIchiran.elements["chk" + frmIchiran.hidFcKigyo[jIdx].value].checked = apFlg;
				}
			}
		}
	}else{
		if (frmIchiran.elements["chk" + frmIchiran.hidFcKigyo.value].length>1){
			for (jIdx2=0;jIdx2<frmIchiran.elements["chk" + frmIchiran.hidFcKigyo.value].length;jIdx2++){
				frmIchiran.elements["chk" + frmIchiran.hidFcKigyo.value][jIdx2].checked = apFlg;
			}
		}else{
			frmIchiran.elements["chk" + frmIchiran.hidFcKigyo.value].checked = apFlg;
		}
	}
}
function afSentakuOnCheck()
{
	if (frmIchiran.hidFcKigyo.length>1){ 
		for (jIdx=0;jIdx<frmIchiran.hidFcKigyo.length;jIdx++){
			if (frmIchiran.elements["chk" + frmIchiran.hidFcKigyo[jIdx].value]=="[object]"){
				if (frmIchiran.elements["chk" + frmIchiran.hidFcKigyo[jIdx].value].length>1){
					for (jIdx2=0;jIdx2<frmIchiran.elements["chk" + frmIchiran.hidFcKigyo[jIdx].value].length;jIdx2++){
						if (frmIchiran.elements["chk" + frmIchiran.hidFcKigyo[jIdx].value][jIdx2].checked){return true;}
					}
				}else{
					if (frmIchiran.elements["chk" + frmIchiran.hidFcKigyo[jIdx].value].checked){return true;}
				}
			}
		}
	}else{
		if (frmIchiran.elements["chk" + frmIchiran.hidFcKigyo.value].length>1){
			for (jIdx2=0;jIdx2<frmIchiran.elements["chk" + frmIchiran.hidFcKigyo.value].length;jIdx2++){
				if (frmIchiran.elements["chk" + frmIchiran.hidFcKigyo.value][jIdx2].checked){return true;}
			}
		}else{
			if (frmIchiran.elements["chk" + frmIchiran.hidFcKigyo.value].checked){return true;}
		}
	}
	return false;
}
//-->
</script>
</html>

<%
end sub
%>

<%
Sub asEditHTML2()
'************************************************************************
'*  関数名　　: Sub asEditHTML2() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成(企業)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xRow			'ｲﾝﾃﾞｯｸｽ
Dim xBgColor		'背景色
Dim xFrColor		'字色
Dim xZenShimeMonth	'前回買掛締月
Dim xShimeFrom		'今回買掛締期間
Dim xShimeTo		'今回買掛締期間

Dim xEnable			'使用可否
Dim xCheckCnt		'選択可能ｶｳﾝﾀ
Dim xShiireSaki		'締対象仕入先(ｶﾝﾏ区切)

Dim xCheck			'選択
Dim xKigyo			'企業CD
Dim xKigyoNm		'企業名称
Dim xShime			'種類(項目)
Dim xShimeDay		'締日
Dim xBiko			'備考
Dim xIsanKin		'違算金額
%>
	
<body>

	<form method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
	<table WIDTH="100%" height="26px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr height="23px">
		<td noWrap ALIGN="Right">
			<INPUT type="button" value="全件選択" name="btnChecked_All" style="WIDTH: 90px" disabled onclick="afSentakuChecked(true)"></td>
		<td width="10px"></td>
		<td noWrap ALIGN="Left">
			<INPUT type="button" value="全件選択解除" name="btnChecked_None" style="WIDTH: 90px" disabled onclick="afSentakuChecked(false)"></td>
	</tr>
	</table>
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="750px"
	 bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
	<tr height="23px" bgcolor="<% = BUYING_TABLE_TITLE %>">
		<td noWrap width="7%" ALIGN="center"><font color="white">選択</font></td>
		<td noWrap width="50%" ALIGN="center"><font color="white">企業名</font></td>
		<td noWrap width="8%" ALIGN="center"><font color="white">種類</font></td>
		<td noWrap width="8%" ALIGN="center"><font color="white">締日</font></td>
		<td noWrap width="27%" ALIGN="center"><font color="white">備考</font></td>
	</tr>
<%
	'初期値設定
	xKigyo=apstrTaisyoData(COL_KIGYO,0)
	xCheckCnt=0
	xShiireSaki=""
	xBiko="　"
	xShimeDay=apstrTaisyoData(COL_SHIMEBI,0)
	xEnable="true"
	xIsanKin=0
	for xRow=0 to apintTaisyoCnt-1
	
		if clng(xKigyo)<>clng(apstrTaisyoData(COL_KIGYO,xRow)) then
			if cint(xCheckCnt)>0 then
				xCheck="<input type=checkbox name='hidFcKigyo' value='" & xKigyo & "'>"
				xBgColor=BUYING_TABLE_FIELD
				xFrColor="black"
				xShime="&nbsp;"
				xEnable="false"
				if xIsanKin<>0 then
					xBiko="違算金額： " & FormatNumber(xIsankin,0) & "円"
				end if
			else
				xCheck="&nbsp;"
				xBgColor=NOT_EXECUTE_COLOR
				xFrColor="white"
			end if
			xShiireSaki=Mid(xShiireSaki,2)
%>
	<tr height="24px" bgcolor="<% = xBgColor %>">
		<td noWrap ALIGN="center"><%=xCheck%></td>
		<td noWrap ALIGN="left"><font color="<%=xFrColor%>"><%= cfSetSpace(xKigyoNm) %></font></td>
		<td noWrap ALIGN="center"><font color="<%=xFrColor%>"><%=cfSetSpace(xShime)%></font></td>
		<td noWrap ALIGN="center"><font color="<%=xFrColor%>"><%= cfSetSpace(xShimeDay) %></font></td>
		<td noWrap ALIGN="left"><font color="<%=xFrColor%>"><%= xBiko %></font>
			<input type="hidden" name="chk<%=xKigyo%>" value="<%=xShiireSaki%>">
		</td>
	</tr>
<%	
			xCheckCnt=0
			xShiireSaki=""
			xShime=""
			xBiko="　"
			xShimeDay=apstrTaisyoData(COL_SHIMEBI,xRow)
			xIsanKin=0
		end if

		if cint(apstrTaisyoData(COL_SHIMEKBN,xRow))=1 then
		'締済みﾁｪｯｸ
			if xShime<>"前無" then
				xShime="締済"
			end if
		else 
			if right(apstrTaisyoData(COL_SHIMEDATE,xRow),2)="99" then
				xShimeFrom=left(apstrTaisyoData(COL_SHIMEDATE,xRow),8) & "01"
			else
				xShimeFrom=Format(DateAdd("d",1,DateAdd("m",-1,apstrTaisyoData(COL_SHIMEDATE,xRow))),"yyyy/mm/dd")
			end if
			xShimeTo=apstrTaisyoData(COL_SHIMEDATE,xRow)
			'前回買掛締ﾁｪｯｸ
			if apstrTaisyoData(COL_OLDSHIME,xRow)="" then
			'前回締無
				if apstrTaisyoData(COL_MINSHIIRE,xRow)<xShimeFrom or apstrTaisyoData(COL_MINSHIHARAI,xRow)<xShimeFrom then
				'前月度以前のデータ有(仕入,支払)
					xShime="前無"
				else
					xCheckCnt=cint(xCheckCnt)+1
					xShiireSaki=xShiireSaki & "," & apstrTaisyoData(COL_SHIIRE,xRow)
				end if
			else
			'前回締有
				xZenShimeMonth=left(Format(DateAdd("m",-1,apstrShimeYM & "/01"),"yyyy/mm/dd"),7)
				if left(apstrTaisyoData(COL_OLDSHIME,xRow),7)<xZenShimeMonth then
					xShime="前無"
				else
					if apstrTaisyoData(COL_SHIMEDATE,xRow)>left(apstrWkTime,10) then 
						xShime="　"
					else
						xCheckCnt=cint(xCheckCnt)+1
						xShiireSaki=xShiireSaki & "," & apstrTaisyoData(COL_SHIIRE,xRow)
					end if
				end if
			end if
		end if	
		xIsanKin=ccur(xIsanKin)+ccur(apstrTaisyoData(COL_ISAN,xRow))
		xKigyo=apstrTaisyoData(COL_KIGYO,xRow)
		xKigyoNm=apstrTaisyoData(COL_KIGYONM,xRow)
		if xBiko<>"" then
			xBiko=cfSetSpace(apstrTaisyoData(COL_BIKO,xRow))
		end if
		if xShimeDay<>apstrTaisyoData(COL_SHIMEBI,xRow) then
			xShimeDay="　"
		end if
	next
		
	if cint(xCheckCnt)>0 then
		xCheck="<input type=checkbox name='hidFcKigyo' value='" & xKigyo & "'>"
		xBgColor=BUYING_TABLE_FIELD
		xFrColor="black"
		xShime="&nbsp;"
		xEnable="false"
		if xIsanKin<>0 then
			xBiko="違算金額： " & FormatNumber(xIsankin,0) & "円"
		end if
	else
		xCheck="&nbsp;"
		xBgColor=NOT_EXECUTE_COLOR
		xFrColor="white"
	end if
	xShiireSaki=Mid(xShiireSaki,2)
%>
	<tr height="24px" bgcolor="<% = xBgColor %>">
		<td noWrap ALIGN="center"><%=xCheck%></td>
		<td noWrap ALIGN="left"><font color="<%=xFrColor%>"><%= cfSetSpace(xKigyoNm) %></font></td>
		<td noWrap ALIGN="center"><font color="<%=xFrColor%>"><%=xShime%></font></td>
		<td noWrap ALIGN="center"><font color="<%=xFrColor%>"><%= cfSetSpace(xShimeDay) %></font></td>
		<td noWrap ALIGN="left"><font color="<%=xFrColor%>"><%= xBiko %></font>
			<input type="hidden" name="chk<%=xKigyo%>" value="<%=xShiireSaki%>">
		</td>
	</tr>
	</table>
		<input type="hidden" name="Shime_Year" value="<%=Request("Shime_Year")%>">
		<input type="hidden" name="Shime_Month" value="<%=Request("Shime_Month")%>">
		<input type="hidden" name="hidShimePatern" value="<%=Request("hidShimePatern")%>">
		<input type="hidden" name="hidCommandPhase" value="EXECUTE">
		<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
	</form>
	
</body>
<script Language="JavaScript">
<!--
	frmIchiran.btnChecked_All.disabled = <%=xEnable%>
	frmIchiran.btnChecked_None.disabled = <%=xEnable%>
	jfCommandRedrawOK(<%=xEnable%>);

//全行チェック(on/off)
function afSentakuChecked(apFlg)
{
	if (frmIchiran.hidFcKigyo.length>1){ 
		for (jIdx=0;jIdx<frmIchiran.hidFcKigyo.length;jIdx++){
			frmIchiran.hidFcKigyo[jIdx].checked = apFlg;
		}
	}else{
		frmIchiran.hidFcKigyo.checked = apFlg;
	}
}
function afSentakuOnCheck()
{
	if (frmIchiran.hidFcKigyo.length>1){ 
		for (jIdx=0;jIdx<frmIchiran.hidFcKigyo.length;jIdx++){
			if (frmIchiran.hidFcKigyo[jIdx].checked){return true;}
		}
	}else{
		if (frmIchiran.hidFcKigyo.checked){return true;}
	}
	return false;
}
//-->
</script>
</html>

<%
end sub
%>

<%
function afUpdWk()
'************************************************************************
'*  関数名　　: afUpdWk() 
'*  版数　　　: 001
'*  機能概要　: WK更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xKigyo
Dim xShiiresaki
Dim xIdx
Dim xCnt
	
On error resume next

	afUpdWk=false
	
	xKigyo = Split(Request("hidFcKigyo"),",")

	for xIdx=0 to ubound(xKigyo)
	
		xShiiresaki = Replace(Request("chk" & Replace(xKigyo(xIdx)," ",""))," ","")
		if xShiiresaki<>"" then
			xSql = "UPDATE WK_買掛締対象 SET"
			xSql = xSql & " 処理ﾌﾗｸﾞ=1"
			xSql = xSql & " WHERE 企業CD=" & xKigyo(xIdx)
			xSql = xSql &   " AND 仕入先CD IN (" & xShiiresaki & ")"
			xSql = xSql &   " AND SESSIONID='" & session.SessionID & "'"
			xSql = xSql &   " AND 作成日時='" & apstrWkTime & "'"
			
			objConn.execute xSql
			
			if err<>0 then
				call asErrorHTML(99)
				exit function
			end if
		end if
		
	next

	xSql = "DELETE WS_買掛締め管理"
	xSql = xSql & " FROM WS_買掛締め管理"
	xSql = xSql & " INNER JOIN WK_買掛締対象" 
	xSql = xSql &    " ON WS_買掛締め管理.企業CD=WK_買掛締対象.企業CD"
	xSql = xSql &   " AND WS_買掛締め管理.仕入先CD=WK_買掛締対象.仕入先CD"
	xSql = xSql &   " AND WS_買掛締め管理.締年月日=WK_買掛締対象.締年月日"
	xSql = xSql & " WHERE WK_買掛締対象.SESSIONID='" & session.SessionID & "'"
	xSql = xSql &   " AND WK_買掛締対象.作成日時='" & apstrWkTime & "'"
	xSql = xSql &   " AND WK_買掛締対象.処理ﾌﾗｸﾞ=1" 
	objConn.execute xSql
			
	if err<>0 then
		call asErrorHTML(99)
		exit function
	end if
	
	xSql = "INSERT INTO WS_買掛締め管理("
	xSql = xSql & " 企業CD,仕入先CD,締年月日,処理回,処理ｽﾃｰﾀｽ)"
	xSql = xSql & "	SELECT 企業CD,仕入先CD,締年月日,0 処理回,0"
	xSql = xSql & " FROM WK_買掛締対象" 
	xSql = xSql & " WHERE SESSIONID='" & session.SessionID & "'"
	xSql = xSql &   " AND 作成日時='" & apstrWkTime & "'"
	xSql = xSql &   " AND 処理ﾌﾗｸﾞ=1" 
	objConn.execute xSql
			
	if err<>0 then
		call asErrorHTML(99)
		exit function
	end if
				
	afUpdWk=true

end function
%>

<%
function afExecuteDone()
'************************************************************************
'*  関数名　　: afUpdWk() 
'*  版数　　　: 001
'*  機能概要　: WK更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql			'SQL
Dim wshShell		'オブジェクト
Dim xCommand		'VBに渡す引数 企業CD(8),締年月(7),ﾕｰｻﾞID(8)
Dim xKigyo()
Dim xTemp

	afExecuteDone=false
	
	'対象データの取得
	xSql = "SELECT TOP 1 WS_買掛締め管理.企業CD,LEFT(WS_買掛締め管理.締年月日,7),WS_買掛締め管理.処理ｽﾃｰﾀｽ"
	xSql = xSql & " FROM WS_買掛締め管理"
	xSql = xSql & " INNER JOIN (SELECT 企業CD,仕入先CD,締年月日 FROM WK_買掛締対象"
	xSql = xSql &             " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql &               " AND 作成日時='" & apstrWkTime & "') WK_買掛締対象"
	xSql = xSql &    " ON WS_買掛締め管理.企業CD=WK_買掛締対象.企業CD"
	xSql = xSql &   " AND WS_買掛締め管理.仕入先CD=WK_買掛締対象.仕入先CD"
	xSql = xSql &   " AND WS_買掛締め管理.締年月日=WK_買掛締対象.締年月日"
	xSql = xSql & " WHERE WS_買掛締め管理.処理ｽﾃｰﾀｽ<=1"
	xSql = xSql & " ORDER BY WS_買掛締め管理.処理ｽﾃｰﾀｽ DESC,WS_買掛締め管理.企業CD"
	select case cfMkArraySearchData(xSql,xTemp,xKigyo,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		apstrCommandPhase="DONE"
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_SUCCESS
		if cstr(xKigyo(2,0))="0" then
			xCommand = RIGHT("00000000" & cstr(xKigyo(0,0)),8)  
			xCommand = xCommand & xKigyo(1,0)
			xCommand = xCommand & RIGHT("        " & cstr(Session("LogonID")),8)

			Set wshShell = Server.CreateObject("WScript.Shell")
			wshShell.Run SERVER_EXEPATH & "gkp110.exe " & xCommand & ASPIT_TYPE

			Set wshShell=Nothing
		end if
	end select

	xSql = " SELECT WK_買掛締対象.企業CD,WK_買掛締対象.仕入先CD,WK_買掛締対象.仕入先名称,WK_買掛締対象.締年月日"
	xSql = xSql & ",CASE WHEN RIGHT(WK_買掛締対象.締年月日,2)=99 THEN '末日' ELSE RIGHT(WK_買掛締対象.締年月日,2) END"
	xSql = xSql & ",CASE WHEN WS_買掛締め管理.処理ｽﾃｰﾀｽ=2 THEN 1 ELSE WK_買掛締対象.買掛締区分 END"
	xSql = xSql & ",過去買掛締,最小仕入日,最小支払日"
	xSql = xSql & ",CASE WHEN WS_買掛締め管理.処理ｽﾃｰﾀｽ>0 THEN WS_買掛締め管理.処理ﾒｯｾｰｼﾞ ELSE WK_買掛締対象.備考 END"
	xSql = xSql & ",企業名称"
	xSql = xSql & ",WK_買掛締対象.処理ﾌﾗｸﾞ,WS_買掛締め管理.処理ｽﾃｰﾀｽ,WK_買掛締対象.違算金額"
	xSql = xSql & " FROM WK_買掛締対象"
	xSql = xSql & " LEFT JOIN WS_買掛締め管理"
	xSql = xSql &   " ON WK_買掛締対象.企業CD=WS_買掛締め管理.企業CD"
	xSql = xSql &  " AND WK_買掛締対象.仕入先CD=WS_買掛締め管理.仕入先CD"
	xSql = xSql &  " AND WK_買掛締対象.締年月日=WS_買掛締め管理.締年月日"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrWkTime & "'"
	select case cfMkArraySearchData(xSql,apintTaisyoCnt,apstrTaisyoData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	afExecuteDone=true

end function
%>


<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim xMsg

	select case cint(pErr)
	case 1
		xMsg="検索データはありませんでした"
	case else
		xMsg="処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
	
'HTML作成
%>
<body onload="jfCommandRedrawOK(true);">
	
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong><%=xMsg%><strong></font>
	</td></tr>
</center>
	
</body>
</html>
<%
end sub
%>

