<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*	ファイル名	: meisai.asp
'*	機能概要	: 明細画面を表示
'*	備考		:
'*	更新履歴	: 2000/12/20 Ver 001 版数を001とする  by 中本
'*				: 2010/08/11 Rev 10.8.11 配送部門ログイン時のバグ修正　by 土井
'*				: Rev 12.6.28  返品伝票は発注数量、出荷数量、店舗仕入金額がマイナスになるように修正 by 吉村
'*              : Rev 22.1.14 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim aglngRcdNum					'レコードナンバー
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	
	Dim aglngKigyoCd				'引継企業コード
	Dim aglngTotalData				'検索データ総数
	Dim aglngHyoujikensu			'明細部に表示件数
	Dim aglngTenpoCd				'引継店舗コード
	Dim aglngTaishoFrom				'引継対象期間From
	Dim aglngTaishoTo				'引継対象期間To
	Dim aglngShiiresakiCd			'引継仕入先コード	
	Dim agintTenpoKbn				'引継店舗区分 
	Dim agintSaiFlg					'引継差異フラグ 

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%'<!--#INCLUDE FILE="../../common/putlog.asp"-->%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>
<%
	'メイン
	call Main
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'明細表示
	call asMeisaiHTML

End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*	関数名		: Sub asMeisaiHTML() 
'*	機能概要	: 明細表示のHTML文作成
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: 2000/01/18 Ver 001 版数を001とする  by 中本
'*				: Rev 12.6.28  返品伝票は発注数量、出荷数量、店舗仕入金額がマイナスになるように修正 by 吉村
'************************************************************************
	
	dim apWhere	'Where条件

	'初期検索時Session変数をセット
	if Request("KensakuHoukou") = "" then
		'引継企業コード
		aglngKigyoCd = Request("hidKigyoCd")
		'引継明細部表示件数				
		aglngHyoujikensu = Request("selHyoujiKensuList")
		'引継店舗区分
		agintTenpoKbn = Request("hidUserTenpoKubun")
		'引継店舗コード
		'Rev 10.8.11 by doi
		'if agintTenpoKbn = 0 then
		if agintTenpoKbn = 1 then		
			'aglngTenpoCd = Request("hidUserTenpoCd")
			aglngTenpoCd = Request("selTenpoList")
		else
			'aglngTenpoCd = Request("selTenpoList")
			aglngTenpoCd = Request("hidUserTenpoCd")
		end if

		'引継対象期間From					
		if (Request("TaishoFrom_Month") < 10) then
			aglngTaishoFrom = Request("TaishoFrom_Year") & "/" & "0" & Request("TaishoFrom_Month")
		else
			aglngTaishoFrom = Request("TaishoFrom_Year") & "/" & Request("TaishoFrom_Month")
		end if
		if (Request("TaishoFrom_Day") < 10) then
			aglngTaishoFrom = aglngTaishoFrom & "/" & "0" & Request("TaishoFrom_Day")
		else
			aglngTaishoFrom = aglngTaishoFrom & "/" & Request("TaishoFrom_Day")
		end if
		'引継対象期間To					
		if (Request("TaishoTo_Month") < 10) then
			aglngTaishoTo = Request("TaishoTo_Year") & "/" & "0" & Request("TaishoTo_Month")
		else
			aglngTaishoTo = Request("TaishoTo_Year") & "/" & Request("TaishoTo_Month")
		end if
		if (Request("TaishoTo_Day") < 10) then
			aglngTaishoTo = aglngTaishoTo & "/" & "0" & Request("TaishoTo_Day")
		else
			aglngTaishoTo = aglngTaishoTo & "/" & Request("TaishoTo_Day")
		end if
		'引継仕入先コード
		aglngShiiresakiCd = Request("selShiiresakiList")			
		'引継差異フラグ
		agintSaiFlg = Request("chkSaiFlg")
		
	else
		'引継企業コード
		aglngKigyoCd = Request("hidKigyoCd")
		'明細部表示件数
		aglngHyoujikensu = Request("hidHyoujikensu")	
		'引継店舗区分
		agintTenpoKbn = Request("hidUserTenpoKubun")
		'引継店舗コード
		aglngTenpoCd = Request("hidTenpoCd")		
		'引継対象期間From
		aglngTaishoFrom = Request("hidTaishoFrom")	
		'引継対象期間To
		aglngTaishoTo = Request("hidTaishoTo")	
		'引継仕入先コード
		aglngShiiresakiCd = Request("hidShiiresakiCd")	
		'引継差異フラグ
		agintSaiFlg = Request("hidSaiFlg")
	end if
	
	'Where文作成
	apWhere = " WHERE (((企業CD)=" & aglngKigyoCd & ") AND "
	if aglngTenpoCd <> "NOSELECT" then
		apWhere = apWhere & "((店舗CD)=" & aglngTenpoCd & ") AND " 
	end if	
	if aglngShiiresakiCd <> "NOSELECT" then
		apWhere = apWhere & "((仕入先CD)=" & aglngShiiresakiCd & ") AND " 
	end if	
	apWhere = apWhere & "((仕入日)>='" & aglngTaishoFrom & "' AND (仕入日)<='" & aglngTaishoTo & "'))"
	
	'差異のみ表示か？
	if agintSaiFlg = "1" then
		apWhere = apWhere & " and (出荷確定ﾌﾗｸﾞ = 1 and 出荷数量 <> (発注数量*発注入数))"
	end if
		
	'SQL文作成
	xStr ="SELECT"
	xStr = xStr & " 仕入先CD"
	xStr = xStr & ",仕入先略称"
	xStr = xStr & ",部門CD"
	xStr = xStr & ",部門名称"
	xStr = xStr & ",仕入日"
	xStr = xStr & ",企業食材CD"
	xStr = xStr & ",企業食材名称"
	xStr = xStr & ",規格"
	xStr = xStr & ",発注入数"
	xStr = xStr & ",(CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN 発注数量 * -1 ELSE 発注数量 END) AS 発注数量"
	xStr = xStr & ",発注単位"
	xStr = xStr & ",発注単位名称"
	xStr = xStr & ",CASE WHEN 出荷確定ﾌﾗｸﾞ = 1"
	xStr = xStr & " THEN (CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN 出荷数量 * -1 ELSE 出荷数量 END)"
	xStr = xStr & " WHEN 出荷確定ﾌﾗｸﾞ = 0"
	xStr = xStr & " THEN 0"
	xStr = xStr & " END AS 出荷数量"
	xStr = xStr & ",単価単位"
	xStr = xStr & ",単価単位名称"
	xStr = xStr & ",店舗仕入単価"
	xStr = xStr & ",(CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN 店舗仕入金額 * -1 ELSE 店舗仕入金額 END) AS 店舗仕入金額"
	xStr = xStr & ",出荷確定ﾌﾗｸﾞ"
	xStr = xStr & ",企業伝票番号"
	xStr = xStr & ",行番号"
	xStr = xStr & ",店舗CD"
	xStr = xStr & " FROM VS_入出荷予定伝票"
	xStr = xStr & " LEFT JOIN (SELECT 企業CD AS 入出荷予定企業CD,企業伝票番号 AS 入出荷予定企業伝票番号,伝票区分 FROM S_入出荷予定伝票HF) AS S_入出荷予定伝票HF"
	xStr = xStr & " ON S_入出荷予定伝票HF.入出荷予定企業CD = VS_入出荷予定伝票.企業CD"
	xStr = xStr & " AND S_入出荷予定伝票HF.入出荷予定企業伝票番号 = VS_入出荷予定伝票.企業伝票番号"
	xStr = xStr & " " & apWhere
	'UNION
	xStr = xStr & " UNION"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " 本部配送部門CD"
	xStr = xStr & ",店舗名称"
	xStr = xStr & ",部門CD"
	xStr = xStr & ",部門名称"
	xStr = xStr & ",納品日"
	xStr = xStr & ",企業食材CD"
	xStr = xStr & ",企業食材名称"
	xStr = xStr & ",規格"
	xStr = xStr & ",本部入数"
	xStr = xStr & ",発注数量"
	xStr = xStr & ",本部発注単位"
	xStr = xStr & ",発注単位名称"
	xStr = xStr & ",出荷数量"
	xStr = xStr & ",本部在庫単位"
	xStr = xStr & ",在庫単位名称"
	xStr = xStr & ",振替単価"
	xStr = xStr & ",発注金額"
	xStr = xStr & ",0"
	xStr = xStr & ",0"
	xStr = xStr & ",0"
	xStr = xStr & ",店舗CD "
	xStr = xStr & " FROM VS_本部発注 "
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
	xStr = xStr & " AND 納品日 BETWEEN '" & aglngTaishoFrom & "' AND '" & aglngTaishoTo & "' "
	if aglngShiiresakiCd <> "NOSELECT" then
		xStr = xStr & " AND 本部配送部門CD = " & aglngShiiresakiCd
	end if
	if agintSaiFlg = "1" then
		xStr = xStr & " and (出荷確定ﾌﾗｸﾞ = 1 and 出荷数量 <> (発注数量*本部入数))"
	end if
	
	xStr = xStr & " ORDER BY 店舗CD,仕入日,仕入先CD,部門CD,企業伝票番号,行番号,企業食材CD"
	'If (Request.ServerVariables("SERVER_NAME") = "cos100") Then
	'	Call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):【SQL】" & xStr, "Debug", SESSION("PROCID"))
	'End If
	
	'検索開始レコード位置設定
	aglngRcdNum = clng(Request("RcdNumber"))
	
	'検索データの取得
	agblnResultFlg = cfMkSearchTbl(xStr,Request("KensakuHoukou"),aglngHyoujikensu,aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		aglngTotalData = 0
		call asNullHTML
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML
		exit sub
	case else
	'HTML文作成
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
'*  更新履歴　: 2000/01/19 Ver 001 版数を001とする  by 中本
'************************************************************************
	'HTML作成
	%>
	<BODY>

	<form method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
	<% 
	'ページ判定処理
	select case agblnResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		%>
		<TABLE WIDTH=420px ALIGN=Center BORDER=0 CELLSPACING=0 CELLPADDING=1>
			<TD width=25% align=right NOWRAP></TD>
			<TD width=50% align=center>
				<table width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0" 
						bordercolor=<% = PURCHASE_TABLE_BORDERCOLOR %> 
						bordercolordark=<% = PURCHASE_TABLE_BORDERCOLORDARK %> 
						bordercolorlight=<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>>
					<TR ALIGN="center" height="20px">
						<TD NOWRAP bgcolor=<% = PURCHASE_TABLE_TITLE %> COLSPAN="13">
							<FONT color=white>件数：</FONT>
							<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
							<FONT color=white>
							件（<% = aglngRcdNum/aglngHyoujikensu+1%> / <% = (aglngTotalData+aglngHyoujikensu-1)\aglngHyoujikensu %>ページ）
							</FONT>
						</TD>
					</TR>
				</table>			
			</TD>
			<TD width=25% align=left NOWRAP></TD>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<TABLE WIDTH=420px ALIGN=Center BORDER=0 CELLSPACING=0 CELLPADDING=1>
			<TD width=25% align=right NOWRAP>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 onclick=frmBeforedata.submit();>
			</TD>
			<TD width=50% align=center>
				<table width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0" 
						bordercolor=<% = PURCHASE_TABLE_BORDERCOLOR %> 
						bordercolordark=<% = PURCHASE_TABLE_BORDERCOLORDARK %> 
						bordercolorlight=<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>>
					<TR ALIGN="center" height="20px">
						<TD NOWRAP bgcolor=<% = PURCHASE_TABLE_TITLE %> COLSPAN="13">
							<FONT color=white>件数：</FONT>
							<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
							<FONT color=white>
							件（<% = aglngRcdNum/aglngHyoujikensu+1%> / <% = (aglngTotalData+aglngHyoujikensu-1)\aglngHyoujikensu %>ページ）
							</FONT>
						</TD>
					</TR>
				</table>			
			</TD>
			<TD width=25% align=left NOWRAP></TD>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<FORM action="meisai.asp" method="post" name="frmBeforedata" target="fraMeisai">
		<INPUT type="hidden" name="KensakuHoukou" value=2>
		<INPUT type="hidden" name="RcdNumber" value=<% = aglngRcdNum %>>

		<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>
		<INPUT type="hidden" name="hidHyoujikensu" value=<% = aglngHyoujikensu %>>
		<INPUT type="hidden" name="hidTenpoCd" value=<% = aglngTenpoCd %>>
		<INPUT type="hidden" name="hidTaishoFrom" value=<% = aglngTaishoFrom %>>
		<INPUT type="hidden" name="hidTaishoTo" value=<% = aglngTaishoTo %>>
		<INPUT type="hidden" name="hidShiiresakiCd" value=<% = aglngShiiresakiCd %>>
		<INPUT type="hidden" name="hidSaiFlg" value=<% = agintSaiFlg %>>

		</FORM>
		</BODY>
		</HTML>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<TABLE WIDTH=420px ALIGN=Center BORDER=0 CELLSPACING=0 CELLPADDING=1>
			<TD width=25% align=right NOWRAP>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 onclick=frmBeforedata.submit();>
			</TD>
			<TD width=50% align=center>
				<table width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0" 
						bordercolor=<% = PURCHASE_TABLE_BORDERCOLOR %> 
						bordercolordark=<% = PURCHASE_TABLE_BORDERCOLORDARK %> 
						bordercolorlight=<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>>
					<TR ALIGN="center" height="20px">
						<TD NOWRAP bgcolor=<% = PURCHASE_TABLE_TITLE %> COLSPAN="13">
							<FONT color=white>件数：</FONT>
							<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
							<FONT color=white>
							件（<% = aglngRcdNum/aglngHyoujikensu+1%> / <% = (aglngTotalData+aglngHyoujikensu-1)\aglngHyoujikensu %>ページ）
							</FONT>
						</TD>
					</TR>
				</table>			
			</TD>
			<TD width=25% align=left NOWRAP>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 onclick=frmNextdata.submit();>
			</TD>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<FORM action="meisai.asp" method="post" name="frmBeforedata" target="fraMeisai">
		<INPUT type="hidden" name="KensakuHoukou" value=2>
		<INPUT type="hidden" name="RcdNumber" value=<% = aglngRcdNum %>>

		<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>
		<INPUT type="hidden" name="hidHyoujikensu" value=<% = aglngHyoujikensu %>>
		<INPUT type="hidden" name="hidTenpoCd" value=<% = aglngTenpoCd %>>
		<INPUT type="hidden" name="hidTaishoFrom" value=<% = aglngTaishoFrom %>>
		<INPUT type="hidden" name="hidTaishoTo" value=<% = aglngTaishoTo %>>
		<INPUT type="hidden" name="hidShiiresakiCd" value=<% = aglngShiiresakiCd %>>
		<INPUT type="hidden" name="hidSaiFlg" value=<% = agintSaiFlg %>>
		</FORM>

		<!--次ボタン用フォーム-->
		<FORM action="meisai.asp" method="post" name="frmNextdata" target="fraMeisai">
		<INPUT type="hidden" name="KensakuHoukou" value=1>
		<INPUT type="hidden" name="RcdNumber" value=<% = aglngRcdNum %>>

		<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>
		<INPUT type="hidden" name="hidHyoujikensu" value=<% = aglngHyoujikensu %>>
		<INPUT type="hidden" name="hidTenpoCd" value=<% = aglngTenpoCd %>>
		<INPUT type="hidden" name="hidTaishoFrom" value=<% = aglngTaishoFrom %>>
		<INPUT type="hidden" name="hidTaishoTo" value=<% = aglngTaishoTo %>>
		<INPUT type="hidden" name="hidShiiresakiCd" value=<% = aglngShiiresakiCd %>>
		<INPUT type="hidden" name="hidSaiFlg" value=<% = agintSaiFlg %>>
		</FORM>
		</BODY>
		</HTML>
		<%
	case BUTTON_NEXT
	'最初のページのときの処理
		%>
		<TABLE WIDTH=420px ALIGN=Center BORDER=0 CELLSPACING=0 CELLPADDING=1>
			<TD width=25% align=right NOWRAP></TD>
			<TD width=50% align=center>
				<table width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0" 
						bordercolor=<% = PURCHASE_TABLE_BORDERCOLOR %> 
						bordercolordark=<% = PURCHASE_TABLE_BORDERCOLORDARK %> 
						bordercolorlight=<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>>
					<TR ALIGN="center" height="20px">
						<TD NOWRAP bgcolor=<% = PURCHASE_TABLE_TITLE %> COLSPAN="13">
							<FONT color=white>件数：</FONT>
							<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
							<FONT color=white>
							件（<% = aglngRcdNum/aglngHyoujikensu+1%> / <% = (aglngTotalData+aglngHyoujikensu-1)\aglngHyoujikensu %>ページ）
							</FONT>
						</TD>
					</TR>
				</table>			
			</TD>
			<TD width=25% align=left NOWRAP>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 onclick=frmNextdata.submit();>
			</TD>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--次ボタン用フォーム-->
		<FORM action="meisai.asp" method="post" name="frmNextdata" target="fraMeisai">
		<INPUT type="hidden" name="KensakuHoukou" value=1>
		<INPUT type="hidden" name="RcdNumber" value=<% = aglngRcdNum %>>

		<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>
		<INPUT type="hidden" name="hidHyoujikensu" value=<% = aglngHyoujikensu %>>
		<INPUT type="hidden" name="hidTenpoCd" value=<% = aglngTenpoCd %>>
		<INPUT type="hidden" name="hidTaishoFrom" value=<% = aglngTaishoFrom %>>
		<INPUT type="hidden" name="hidTaishoTo" value=<% = aglngTaishoTo %>>
		<INPUT type="hidden" name="hidShiiresakiCd" value=<% = aglngShiiresakiCd %>>
		<INPUT type="hidden" name="hidSaiFlg" value=<% = agintSaiFlg %>>
		</FORM>
		</BODY>
		</HTML>
		<%
	end select
end sub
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
'*  更新履歴　: 2000/01/19 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngIdx	'ループカウンタ
	DIm apstrColor
	
%>
 <body onload="parent.fraCommand.asEnableButtons();">
	<table WIDTH="1300px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = PURCHASE_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = PURCHASE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>>
		<tr height="15px">
			<td noWrap width="45px" bgcolor=<% = PURCHASE_TABLE_TITLE %> ALIGN="center"><font color="white">仕入日</font></td>
			<td noWrap width="333px" bgcolor=<% = PURCHASE_TABLE_TITLE %> ALIGN="center"><font color="white">食材名</font></td>
			<td noWrap width="142px" bgcolor=<% = PURCHASE_TABLE_TITLE %> ALIGN="center"><font color="white">規格</font></td>
			<td noWrap width="70px" bgcolor=<% = PURCHASE_TABLE_TITLE %> ALIGN="center"><font color="white">発注量</font></td>
			<td noWrap width="60px" bgcolor=<% = PURCHASE_TABLE_TITLE %> ALIGN="center"><font color="white">発注単位</font></td>
			<td noWrap width="85px" bgcolor=<% = PURCHASE_TABLE_TITLE %> ALIGN="center"><font color="white">出荷数量</font></td>
			<td noWrap width="60px" bgcolor=<% = PURCHASE_TABLE_TITLE %> ALIGN="center"><font color="white">出荷単位</font></td>
			<td noWrap width="60px" bgcolor=<% = PURCHASE_TABLE_TITLE %> ALIGN="center"><font color="white">入数</font></td>
			<td noWrap width="70px" bgcolor=<% = PURCHASE_TABLE_TITLE %> ALIGN="center"><font color="white">単価</font></td>
			<td noWrap width="75px" bgcolor=<% = PURCHASE_TABLE_TITLE %> ALIGN="center"><font color="white">金額</font></td>
			<td noWrap width="200px" bgcolor=<% = PURCHASE_TABLE_TITLE %> ALIGN="center"><font color="white">仕入先名</font></td>
			<td noWrap width="100px" bgcolor=<% = PURCHASE_TABLE_TITLE %> ALIGN="center"><font color="white">部門名</font></td>
			<td noWrap width="100px" bgcolor=<% = PURCHASE_TABLE_TITLE %> ALIGN="center"><font color="white">食材コード</font></td>
		</tr>
<%		for aplngIdx = 0 to ubound(agstrTblData,2)
			if agstrTblData(17,aplngIdx)="1" then	'出荷確定済みか？
				apstrColor=PURCHASE_TABLE_SYUKKA
			else
				apstrColor=PURCHASE_TABLE_FIELD
			end if	
%>
			<tr height="15px" >
				<td noWrap width="45px" bgcolor=<% = apstrColor %> ALIGN="center"><%= right(agstrTblData(4,aplngIdx),5) %></td>
				<td noWrap width="333px" bgcolor=<% = apstrColor %> ALIGN="left"><%= cfSetSpace(agstrTblData(6,aplngIdx)) %></td>
				<td noWrap width="142px" bgcolor=<% = apstrColor %> ALIGN="left"><%= cfSetSpace(agstrTblData(7,aplngIdx)) %></td>
				<td noWrap width="70px" bgcolor=<% = apstrColor %> ALIGN="right"><%= FormatNumber(agstrTblData(9,aplngIdx),1,-1,0,-1)%></td>
				<td noWrap width="60px" bgcolor=<% = apstrColor %> ALIGN="center"><%= cfSetSpace(agstrTblData(11,aplngIdx)) %></td>
				<td noWrap width="85px" bgcolor=<% = apstrColor %> ALIGN="right"><%= FormatNumber(agstrTblData(12,aplngIdx),3,-1,0,-1) %></td>
				<td noWrap width="60px" bgcolor=<% = apstrColor %> ALIGN="center"><%= cfSetSpace(agstrTblData(14,aplngIdx)) %></td>
				<td noWrap width="60px" bgcolor=<% = apstrColor %> ALIGN="right"><%= cfSetSpace(agstrTblData(8,aplngIdx)) %></td>
				<td noWrap width="75px" bgcolor=<% = apstrColor %> ALIGN="right"><%= FormatNumber(agstrTblData(15,aplngIdx),2,-1,0,-1) %></td>
				<td noWrap width="70px" bgcolor=<% = apstrColor %> ALIGN="right"><%= FormatNumber(agstrTblData(16,aplngIdx),0,-1,0,-1) %></td>
				<td noWrap width="200px" bgcolor=<% = apstrColor %> ALIGN="left"><%= cfSetSpace(agstrTblData(1,aplngIdx)) %></td>
				<td noWrap width="100px" bgcolor=<% = apstrColor %> ALIGN="left"><%= cfSetSpace(agstrTblData(3,aplngIdx)) %></td>
				<td noWrap width="100px" bgcolor=<% = apstrColor %> ALIGN="left"><%= cfSetSpace(agstrTblData(5,aplngIdx)) %></td>
			</tr>
<%		next%>
	</table>
  </body>

	</FORM>
<%
end sub
%>

<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
	%>
	<body onload="parent.fraCommand.asEnableButtons();">
	
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong>検索データはありませんでした<strong></font>
	</td></tr>
	</table>
	</center>
	
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
%>
	<body onload="parent.fraCommand.asEnableButtons();">

	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください<strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
<%
end sub
%>