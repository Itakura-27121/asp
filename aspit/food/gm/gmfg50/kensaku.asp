<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｸｰﾎﾟﾝﾏｽﾀ検索画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2009/07/01 Rev 001 新規作成  by 北原
'*                : Rev 17.1.26 ページ遷移時、店舗条件がなくなってしまう不具合修正 by tamura
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>
<%
	Dim aglngFrom			   '検索範囲From
	Dim aglngTo				   '検索範囲To
	Dim agstrTblData()		   '検索結果ﾃﾞｰﾀ
	Dim aglngRcdNum			   'ﾚｺｰﾄﾞﾅﾝﾊﾞｰ
	Dim aglngTotalData		   '検索ﾃﾞｰﾀ総数
	Dim agstrResultFlg         '検索結果ﾌﾗｸﾞ
	Dim aglngCnt			   'ｶｳﾝﾀ
	Dim agstrKensakuNm		   '検索条件名称
	Dim agintHyoujiKensu	   '表示件数
	Dim agstrSysDate		   'ｼｽﾃﾑ日付
	Dim agintYear			   'ｼｽﾃﾑ日付(年)
	Dim agintMonth			   'ｼｽﾃﾑ日付(月)
	Dim agintDate			   'ｼｽﾃﾑ日付(日)
	Dim xIdx
	Dim agstrKensakuFromDate   '日付指定開始日
	Dim agstrKensakuToDate	   '日付指定終了日
	Dim agintSetteiTaisyo	   '設定対象(0:業態,1:店舗,2:全店,3:ﾁﾗｼ毎)
	Dim agintOldCd
	Dim aglngTotalTenpoData	   '店舗ﾃﾞｰﾀﾚｺｰﾄﾞ数
	Dim agstrGetTenpoData()	   '店舗ﾃﾞｰﾀ（配列）
	Dim aglngTenpoCd           '店舗CD
	Dim aglngKigyoCd		   'ﾛｸﾞｲﾝ企業CD
	Dim agstrKitenbi           '基点日

	Call csSetCookie				
	
	'ﾒｲﾝ
	Call asMain

Sub asMain()
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
		
	'ｼｽﾃﾑ日付取得
	agstrSysDate=cfSetDatetime
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not(cfConnectDatabase) Then 
		Call asDisplayMsg(99)
		Exit Sub
	End If
	
	agintYear           = Cint(datepart("yyyy",agstrSysDate))
	agintMonth          = Cint(datepart("m",agstrSysDate))
	agintDate           = Cint(datepart("d",agstrSysDate))
	
	agintSetteiTaisyo   = Request("hidSetteiTaisyo")
	agintOldCd          = Request("hidOldCd")
	agstrKensakuFromDate= Request("hidHidukeFrom")
	agstrKensakuToDate  = Request("hidHidukeTo")
	aglngKigyoCd        = Session("WK_ComCD")
	
	'表示件数
	agintHyoujiKensu = Request.Cookies("DefaultKensu")
	If agintHyoujiKensu = "" Then
		agintHyoujiKensu = 10
	End If
	
	'javascript書出
	Call asJavascript()
	
	'ｾﾚｸﾄﾎﾞｯｸｽ用ﾃﾞｰﾀ取得
	If afGetTenpoData() = False Then
		Call asDisplayMsg(99)
		Exit Sub
	End If
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		Call asKensakuHTML
		Exit Sub
	Else
	    Call asListHTML
	    Exit Sub
	End If
	
	'ﾃﾞｰﾀｰﾍﾞｰｽ接続解除
	Call cfCloseDatabase

end sub
%>

<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData()
'*  版数　　　: 001
'*  機能概要　: 店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************

	afGetTenpoData = false
	
	'基点日
	agstrKitenbi = format(cfSetdatetime(),"yyyy/mm/dd")	

	xStr = "		SELECT "
	xStr = xStr & "		M_店舗.店舗CD, M_店舗.店舗名称 "
	xStr = xStr & " FROM "
	xStr = xStr & "		M_店舗 "
	xStr = xStr & " LEFT JOIN M_企業 ON "
	xStr = xStr & "		M_企業.企業CD=M_店舗.企業CD "
	xStr = xStr & " LEFT JOIN M_店舗詳細 ON "
	xStr = xStr & "		M_店舗.企業CD = M_店舗詳細.企業CD AND "
	xStr = xStr & "		M_店舗.店舗CD = M_店舗詳細.店舗CD "
	xStr = xStr & " LEFT JOIN M_企業修正 ON "
	xStr = xStr & "		M_店舗.企業CD = M_企業修正.企業CD "
	xStr = xStr & " WHERE "
	xStr = xStr & "		M_店舗.企業CD=" & Session("WK_ComCD") & " AND 店舗区分 = 0 AND "
	xStr = xStr & "		(CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & "		 THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & "		 ELSE '9999/99/99' END)>='" & agstrKitenbi & "' "

	xStr = xStr & " UNION "
	xStr = xStr & "		SELECT 0, '選択無し' "
	
	xStr = xStr & " ORDER BY M_店舗.店舗CD"
	Select case cfMkArraySearchData(xStr, aglngTotalTenpoData, agstrGetTenpoData, False)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		Call asDisplayMsg(0)
		Exit Function
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afGetTenpoData(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
		Call asDisplayMsg(999)
		Exit Function	
	End Select

	afGetTenpoData = True

End Function
%>

<%
Sub asKensakuHTML
'************************************************************************
'*  関数名      : Sub asKensakuHTML()
'*  版数        : 001
'*  機能概要    : 検索画面HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************

%>
<BODY onload="document.frmSearch.txtFrom.focus();" onunload="afjWinClose();">
<CENTER>
	<FORM action="kensaku.asp" method="post" name="frmSearch" target="fraList">
		<TABLE WIDTH="340px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<TR bgcolor="<% = MASTER_TABLE_TITLE %>">
			<TD height="26px" ALIGN="center"><FONT color="white">クーポン検索</FONT></TD></TR>
		</TABLE>
		<TABLE WIDTH="340px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		
		<!--【ｾﾚｸﾄ】表示件数-->
		<TR>
			<TD NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">表示件数</FONT></td>
			<TD NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
			 <% For xIdx=5 To 25 Step 5 %>
					<OPTION value="<%=xIdx%>" <% If xIdx=cint(agintHyoujiKensu) Then Response.Write("selected") End If%>><%=xIdx%></OPTION>
			 <% Next%>
				</SELECT>件</TD></TR>
		
		<!--【ﾃｷｽﾄ】ｺｰﾄﾞ-->
		<TR>
			<TD NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">コード</FONT></td>
			<TD NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right">
				～
				<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right"></TD></TR>
		
		<!--【ﾃｷｽﾄ】名称-->
		<TR>
			<TD NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">名称</font></td>
			<TD NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 200px"maxlength="50">＊</TD></TR>
		
		<!--【ｾﾚｸﾄ】日付指定-->
		<TR>
			<TD NOWRAP height="44px" WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">日付</FONT></TD>
			<TD NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" size="2">
				<INPUT type="text" name="txtYear_S" value="<%=agintYear%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">
				年&nbsp;
				<SELECT name="selMonth_S" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% For xIdx = 1 To 12	%>
						<option value="<%=xIdx%>" <%If (xIdx = agintMonth) Then Response.Write("selected") End If%> ><%=xIdx%></OPTION>	
					<% Next %>
				</SELECT>&nbsp;月&nbsp;
				<SELECT name="selDate_S" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% For xIdx = 1 To 31	%>
						<option value="<%=xIdx%>" <%If (xIdx = agintDate) Then Response.Write("selected") End If%> ><%=xIdx%></OPTION>		
					<% next %>
				</SELECT>&nbsp;日 ～
			<BR>
				<input type="text" name="txtYear_E" value="" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">
				年&nbsp;
				<SELECT name="selMonth_E" style="HEIGHT: 22px; WIDTH: 40px">
					<option value="" selected></option>
					<% For xIdx = 1 To 12 %>
						<OPTION value="<%=xIdx%>"><%=xIdx%></OPTION>		
					<% Next %>
				</SELECT>&nbsp;月&nbsp;
				<SELECT name="selDate_E" style="HEIGHT: 22px; WIDTH: 40px">
					<option value="" selected></option>
					<% For xIdx = 1 To 31 %>
						<OPTION value="<%=xIdx%>"><%=xIdx%></OPTION>	
					<% Next %>
				</SELECT>&nbsp;日		
			</TD>
		</TR>
		
		<!--【ﾗｼﾞｵ】設定対象-->
		<TR>
			<TD NOWRAP height="22px" WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">設定対象</FONT>
			</TD>
			<TD bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="radio" name="rdoSetteiTaisyo" value="0" onclick="hidSetteiTaisyo.value=this.value" checked>業態&nbsp;
				<INPUT type="radio" name="rdoSetteiTaisyo" value="1" onclick="hidSetteiTaisyo.value=this.value">店舗&nbsp;
				<INPUT type="radio" name="rdoSetteiTaisyo" value="2" onclick="hidSetteiTaisyo.value=this.value">全店&nbsp;
				<INPUT type="radio" name="rdoSetteiTaisyo" value="3" onclick="hidSetteiTaisyo.value=this.value">全クーポン
				<INPUT type="hidden" name="hidSetteiTaisyo" value="0">
			</TD>
		</TR>
		
		<!--【ﾏﾙﾁ】店舗選択-->
		<TR>
		    <TD NOWRAP height="22px" WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">店舗選択</FONT>
		    </TD>
			<TD bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<SELECT name=selTenpo style="WIDTH: 170px;" size=10 multiple>
					<% For xIdx=0 To aglngTotalTenpoData-1 %>
						<option value=<%=agstrGetTenpoData(0,xIdx)%>><%=agstrGetTenpoData(1,xIdx)%>
					<% Next %>
				</SELECT>
				<INPUT align="center" type="button" width="120px" name="btnTenpo" value="店舗検索" onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=agstrKitenbi%>',0,0,'','undefined',4);">
			</TD>
		</TR>
		
		</TABLE>
		<P>
			<INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick="afjWinClose();if (afChkSearch()){asSetCookie();frmSearch.submit();}" id="button1" name="button1">
			<INPUT type="reset"  value="クリア" style="HEIGHT: 25px; WIDTH: 70px" onclick="afjWinClose();" id="reset1" name="reset1">
			<INPUT type="hidden" name="hidKensakuHoukou" value="0">
			<INPUT type="hidden" name="hidRcdNumber" value="0">
	</FORM></CENTER>
</BODY>
</HTML>
<%		
End Sub
%>

<%
Sub asListHTML
'************************************************************************
'*  関数名      : Sub asListHTML()
'*  版数        : 001
'*  機能概要    : 検索画面HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
	
	'ｺｰﾄﾞFrom
	If Request("txtFrom")="" Then
		aglngFrom = 0
	Else
		aglngFrom = Request("txtFrom")
	End if
	'ｺｰﾄﾞTo
	If Request("txtTo")="" Then
		aglngTo = 99999999
	Else
		aglngTo = Request("txtTo")
	End if
	'名称
	If Request("txtKana")="" Then
		agstrKensakuNm = ""
	Else
		agstrKensakuNm = Request("txtKana")
	End If
	'日付From
	If agstrKensakuFromDate = "" Then
		If Request("txtYear_S")<>"" Then
			agstrKensakuFromDate = Request("txtYear_S") & "/" & right("00" + Request("selMonth_S"),2) & "/" & right("00" + Request("selDate_S"),2)
		Else
			agstrKensakuFromDate = "0000/00/00"
		End If
	End If
	'日付To
	If agstrKensakuToDate = "" Then
		If Request("txtYear_E")<>"" Then
			agstrKensakuToDate = Request("txtYear_E") & "/" & right("00" + Request("selMonth_E"),2) & "/" & right("00" + Request("selDate_E"),2)
		Else
			agstrKensakuToDate = "9999/99/99"
		End If
	End If
	'店舗CD
	If Request("selTenpo")="0" Then
		aglngTenpoCd = ""
	Else
		aglngTenpoCd = Request("selTenpo")
	End If
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'SQL文
	Select Case agintSetteiTaisyo
		
		Case "0" '業態
			xStr = "		SELECT DISTINCT"
			xStr = xStr & "		ｸｰﾎﾟﾝ番号,ｸｰﾎﾟﾝ名称,M_ｸｰﾎﾟﾝ.業態CD,業態名称 "
			xStr = xStr & " FROM M_ｸｰﾎﾟﾝ "
			xStr = xStr & " LEFT JOIN M_業態 ON "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.企業CD=M_業態.企業CD AND "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.業態CD=M_業態.業態CD "
			xStr = xStr & " LEFT JOIN M_販促ﾁﾗｼ ON "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.企業CD=M_販促ﾁﾗｼ.企業CD AND "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.ﾁﾗｼ識別番号=M_販促ﾁﾗｼ.ﾁﾗｼ識別番号 "
			xStr = xStr & " WHERE " 
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.企業CD = " & aglngKigyoCd & " AND "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.業態CD<>0 and M_ｸｰﾎﾟﾝ.店舗CD=0 AND "
			xStr = xStr & "     ｸｰﾎﾟﾝ番号 >= " & aglngFrom & " AND ｸｰﾎﾟﾝ番号 <= " & aglngTo
			If agstrKensakuNm <> "" Then
				xStr = xStr & " AND ｸｰﾎﾟﾝ名称 LIKE '%" & agstrKensakuNm & "%'"
			End If
			xStr = xStr & "		AND ((CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ開始 ELSE 販促開始 END BETWEEN '" & agstrKensakuFromDate & "' AND  '" & agstrKensakuToDate & "'"
			xStr = xStr & "		OR    CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ終了 ELSE 販促終了 END BETWEEN '" & agstrKensakuFromDate & "' AND  '" & agstrKensakuToDate & "')"
			xStr = xStr & "		OR   (CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ開始 ELSE 販促開始 END <= '" & agstrKensakuFromDate & "'"
			If Request("txtYear_E")<>"" Then
				xStr = xStr & "		AND CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ終了 ELSE 販促終了 END >= '" & agstrKensakuToDate & "'"
			Else
				xStr = xStr & "		AND CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ終了 ELSE 販促終了 END >= '" & agstrKensakuFromDate & "'"
			End If
			xStr = xStr & "))"
			If aglngTenpoCd <> "" Then
				xStr = xStr & " AND M_ｸｰﾎﾟﾝ.業態CD IN ( "
				xStr = xStr & "	SELECT 業態CD FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD IN (" & aglngTenpoCd & ")) "
			End If
			xStr = xStr & " ORDER BY M_ｸｰﾎﾟﾝ.業態CD,ｸｰﾎﾟﾝ番号 "
		
		Case "1"  '店舗
			xStr = "		SELECT DISTINCT"
			xStr = xStr & "		ｸｰﾎﾟﾝ番号,ｸｰﾎﾟﾝ名称,M_ｸｰﾎﾟﾝ.店舗CD,店舗名称 "
			xStr = xStr & " FROM M_ｸｰﾎﾟﾝ "
			xStr = xStr & " LEFT JOIN M_店舗 ON "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.企業CD=M_店舗.企業CD AND "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.店舗CD=M_店舗.店舗CD "
			xStr = xStr & " LEFT JOIN M_販促ﾁﾗｼ ON "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.企業CD=M_販促ﾁﾗｼ.企業CD AND "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.ﾁﾗｼ識別番号=M_販促ﾁﾗｼ.ﾁﾗｼ識別番号 "
			xStr = xStr & " WHERE " 
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.企業CD = " & aglngKigyoCd & " AND "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.業態CD=0 AND M_ｸｰﾎﾟﾝ.店舗CD<>0 AND "
			xStr = xStr & "     ｸｰﾎﾟﾝ番号 >= " & aglngFrom & " AND ｸｰﾎﾟﾝ番号 <= " & aglngTo
			If agstrKensakuNm <> "" Then
				xStr = xStr & " AND ｸｰﾎﾟﾝ名称 LIKE '%" & agstrKensakuNm & "%'"
			End If
			xStr = xStr & "		AND ((CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ開始 ELSE 販促開始 END BETWEEN '" & agstrKensakuFromDate & "' AND  '" & agstrKensakuToDate & "'"
			xStr = xStr & "		OR    CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ終了 ELSE 販促終了 END BETWEEN '" & agstrKensakuFromDate & "' AND  '" & agstrKensakuToDate & "')"
			xStr = xStr & "		OR   (CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ開始 ELSE 販促開始 END <= '" & agstrKensakuFromDate & "'"
			If Request("txtYear_E")<>"" Then
				xStr = xStr & "		AND CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ終了 ELSE 販促終了 END >= '" & agstrKensakuToDate & "'"
			Else
				xStr = xStr & "		AND CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ終了 ELSE 販促終了 END >= '" & agstrKensakuFromDate & "'"
			End If
			xStr = xStr & "))"
			If aglngTenpoCd <> "" Then
				xStr = xStr & " AND M_ｸｰﾎﾟﾝ.店舗CD IN (" & aglngTenpoCd & ") "
			End If
			xStr = xStr & " ORDER BY M_ｸｰﾎﾟﾝ.店舗CD,ｸｰﾎﾟﾝ番号 "
		
		Case "2"  '全店
			xStr = "		SELECT "
			xStr = xStr & "		ｸｰﾎﾟﾝ番号,ｸｰﾎﾟﾝ名称 "
			xStr = xStr & " FROM M_ｸｰﾎﾟﾝ "
			xStr = xStr & " LEFT JOIN M_販促ﾁﾗｼ ON "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.企業CD=M_販促ﾁﾗｼ.企業CD AND "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.業態CD=M_販促ﾁﾗｼ.業態CD AND "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.店舗CD=M_販促ﾁﾗｼ.店舗CD AND "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.ﾁﾗｼ識別番号=M_販促ﾁﾗｼ.ﾁﾗｼ識別番号 "
			xStr = xStr & " WHERE " 
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.企業CD = " & aglngKigyoCd & " AND "
			xStr = xStr & "     M_ｸｰﾎﾟﾝ.業態CD=0 AND M_ｸｰﾎﾟﾝ.店舗CD=0  AND "
			xStr = xStr & "     ｸｰﾎﾟﾝ番号 >= " & aglngFrom & " AND ｸｰﾎﾟﾝ番号 <= " & aglngTo
			If agstrKensakuNm <> "" Then
				xStr = xStr & " AND ｸｰﾎﾟﾝ名称 LIKE '%" & agstrKensakuNm & "%'"
			End If
			xStr = xStr & "		AND ((CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ開始 ELSE 販促開始 END BETWEEN '" & agstrKensakuFromDate & "' AND  '" & agstrKensakuToDate & "'"
			xStr = xStr & "		OR    CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ終了 ELSE 販促終了 END BETWEEN '" & agstrKensakuFromDate & "' AND  '" & agstrKensakuToDate & "')"
			xStr = xStr & "		OR   (CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ開始 ELSE 販促開始 END <= '" & agstrKensakuFromDate & "'"
			If Request("txtYear_E")<>"" Then
				xStr = xStr & "		AND CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ終了 ELSE 販促終了 END >= '" & agstrKensakuToDate & "'"
			Else
				xStr = xStr & "		AND CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ終了 ELSE 販促終了 END >= '" & agstrKensakuFromDate & "'"
			End If
			xStr = xStr & "))"
			xStr = xStr & " ORDER BY ｸｰﾎﾟﾝ番号 "
		
		Case "3" '全ｸｰﾎﾟﾝ
			xStr = "		SELECT DISTINCT"
			xStr = xStr & "		ｸｰﾎﾟﾝ番号,ｸｰﾎﾟﾝ名称,ISNULL(業態名称,''),ISNULL(店舗名称,''),M_ｸｰﾎﾟﾝ.店舗CD,M_ｸｰﾎﾟﾝ.業態CD "
			xStr = xStr & " FROM M_ｸｰﾎﾟﾝ "
			xStr = xStr & " LEFT JOIN M_業態 ON "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.企業CD=M_業態.企業CD AND "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.業態CD=M_業態.業態CD "
			xStr = xStr & " LEFT JOIN M_店舗 ON "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.企業CD=M_店舗.企業CD AND "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.店舗CD=M_店舗.店舗CD "			
			xStr = xStr & " LEFT JOIN M_販促ﾁﾗｼ ON "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.企業CD=M_販促ﾁﾗｼ.企業CD AND "
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.ﾁﾗｼ識別番号=M_販促ﾁﾗｼ.ﾁﾗｼ識別番号 "
			xStr = xStr & " WHERE " 
			xStr = xStr & "		M_ｸｰﾎﾟﾝ.企業CD = " & aglngKigyoCd & " AND "
			xStr = xStr & "     ｸｰﾎﾟﾝ番号 >= " & aglngFrom & " AND ｸｰﾎﾟﾝ番号 <= " & aglngTo
			If agstrKensakuNm <> "" Then
				xStr = xStr & " AND ｸｰﾎﾟﾝ名称 LIKE '%" & agstrKensakuNm & "%'"
			End If
			xStr = xStr & "		AND ((CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ開始 ELSE 販促開始 END BETWEEN '" & agstrKensakuFromDate & "' AND  '" & agstrKensakuToDate & "'"
			xStr = xStr & "		OR    CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ終了 ELSE 販促終了 END BETWEEN '" & agstrKensakuFromDate & "' AND  '" & agstrKensakuToDate & "')"
			xStr = xStr & "		OR   (CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ開始 ELSE 販促開始 END <= '" & agstrKensakuFromDate & "'"
			If Request("txtYear_E")<>"" Then
				xStr = xStr & "		AND CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ終了 ELSE 販促終了 END >= '" & agstrKensakuToDate & "'"
			Else
				xStr = xStr & "		AND CASE M_ｸｰﾎﾟﾝ.ﾁﾗｼ連携区分 WHEN 0 THEN ｸｰﾎﾟﾝ終了 ELSE 販促終了 END >= '" & agstrKensakuFromDate & "'"
			End If
			xStr = xStr & "))"
			xStr = xStr & " ORDER BY M_ｸｰﾎﾟﾝ.店舗CD,M_ｸｰﾎﾟﾝ.業態CD,ｸｰﾎﾟﾝ番号 "	
			
	End Select

	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,False)
	Select Case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		Call asDisplayMsgReturn(0)
	Case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		Call asDisplayMsgReturn(1)
	Case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(err.number, "asListHTML(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
		Call asDisplayMsg(999)
	Case else
	'HTML文作成
		Call asEdithtml
	End Select

End Sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名	     : Sub asEdithtml() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成
'*  引数		 : 無し
'*  戻り値		 : 無し
'*  備考		 :
'*  更新履歴　   : 2009/07/01 Rev 001 新規作成  by 北原
'*               : Rev 17.1.26 ページ遷移時、店舗条件がなくなってしまう不具合修正 by tamura
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<body>
	<% 
	'ページ判定処理
	Select case agstrResultFlg
	Case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	Case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	Case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	Case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	End Select
	
	If agstrResultFlg <> BUTTON_NONE then
		%>
		<TABLE WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<TR>
				<TD NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> onclick="frmBeforedata.submit();"></td>
				<TD NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmNextdata.submit();"></td></tr>
		</TABLE>
		<%
	End If
	
	'結果表示	
	Call asKekkaTbl
	
		%>
	<!--戻るボタン用フォーム-->
	<FORM action="kensaku.asp" method="post" name="frmBeforedata" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value="2">
		<INPUT type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<INPUT type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<INPUT type="hidden" name="txtTo" value="<% = aglngTo %>">
		<INPUT type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		<INPUT type="hidden" name="hidHidukeFrom" value="<%=agstrKensakuFromDate%>">
		<INPUT type="hidden" name="hidHidukeTo" value="<%=agstrKensakuToDate%>">
		<INPUT type="hidden" name="hidSetteiTaisyo" value="<%=agintSetteiTaisyo%>">
		<INPUT type="hidden" name="hidOldCd" value="<%=agintOldCd%>">
		<INPUT type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>"></FORM>
	<!--次ボタン用フォーム-->
	<FORM action="kensaku.asp" method="post" name="frmNextdata" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value="1">
		<INPUT type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<INPUT type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<INPUT type="hidden" name="txtTo" value="<% = aglngTo %>">
		<INPUT type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		<INPUT type="hidden" name="hidHidukeFrom" value="<%=agstrKensakuFromDate%>">
		<INPUT type="hidden" name="hidHidukeTo" value="<%=agstrKensakuToDate%>">
		<INPUT type="hidden" name="hidSetteiTaisyo" value="<%=agintSetteiTaisyo%>">
		<INPUT type="hidden" name="hidOldCd" value="<%=agintOldCd%>">
		<INPUT type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>"></FORM>
	<!--ページ遷移用フォーム-->
	<FORM action="kensaku.asp" method="post" name="frmSelPagedata" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value="1">		
		<INPUT type="hidden" name="hidRcdNumber">
		<INPUT type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<INPUT type="hidden" name="txtTo" value="<% = aglngTo %>">
		<INPUT type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		<INPUT type="hidden" name="hidHidukeFrom" value="<%=agstrKensakuFromDate%>">
		<INPUT type="hidden" name="hidHidukeTo" value="<%=agstrKensakuToDate%>">
		<INPUT type="hidden" name="hidSetteiTaisyo" value="<%=agintSetteiTaisyo%>">
		<INPUT type="hidden" name="hidOldCd" value="<%=agintOldCd%>">
		<INPUT type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>"></FORM>
</BODY>
</HTML>
<%
End Sub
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
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
Dim agintPage		'現在ページ
Dim agintPageSosu	'ページ総数
Dim agintOldCd      'ｷｰ項目
	
	agintPage    =aglngRcdNum/CInt(agintHyoujiKensu)+1
	agintPageSosu=(aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu)
	agintOldCd   = 0
	%>
	<TABLE WIDTH="340px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<TR ALIGN="center">
		<TD NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
			<FONT color="white">件数：</FONT>
			<FONT color="white"><strong><% = aglngTotalData %></strong></FONT>
			<FONT color="white">件（
				<SELECT name="selPage" style="HEIGHT: 22px; WIDTH: 40px" onchange="MovePage(this.value);">
				<% For xIdx=1 To agintPageSosu %>
					<OPTION value="<%=xIdx%>" <% If (xIdx=Cint(agintPage)) Then Response.Write("selected") End If%>><%=xIdx%></OPTION>
				<% Next	%>
				</SELECT>
			 / <% = agintPageSosu %>ページ)</FONT></TD></TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<TABLE WIDTH="340px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	
	<!--【ﾗﾍﾞﾙ】ﾀｲﾄﾙ-->
	<TR>
		<TD width="90px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン番号</FONT></td>
		<TD width="250px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン名称</FONT></td></tr>

    <% For xIdx=0 To ubound(agstrTblData,2) 
		Select case agintSetteiTaisyo
		Case "0","1" '業態・店舗		
			If xIdx=0 Or Clng(agstrTblData(2,xIdx))<>Clng(agintOldCd) Then %>
				<TR>
					<TD NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px" colspan="2">
						<FONT color="white">&nbsp;<%=agstrTblData(3,xIdx)%></FONT>
					</TD>
				</TR>
		<%	agintOldCd=agstrTblData(2,xIdx)
			End if
		Case "3"     '全店
			If (agstrTblData(2,xIdx)<>"" And agstrTblData(3,xIdx)=""  And Cstr(agstrTblData(2,xIdx) & agstrTblData(3,xIdx))<>Cstr(agintOldCd)) Then %>
				<TR>
					<TD NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px" colspan="2">
						<FONT color="white">&nbsp;<%=agstrTblData(2,xIdx)%></FONT>
					</TD>
				</TR>
		<%	agintOldCd=agstrTblData(2,xIdx)
		    Elseif (agstrTblData(2,xIdx)=""  And agstrTblData(3,xIdx)<>"" And Cstr(agstrTblData(2,xIdx) & agstrTblData(3,xIdx))<>Cstr(agintOldCd)) Then %>
				<TR>
					<TD NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px" colspan="2">
						<FONT color="white">&nbsp;<%=agstrTblData(3,xIdx)%></FONT>
					</TD>
				</TR>
		<%	agintOldCd=agstrTblData(2,xIdx) & agstrTblData(3,xIdx)
			End If
		End Select %>
	
	<!--【ﾘﾝｸ】表示ﾃﾞｰﾀ-->
	<TR bgcolor="<% = MASTER_TABLE_FIELD %>">
		<TD width="90px" align="right"><a href="javascript:afDataSend(<% = agstrTblData(0,xIdx) %>);frmMeisai.submit();"><%=agstrTblData(0,xIdx) %></a></td>
		<TD width="250px"><a href="javascript:afDataSend(<%=agstrTblData(0,xIdx)%>);frmMeisai.submit();"><%=agstrTblData(1,xIdx) %></a></td></tr>
	<% Next %>
	
		<FORM action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<INPUT type="hidden" name="hidPhase" value="4">
			<INPUT type="hidden" name="hidSetteiTaisyo" value="<%=request("hidSetteiTaisyo")%>">
			<INPUT type="hidden" name="hidCouponCd"></FORM>
	</TABLE>
	
<script Language="JavaScript">
<!--
function MovePage(xNum)
{
	frmSelPagedata.hidRcdNumber.value=<% = agintHyoujiKensu%> * (xNum - 2);
	frmSelPagedata.submit();
}
//-->
</script>

<%
End Sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : Sub asDisplayMsg(apintMsgCd)
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
	Dim apstrMsg
	
	Select Case apintMsgCd
		Case 0
			apstrMsg = "店舗マスタにレコードがありません"
		Case 99
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		Case 999
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select

%>	
<BODY>
	<TABLE border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<TR align="center">
		<TD nowrap align="center">
			<CENTER>
			<FONT color="red"><STRONG><%=apstrMsg%></STRONG></FONT>
			</CENTER>
		</TD>
	</TR>
	</TABLE>
</BODY>
<!-- Err.Number : <% =Err.Number %> -->
<!-- Err.Description : <% =Err.Description %> -->
</HTML>
<%
End Sub
%>

<%
Sub asDisplayMsgReturn(apintMsgCd)
'************************************************************************
'*  関数名　　: Sub asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: メッセージ表示HTML文作成
'*  引数　　　: apintMsgCd:メッセージCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
	Dim apstrMsg
		
	Select Case apintMsgCd
		Case 0
			apstrMsg = "検索データはありませんでした"
		Case 1
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	End Select	
	%>
<BODY>
	<center>
	<STRONG><FONT color="red"><%=apstrMsg%></FONT></STRONG>
	<P>
	<FORM action="kensaku.asp" method="post" name="frmMeisai" target="fraList">
		<INPUT type="submit" value="検索画面に戻る" id="button1" name="button1">
	</FORM></CENTER>
</BODY>
</HTML>
	<%
end sub
%>

<%
Sub asJavascript()
'************************************************************************
'*  関数名　　: Sub asJavascript() 
'*  版数　　　: 001
'*  機能概要　: JavaScript
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************

	Call csOpenTenpoSubWinS_multiChk
%>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//明細表示用
function afDataSend(xCd)
{
	//明細表示用
	frmMeisai.hidCouponCd.value = xCd;
}
//表示件数セット
function asSetCookie()
{
	csSetCookie("DefaultKensu",frmSearch.selHyoujiKensuList.value);
}

<% call csFuncIsBlank %>
<% call csFuncChkLength %>

//検索内容のチェック
function afChkSearch()
{	

	//**ｸｰﾎﾟﾝ番号**
	<% csToHankaku "document.frmSearch.txtFrom" %>
	<% csToHankaku "document.frmSearch.txtTo" %>
	<% csIsNumeric "document.frmSearch.txtFrom" %>
	<% csIsNumeric "document.frmSearch.txtTo" %>
	if (ChkMinus(frmSearch.txtFrom)==false){return false;}
	if (ChkMinus(frmSearch.txtTo)==false){return false;}
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>

	//**ｸｰﾎﾟﾝ名称**
	<% csChkSQL "document.frmSearch.txtKana" %>
	<% csChkLength "document.frmSearch.txtKana","50" %>
	
	//**日付**
	<% csToHankaku "document.frmSearch.txtYear_S" %>
	<% csToHankaku "document.frmSearch.txtYear_E" %>
	<% csIsNumeric "document.frmSearch.txtYear_S" %>
	<% csIsNumeric "document.frmSearch.txtYear_E" %>
	if (ChkMinus(frmSearch.txtYear_S)==false){return false;}
	if (ChkMinus(frmSearch.txtYear_E)==false){return false;}
	
	//ブランクチェック
	if (frmSearch.txtYear_S.value!="" || frmSearch.selMonth_S.value!="" || frmSearch.selDate_S.value!=""){
		if (csFuncIsBlank(frmSearch.txtYear_S,'開始日付')==false){
			frmSearch.txtYear_S.focus();
			return false;
		}
		if (csFuncIsBlank(frmSearch.selMonth_S,'開始日付')==false){
			frmSearch.selMonth_S.focus();
			return false;
		}
		if (csFuncIsBlank(frmSearch.selDate_S,'開始日付')==false){
			frmSearch.selDate_S.focus();
			return false;
		}
		//文字数チェック
		if (csFuncChkLength(frmSearch.txtKana,50)==false){return false;}	//文字数制限
		if (frmSearch.txtYear_S.value.length!=4){
			alert("開始年数が適切ではありません");
			frmSearch.txtYear_S.focus();	
			return false;
		}
		//日付チェック
		<% csChkDate "frmSearch.txtYear_S","frmSearch.selMonth_S","frmSearch.selDate_S" %>
	}
	if (frmSearch.txtYear_E.value!="" || frmSearch.selMonth_E.value!="" || frmSearch.selDate_E.value!=""){
		if (csFuncIsBlank(frmSearch.txtYear_E,'終了日付')==false){
			frmSearch.txtYear_E.focus();
			return false;
		}
		if (csFuncIsBlank(frmSearch.selMonth_E,'終了日付')==false){
			frmSearch.selMonth_E.focus();
			return false;
		}
		if (csFuncIsBlank(frmSearch.selDate_E,'終了日付')==false){
			frmSearch.selDate_E.focus();
			return false;
		}
		//文字数チェック
		if (frmSearch.txtYear_E.value.length!=4){
			alert("終了年数が適切ではありません");
			frmSearch.txtYear_E.focus();	
			return false;
		}
		//日付チェック
		<% csChkDate "frmSearch.txtYear_E","frmSearch.selMonth_E","frmSearch.selDate_E" %>
	}
	
	//開始日<=終了日ﾁｪｯｸ
	<% csDatecompare "frmSearch.txtYear_S","frmSearch.selMonth_S","frmSearch.selDate_S","frmSearch.txtYear_E","frmSearch.selMonth_E","frmSearch.selDate_E" %>

	return true;
}

//マイナス値チェック
function ChkMinus(xTxt){
	if (eval(xTxt.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}
//-->
</SCRIPT>

<%
End Sub
%>