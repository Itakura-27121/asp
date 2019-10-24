<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : body.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 検索結果を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/03/02 Ver 002 引数apstrMultiFlg、apstrNoselectValueの追加 by 大庭
'*				  : 2010/03/04 Ver 003 SVR追加機能 by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</head>
<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ

	If Request("hidKensakuHoukou") = "" Then
		Call asEditDefault()
	Else
		Call asEditTable()
	End If
%>

<%
Sub asEditDefault()
%>
<body>
</body>
</html>
<%
End Sub
%>

<%
Sub asEditTable()
	Dim xSql
	Dim xstrTenpo_From		'検索条件(店舗FROM)
	Dim xstrTenpo_To		'検索条件(店舗TO)
	Dim xstrTenpo_Nm		'検索条件(店舗名称)
	
	'初期値設定
	xstrTenpo_From = "0"
	xstrTenpo_To   = "9999"
	xstrTenpo_Nm   = ""
	
	'入力値が有る場合セット
	If Trim(CStr(Request("txtFrom"))) <> "" Then
		xstrTenpo_From = Trim(CStr(Request("txtFrom")))
	End If
	If Trim(CStr(Request("txtTo"))) <> "" Then
		xstrTenpo_To = Trim(CStr(Request("txtTo")))
	End If
	If Trim(CStr(Request("txtKana"))) <> "" Then
		xstrTenpo_Nm = Trim(CStr(Request("txtKana")))
	End If
	
	'企業未選択時、検索結果無し
	If Trim(CStr(Request("apstrFcKigyo"))) = "NOSELECT" Then
		Call asMsgHTML(1)
		Exit Sub
	End If
	
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) AS 企業店舗CD"
	If Trim(CStr(Request("apstrFlg"))) = "3" Then
		xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & Request("apstrKigyo")
		xSql = xSql & "            THEN 店舗名称"
		xSql = xSql & "            ELSE 店舗名称 + '(' + M_企業.企業略称 + ')'"
		xSql = xSql & "        END "
	Else
		xSql = xSql & "     , 店舗名称 "
	End If
	xSql = xSql & "  FROM M_店舗 "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	Select Case Trim(CStr(Request("apstrFlg")))
		Case "1" 'FCジー版
			xSql = xSql & " WHERE M_店舗.企業CD = " & Request("apstrFcKigyo")
			xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD = " & Request("apstrKigyo")

		Case "2" 'FCザー版
			If Request("apstrKigyo") = Request("apstrFcKigyo") Then
				xSql = xSql & " WHERE M_店舗.企業CD = " & Request("apstrKigyo")
			Else
				xSql = xSql & " WHERE M_店舗.企業CD = " & Request("apstrFcKigyo")
				xSql = xSql & "   AND M_店舗.FCザー企業CD = " & Request("apstrKigyo")
			End If
	
		Case "3" 'SVR版
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_SVR担当店舗"
			xSql = xSql & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
			xSql = xSql & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD =  " & Request("apstrKigyo")
			xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonId") & "'"
		Case Else
			Call asMsgHTML(1)
			Exit Sub
	End Select
	If Request("apstrTenpoKbn") <> "9" then
		xSql = xSql & "   AND M_店舗.店舗区分=" & Request("apstrTenpoKbn")
	End If
	xSql = xSql & "   AND CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
	xSql = xSql & "            THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "            ELSE '9999/99/99'"
	xSql = xSql & "        END >= '" & Request("apstrBaseDate") & "'"
	xSql = xSql & "   AND M_店舗.店舗CD >= " & xstrTenpo_From
	xSql = xSql & "   AND M_店舗.店舗CD <= " & xstrTenpo_To
	If xstrTenpo_Nm <> "" Then
		xSql = xSql & "   AND M_店舗.店舗名称 LIKE '%" & xstrTenpo_Nm & "%'"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       CASE WHEN M_店舗.企業CD = " & Request("apstrKigyo") & " THEN 0 ELSE M_店舗.企業CD END"
	xSql = xSql & "     , M_店舗.店舗CD"
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	
	'SQL実行
	agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	Select Case agintResultFlg
		Case SQL_DATA_NONE
			'データ無し処理
			Call asMsgHTML(1)
		Case SQL_DATA_DEL
			'他ユーザからのデータ削除時の処理
			Call asMsgHTML(10)
		Case SQL_NG
			'DBエラー時の処理
			Call asMsgHTML(99)		
		Case Else
			'HTML文作成
			Call asEditHTML
	End Select
End Sub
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
	'HTML作成
	%>
	<BODY>
	
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		call asKekkaTbl
		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 
				onclick=beforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 disabled>
				</TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		Call asKekkaTbl

		Call asEditBack
		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1
				onclick=beforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1
				onclick=nextdata.submit();></TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asEditBack
		Call asEditNext
		%>
		</FORM>
		</BODY>
		</HTML>
		<%
	case BUTTON_NEXT
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 disabled>
				</TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 
				onclick=nextdata.submit();></TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asEditNext
		%>
		</BODY>
		</HTML>
		<%
	end select %>

<script language="JavaScript">
<!--
function fncSetValue(iTenpoCd,iTenpoNm){
	var intTenpoCd		//店舗コード
	var strTenpoNm		//店舗名称
	var blnMutchFlg		//マッチフラグ
	var intIdx			//繰り返し処理用添え字
		
	blnMutchFlg = false;
	intTenpoCd = iTenpoCd;
	strTenpoNm = iTenpoNm;
		
<%
	'選択店舗コードと等しい店舗コードをリストボックスの範囲より検索し
	'一致した行を選択行とする
%>	
	
	for (intIdx=0; intIdx<parent.opener.document.<%= Request("selTenpo") %>.length ;intIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if (intTenpoCd == parent.opener.document.<%= Request("selTenpo") %>[intIdx].value) {
			parent.opener.document.<%= Request("selTenpo") %>[intIdx].selected = true;
			blnMutchFlg = true;
			break;
		} 	
	}

<%
	'もしリストボックスに無いときは最終行に追加し、
	'一致した行を選択行とする
%>				
	if (blnMutchFlg == false){
		parent.opener.document.<%= Request("selTenpo") %>.length = intIdx + 1;
	    parent.opener.document.<%= Request("selTenpo") %>[intIdx].value = intTenpoCd;
	    parent.opener.document.<%= Request("selTenpo") %>[intIdx].text = strTenpoNm;
		parent.opener.document.<%= Request("selTenpo") %>[intIdx].selected = true;
	}
<%if Request("apstrMultiFlg")<>"1" then%>	
	parent.opener.document.<%= Request("selTenpo") %>.value = intTenpoCd;
<%end if%>	
	if (("<%= Request("apstrFunc") %>" != "undefined") && ("<%= Request("apstrFunc") %>" != "")) {
        parent.opener.<%= Request("apstrFunc") %>;
    }
<%if Request("apstrMultiFlg")<>"1" then%>
	parent.close();
<%else%>
	<%if Request("apstrNoselectValue")<>"" then%>
	for (intIdx=0; intIdx<parent.opener.document.<%= Request("selTenpo") %>.length ;intIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if ('<%=Request("apstrNoselectValue")%>' == parent.opener.document.<%= Request("selTenpo") %>[intIdx].value) {
			parent.opener.document.<%= Request("selTenpo") %>[intIdx].selected = false
		} 	
	}
	<%end if%>
<%end if%>
}

//-->
</script>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
Dim apintIndex

	%>
	<table WIDTH="270px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_TITLE %> height=15px>
		<FONT color=white>件数：</FONT>
		<FONT color=white><STRONG><% = agintTotalData %></STRONG></FONT>
		<FONT color=white>
		件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
		</FONT>
		</TD>
	</TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="270px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	<TD width=55px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>コード</FONT></TD>
	<TD width=215px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>店舗名称</FONT></TD>
	</TR>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<!--店舗CD-->
			<TD width=55px align=right><A href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>')">
			<% = CInt(right(agvalTblData(0,apintIndex),4)) %></a></TD>
			<!--店舗名称-->
			<TD width=215px><A href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>')"><% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></TD>
		</TR>
		<%
		apintIndex = apintIndex + 1
	Loop
	%>
	</TABLE>
	<%
End Sub
%>

<%
Sub asMsgHTML(vMsgCd)
'************************************************************************
'*  関数名　　: asMsgHTML 
'*  版数　　　: 001
'*  機能概要　: メッセージ表示HTML文作成
'*  引数　　　: vMsgCd:ﾒｯｾｰｼﾞｺｰﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
	Dim xMsg
	
	Select Case vMsgCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 10
			xMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
		Case 99
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
%>
<body>
<center>
<strong><font color="red"><%= xMsg%></font></strong>
</center>
</body>
</html>
<%
End Sub
%>

<%
Sub asEditBack()
%>
<form action="body.asp" method="post" name="beforedata" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou"   value="2">
	<input type="hidden" name="hidRcdNumber"       value=<%= agintRcdNum %>>
	<input type="hidden" name="selHyoujiKensuList" value=<%= Request("selHyoujiKensuList") %>>
	<input type="hidden" name="txtFrom"            value=<%= Request("txtFrom") %>>
	<input type="hidden" name="txtTo"              value=<%= Request("txtTo") %>>
	<input type="hidden" name="txtKana"            value=<%= Request("txtKana") %>>
	<input type="hidden" name="selTenpo"           value=<%= Request("selTenpo") %>>
	<input type="hidden" name="apstrKigyo"         value=<%= Request("apstrKigyo") %>>
	<input type="hidden" name="apstrBaseDate"      value=<%= Request("apstrBaseDate") %>>
	<input type="hidden" name="apstrFcKigyo"       value=<%= Request("apstrFcKigyo") %>>
	<input type="hidden" name="apstrFlg"           value=<%= Request("apstrFlg") %>>
	<input type="hidden" name="apstrTenpoKbn"      value=<%= Request("apstrTenpoKbn") %>>
	<input type="hidden" name="apstrFunc"          value=<%= Request("apstrFunc") %>>
	<input type="hidden" name="apstrMultiFlg"      value=<%= Request("apstrMultiFlg") %>>
	<input type="hidden" name="apstrNoselectValue" value=<%= Request("apstrNoselectValue") %>>
</form>
<%
End Sub
%>

<%
Sub asEditNext()
%>
<form action="body.asp?" method="post" name="nextdata" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou"   value="1">
	<input type="hidden" name="hidRcdNumber"       value=<%= agintRcdNum %>>
	<input type="hidden" name="selHyoujiKensuList" value=<%= Request("selHyoujiKensuList") %>>
	<input type="hidden" name="txtFrom"            value=<%= Request("txtFrom") %>>
	<input type="hidden" name="txtTo"              value=<%= Request("txtTo") %>>
	<input type="hidden" name="txtKana"            value=<%= Request("txtKana") %>>
	<input type="hidden" name="selTenpo"           value=<%= Request("selTenpo") %>>
	<input type="hidden" name="apstrKigyo"         value=<%= Request("apstrKigyo") %>>
	<input type="hidden" name="apstrBaseDate"      value=<%= Request("apstrBaseDate") %>>
	<input type="hidden" name="apstrFcKigyo"       value=<%= Request("apstrFcKigyo") %>>
	<input type="hidden" name="apstrFlg"           value=<%= Request("apstrFlg") %>>
	<input type="hidden" name="apstrTenpoKbn"      value=<%= Request("apstrTenpoKbn") %>>
	<input type="hidden" name="apstrFunc"          value=<%= Request("apstrFunc") %>>
	<input type="hidden" name="apstrMultiFlg"      value=<%= Request("apstrMultiFlg") %>>
	<input type="hidden" name="apstrNoselectValue" value=<%= Request("apstrNoselectValue") %>>
</form>
<%
End Sub
%>
