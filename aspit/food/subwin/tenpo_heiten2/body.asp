<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : body.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索結果を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/02/08 Ver 10.2.8 tenpo_multichkをもとにselectbox版新規作成 by M.Iiduka
'*  更新履歴　　　: 2010/03/23 Ver 10.3.23  8桁未満の企業CDの場合のバグ修正 by tamura
'************************************************************************
%>
<HTML>
<HEAD>
<%'2001/04/17 METAﾀｸﾞの位置変更　by 林田%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</HEAD>


<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintHyoujiKensu	'表示件数
	Dim agintIndex			'カウンタ
	Dim agstrSQL			'SELECT句

	If Request("hidKensakuHoukou") = "" Then
		Call asEditTable(false)
		Call asEditDefault()
	Else
		Call asEditTable(true)
	End If
%>


<%
Sub asEditDefault()
%>
	<BODY>
	</BODY>
	</HTML>
<%
End Sub
%>
<%
Sub asEditTable(HyojiFlg)
	dim apintTenpo_From		'検索条件(店舗FROM)
	dim apintTenpo_To		'検索条件(店舗TO)
	dim apstrTenpo_Nm		'検索条件(店舗名称)
	dim apstrSQL			'SQL文格納変数

	agintHyoujiKensu = Request("selHyoujiKensuList")
	
	if Request("txtFrom")="" then
		apintTenpo_From = 0
	else
		apintTenpo_From = cint(Request("txtFrom"))
	end if

	if Request("txtTo")="" then
		apintTenpo_To = 9999
	else
		apintTenpo_To = cint(Request("txtTo"))
	end if
	
	if Request("txtKana")="" then
		apstrTenpo_Nm = ""
	else
		apstrTenpo_Nm = Request("txtKana")
	end if
	
	if not Request.QueryString("apstrKigyo") = "NOSELECT" then
		apstrSQL = ""
		if Request.QueryString("apstrDataFmt") = "12" then	'企業CD＆店舗CD
			apstrSQL = apstrSQL & "SELECT RIGHT('0000000' + CONVERT(VARCHAR,M店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M店舗.店舗CD),4) as 店舗CD, "
		else
			apstrSQL = apstrSQL & "SELECT M店舗.店舗CD, "
		end if
		if Request.QueryString("apstrFcKbn") <> "3" then	'ｽｰﾊﾟｰﾊﾞｲｻﾞｰ以外
			apstrSQL = apstrSQL & "       店舗名称 "
		else                                                'ｽｰﾊﾟｰﾊﾞｲｻﾞｰ ﾛｸﾞｲﾝﾕｰｻﾞの企業以外は企業名も表示
			apstrSQL = apstrSQL & "       店舗名称 + CASE WHEN M店舗.企業CD = " & Request.QueryString("apstrKigyo") & " THEN '' ELSE '(' + 企業略称 + ')' END "
		end if
		if Request.QueryString("apstrDataFmt") = "12" then	'企業CD＆店舗CD
			apstrSQL = apstrSQL & " ,CASE WHEN M店舗.企業CD = " & Request.QueryString("apstrKigyo") & " THEN 0 ELSE 1 END AS ソート順 "
		end if
		apstrSQL = apstrSQL & "FROM M_店舗 M店舗 "
		if Request.QueryString("apstrFcKbn") = "3" then	'ｽｰﾊﾟｰﾊﾞｲｻﾞｰ
			apstrSQL = apstrSQL & "INNER JOIN M_SVR担当店舗 MSVR担当店舗 "
			apstrSQL = apstrSQL & "ON M店舗.企業CD = MSVR担当店舗.企業CD "
			apstrSQL = apstrSQL & "AND M店舗.店舗CD = MSVR担当店舗.店舗CD "
			apstrSQL = apstrSQL & "INNER JOIN M_企業 M企業 "
			apstrSQL = apstrSQL & "ON M企業.企業CD = MSVR担当店舗.企業CD "
		end if
		apstrSQL = apstrSQL & "LEFT JOIN M_店舗詳細 M店舗詳細 "
		apstrSQL = apstrSQL & "ON M店舗.企業CD = M店舗詳細.企業CD "
		apstrSQL = apstrSQL & "AND M店舗.店舗CD = M店舗詳細.店舗CD "
		apstrSQL = apstrSQL & "LEFT JOIN M_企業修正 M企業修正 "
		apstrSQL = apstrSQL & "ON M店舗.企業CD = M企業修正.企業CD "
		if Request.QueryString("apstrFcKbn") = "1" then	'FCｼﾞｰ
			apstrSQL = apstrSQL & "WHERE M店舗.FCｵｰﾅｰ企業CD = " & Request.QueryString("apstrKigyo") & " "
			if Request.QueryString("apstrFcKigyo") <> "" then
				apstrSQL = apstrSQL & "AND M店舗.企業CD = " & Request.QueryString("apstrFcKigyo") & " "
			end if
		elseif Request.QueryString("apstrFcKbn") = "2" then	'FCｻﾞｰ
			if cstr(Request("apstrFcKigyo")) =  Request.QueryString("apstrKigyo") then
				apstrSQL = apstrSQL & "WHERE M店舗.企業CD = " & Request.QueryString("apstrKigyo") & " "
			else
				apstrSQL = apstrSQL & "WHERE (M店舗.FCｻﾞｰ企業CD = " & Request.QueryString("apstrKigyo") & " "
				if Request.QueryString("apstrFcKigyo") = "" then
					apstrSQL = apstrSQL & "OR M店舗.企業CD = " & Request.QueryString("apstrKigyo") & " "
				else
					apstrSQL = apstrSQL & "AND M店舗.企業CD = " & Request.QueryString("apstrFcKigyo") & " "
				end if
				apstrSQL = apstrSQL & ") "
			end if
		elseif Request.QueryString("apstrFcKbn") = "3" then	'ｽｰﾊﾟｰﾊﾞｲｻﾞｰ
			apstrSQL = apstrSQL & "WHERE MSVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & Request.QueryString("apstrKigyo") & " "
			apstrSQL = apstrSQL & "AND MSVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & SESSION("LogonID") & "' "
		else	'通常企業
			apstrSQL = apstrSQL & "WHERE M店舗.企業CD = " & Request.QueryString("apstrKigyo") & " "
		end if
		'店舗CDFrom
		if apintTenpo_From <> "" then
			apstrSQL = apstrSQL & "AND M店舗.店舗CD   >= " & apintTenpo_From & " "
		end if

		'店舗CDTo
		if apintTenpo_To <> "" then
			apstrSQL = apstrSQL & "AND M店舗.店舗CD   <= " & apintTenpo_To & " "
		end if
			
		'店舗名
		if apstrTenpo_Nm <> "" then
			apstrSQL = apstrSQL & "AND M店舗.店舗名称 LIKE '%" & apstrTenpo_Nm & "%' "
		end if
	
		if Request.QueryString("apstrTenpoFlg") = "0" then	'店舗
			apstrSQL = apstrSQL & "AND M店舗.店舗区分 = 0 "
		elseif Request.QueryString("apstrTenpoFlg") = "1" then	'店舗・本部
			apstrSQL = apstrSQL & "AND (M店舗.店舗区分 = 0 OR M店舗.店舗区分 = 1) "
		elseif Request.QueryString("apstrTenpoFlg") = "2" then	'店舗・配送
			apstrSQL = apstrSQL & "AND (M店舗.店舗区分 = 0 OR M店舗.店舗区分 = 2) "
		elseif Request.QueryString("apstrTenpoFlg") = "3" then	'本部・配送
			apstrSQL = apstrSQL & "AND (M店舗.店舗区分 = 1 OR M店舗.店舗区分 = 2) "
		end if
		apstrSQL = apstrSQL & "AND (CASE WHEN M店舗詳細.ASPITﾃﾞｰﾀ終了日付 <> '9999/99/99' "
		apstrSQL = apstrSQL & "THEN CONVERT(VARCHAR,DATEADD(MONTH,M企業修正.終了店舗表示期間,M店舗詳細.ASPITﾃﾞｰﾀ終了日付),111) "
		apstrSQL = apstrSQL & "ELSE '9999/99/99' END) >= '" & cstr(Request("apstrBaseDate")) & "' "
		if Request.QueryString("apstrDataFmt") = "12" then	'企業CD＆店舗CD
			apstrSQL = apstrSQL & " ORDER BY ソート順, M店舗.企業CD,M店舗.店舗CD"
		else
			apstrSQL = apstrSQL & " ORDER BY M店舗.店舗CD"
		end if

		'検索開始レコード位置設定
		agintRcdNum = Request("hidRcdNumber")
		'検索データの取得
		if HyojiFlg = true then
			agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),agintHyoujiKensu,agintRcdNum,agintTotalData,agvalTblData,true)
		else
			agstrSQL=apstrSQL
		end if
	else
		agintResultFlg=SQL_DATA_NONE
	end if	

	if HyojiFlg = true then
		select case agintResultFlg
		case SQL_DATA_NONE
		'データ無し処理
			call asNullHTML
		case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			call asDelHTML
		case SQL_NG
		'DBエラー時の処理
			call asErrorHTML		
		case else
		'HTML文作成
			call asEditHTML
		end select
	end if	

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
	
	for (intIdx=0; intIdx<parent.opener.document.<%= Request.QueryString("selTenpo") %>.length ;intIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if (intTenpoCd == parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].value) {
			parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].selected = true;
			blnMutchFlg = true;
			break;
		} 	
	}

<%
	'もしリストボックスに無いときは最終行に追加し、
	'一致した行を選択行とする
%>				
	if (blnMutchFlg == false){
		parent.opener.document.<%= Request.QueryString("selTenpo") %>.length = intIdx + 1;
	    parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].value = intTenpoCd;
	    parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].text = strTenpoNm;
		parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].selected = true;
	}
<%if Request.QueryString("apstrMultiFlg")<>"1" then%>	
	parent.opener.document.<%= Request.QueryString("selTenpo") %>.value = intTenpoCd;
<%end if%>	
<%if Request.QueryString("apstrFunc")<>"undefined" and Request.QueryString("apstrFunc") <> "" then%>
	parent.opener.<%= Request.QueryString("apstrFunc") %>;
<%end if%>
<%if Request.QueryString("apstrMultiFlg")<>"1" then%>
	parent.close();
<%else%>
	<%if Request.QueryString("apstrNoselectValue")<>"" then%>
	for (intIdx=0; intIdx<parent.opener.document.<%= Request.QueryString("selTenpo") %>.length ;intIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if ('<%=Request.QueryString("apstrNoselectValue")%>' == parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].value) {
			parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].selected = false
		} 	
	}
	<%end if%>
<%end if%>
}

//-->
</script>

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
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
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
	<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	<TD width=55px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>コード</FONT></TD>
	<TD width=200px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>店舗名称</FONT></TD>
	</TR>
	<input type="hidden" name="hidFunc" value="<%= Request.QueryString("apstrFunc") %>">
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<!--店舗CD-->
			<TD width=55px align=right><A href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>')">
			<% = CInt(right(agvalTblData(0,apintIndex),4)) %></a></TD>
			<!--店舗名称-->
			<TD width=200px><A href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>')"><% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></TD>
		</TR>
		<%
		apintIndex = apintIndex + 1
	Loop
	%>
	</TABLE>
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************

	'HTML作成
	%>
	<BODY>
	<CENTER>
	<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
	<P>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************

	'HTML作成
	%>
	<BODY>
	<CENTER>
	<STRONG><FONT color=red>ユーザによりデータが削除されています。<BR>
	検索をやり直してください。</FONT></STRONG>
	<P>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asEditBack()
%>
		<FORM action="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrTenpoFlg=<%=Request.QueryString("apstrTenpoFlg")%>&apstrFcKbn=<%=Request.QueryString("apstrFcKbn")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrDataFmt=<%=Request.QueryString("apstrDataFmt")%>"
		method="post" name="beforedata" target="fraBody">
		<INPUT type="hidden" name="hidKensakuHoukou" value=2>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<INPUT type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<INPUT type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<INPUT type="hidden" name="txtKana" value=<% = Request("txtKana") %>>
		</FORM>
<%
End Sub
%>

<%
Sub asEditNext()
%>
		<FORM action="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrTenpoFlg=<%=Request.QueryString("apstrTenpoFlg")%>&apstrFcKbn=<%=Request.QueryString("apstrFcKbn")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrDataFmt=<%=Request.QueryString("apstrDataFmt")%>" 
		method="post" name="nextdata" target="fraBody">
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<INPUT type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<INPUT type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<INPUT type="hidden" name="txtKana" value=<% = Request("txtKana") %>>
		</FORM>
<%
End Sub
%>
