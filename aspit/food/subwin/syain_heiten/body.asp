<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</HEAD>


<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ
	Dim aglngKigyoCd
	Dim aglngTenpoCd
	Dim agstrDate			'日付
	Dim agstrBaseDate       '基点日
	
	aglngKigyoCd=Request("hidKigyoCd")
	aglngTenpoCd=Request("selTenpo")
	agstrDate = Request("hidDate")
	agstrBaseDate = Request("hidBaseDate")

	If Request("hidKensakuHoukou") = "" Then
		Call asEditDefault()
	Else
		Call asEditTable()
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
Sub asEditTable()
'************************************************************************
'*  関数名　　: Sub asEditTable() 
'*  版数　　　: 001
'*  機能概要　: 従業員データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'*            : Rev 16.4.5 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'************************************************************************
	dim apintSyain_From		'検索条件(社員FROM)
	dim apintSyain_To		'検索条件(社員TO)
	dim apstrSyain_Nm		'検索条件(社員名称)
	dim apstrSQL			'SQL文格納変数
	dim apstrDateFrom
	dim apstrDateTo
	dim apstrStartDay
	dim apstrEndDay
	dim apstrTemp()
	dim apintTemp

	if Request("txtFrom")="" then
		apintSyain_From = 0
	else
		apintSyain_From = ccur(Request("txtFrom"))
	end if

	if Request("txtTo")="" then
		apintSyain_To = 99999999
	else
		apintSyain_To = ccur(Request("txtTo"))
	end if
	
	if Request("txtKana")="" then
		apstrSyain_Nm = ""
	else
		apstrSyain_Nm = Request("txtKana")
	end if

    If (Request("hidKensakuHoukou") = "0") Then
        'アクセスログの出力
        Call csWriteAccessLog("従業員検索")
    End If
	
	'SQL文
		apstrSQL = "select 社員CD,氏名 from M_社員 " & _
				   "where 企業CD = " & aglngKigyoCd & " and "
	if Len(agstrDate)=7 then
		xStr = "SELECT 締日,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
		select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
		case SQL_NG
		'エラー
			call asErrorHTML
			exit Sub
		case SQL_DATA_NONE
		'検索データ無し
			call asNullHTML
			exit Sub
		end select
 
		call csGetGetudoDate(agstrDate,cint(apstrTemp(0,0)),cint(apstrTemp(1,0)),apstrStartDay,apstrEndDay)	'月度開始日･終了日取得
	'	apstrDateFrom = Format(DateAdd("m", -1, apstrStartDay), "yyyy/mm/dd")       '入力月度の1ヶ月前月度開始日
	'	apstrDateTo = Format(DateAdd("m", 1, apstrEndDay), "yyyy/mm/dd")            '入力月度の1ヶ月後月度終了日
		apstrDateFrom = apstrStartDay			'入力月度の開始日
		apstrDateTo = apstrEndDay				'入力月度の終了日
		call csGetGetudoDate(agstrDate,cint(apstrTemp(2,0)),cint(apstrTemp(3,0)),apstrStartDay,apstrEndDay)	'月度開始日･終了日取得
		if apstrDateFrom > apstrStartDay then 
			apstrDateFrom = apstrStartDay
		end if
		if apstrDateTo < apstrEndDay then 
			apstrDateTo = apstrEndDay
		end if
	else
	'	apstrDateFrom = Format(DateAdd("d", -7, agstrDate), "yyyy/mm/dd")    'ｼｽﾃﾑ日付1週間前
	'	apstrDateTo = Format(DateAdd("d", 7, agstrDate), "yyyy/mm/dd")       'ｼｽﾃﾑ日付1週間後
		apstrDateFrom = Format(DateAdd("d", 0, agstrDate), "yyyy/mm/dd")    'ｼｽﾃﾑ日付1週間前
		apstrDateTo = Format(DateAdd("d", 0, agstrDate), "yyyy/mm/dd")       'ｼｽﾃﾑ日付1週間後
	end if
	
	apstrSQL = apstrSQL & " 社員CD >= " & apintSyain_From & " and 社員CD <= " & apintSyain_To & _
						  " AND 入社年月日 <= '" & apstrDateTo & "' " & _
						  " AND (退社年月日 >= '" & apstrDateFrom & "' OR 退社年月日 IS NULL OR 退社年月日='') "
	if apstrSyain_Nm <> "" then
		apstrSQL = apstrSQL & " and 氏名 like '%" & apstrSyain_Nm & "%'"
	end if
	if aglngTenpoCd = "NOSELECT" then
		'対象全店舗(閉店していない)取得
		xStr = "SELECT M_店舗.店舗CD FROM M_店舗"
		xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xStr = xStr & " WHERE M_店舗.企業CD = " & aglngKigyoCD
		xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xStr = xStr & " ELSE '9999/99/99' END)>='" & agstrBaseDate & "'"
	else
		xStr = aglngTenpoCd
	end if
	apstrSQL = apstrSQL & " AND ((((新店舗開始日 > '" & apstrDateFrom & "' OR 新店舗開始日 IS NULL) AND M_社員.店舗CD IN (" & xStr & ")) " & _
						  "OR (新店舗開始日 < '" & apstrDateTo & "' AND 新店舗CD IN (" & xStr & "))) OR 応援区分=1)" 

	apstrSQL = apstrSQL & " order by 社員CD"
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	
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

        If (Request("hidKensakuHoukou") = "0") Then
            'データ取得成功時アクセスログの出力
            Call csWriteAccessLogSuccess("従業員検索")
        End If

		call asEditHTML
	end select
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
function fncSetValue(iSyainCd,iSyainNm){
	var intSyainCd		//社員コード
	var strSyainNm		//社員名称
		
	intSyainCd = iSyainCd;
	strSyainNm = iSyainNm;
		
	parent.opener.document.<%= Request("hidstrCd") %>.value=intSyainCd;
	parent.opener.<%= Request("hidstrId") %>.innerText=strSyainNm;
	parent.opener.document.<%= Request("hidstrCd") %>.focus();
	parent.close();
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
	<TD width=200px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>氏名</FONT></TD>
	</TR>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<!--社員CD-->
			<TD width=55px align=right><A href="JavaScript:fncSetValue(<%= agvalTblData(0,apintIndex) %>,'<%= agvalTblData(1,apintIndex) %>')"><% = agvalTblData(0,apintIndex) %></a></TD>
			<!--社員名称-->
			<TD width=200px><A href="JavaScript:fncSetValue(<%= agvalTblData(0,apintIndex) %>,'<%= agvalTblData(1,apintIndex) %>')"><% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></TD>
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
		<FORM action="body.asp" method="post" name="beforedata" target="fraBody">
		<INPUT type="hidden" name="selTenpo" value=<%=Request("selTenpo")%>>
		<INPUT type="hidden" name="hidKigyoCd" value=<%=Request("hidKigyoCd")%>>
		<INPUT type="hidden" name="hidstrId" value=<%=Request("hidstrId")%>>
		<INPUT type="hidden" name="hidstrCd" value=<%=Request("hidstrCd")%>>
		<INPUT type="hidden" name="hidKensakuHoukou" value=2>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<INPUT type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<INPUT type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<INPUT type="hidden" name="txtKana" value=<% = Request("txtKana") %>>
		<INPUT type="hidden" name="hidDate" value=<% = agstrDate %>>
		<INPUT type="hidden" name="hidBaseDate" value=<% = Request("hidBaseDate") %>>
		</FORM>
<%
End Sub
%>

<%
Sub asEditNext()
%>
		<FORM action="body.asp" method="post" name="nextdata" target="fraBody">
		<INPUT type="hidden" name="selTenpo" value=<%=Request("selTenpo")%>>
		<INPUT type="hidden" name="hidKigyoCd" value=<%=Request("hidKigyoCd")%>>
		<INPUT type="hidden" name="hidstrId" value=<%=Request("hidstrId")%>>
		<INPUT type="hidden" name="hidstrCd" value=<%=Request("hidstrCd")%>>
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<INPUT type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<INPUT type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<INPUT type="hidden" name="txtKana" value=<% = Request("txtKana") %>>
		<INPUT type="hidden" name="hidDate" value=<% = agstrDate %>>
		<INPUT type="hidden" name="hidBaseDate" value=<% = Request("hidBaseDate") %>>
		</FORM>
<%
End Sub
%>
