<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名		: kensaku.asp
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴		: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'*					: 2010/06/07 Rev 10.6.7 検索条件の追加による修正 by 西野
'*					: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*					: Rev 13.2.22 納品先追加対応(広島駅弁当) by 福岡
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</HEAD>
<%	
	'変数宣言
	Dim agintError			    'ｴﾗｰｺｰﾄﾞ
	Dim agstrSessionID          'SESSIONID
	Dim agstrDateTime           '引継日時
	Dim	aglngShiireCd		    '仕入先ｺｰﾄﾞ
	Dim aglngEigyouCd		    '営業所ｺｰﾄﾞ
	Dim aglngKigyouCd		    '企業ｺｰﾄﾞ
	Dim aglngTenpoCd		    '店舗ｺｰﾄﾞ
	Dim agstrNouhinbi           '納品日From
	Dim agstrNouhinbiTo         '納品日To
	Dim aglngPhase              '処理ﾌｪｰｽﾞ(0;初期値1;店舗情報表示10;明細画面表示11;ﾌﾟﾚﾋﾞｭｰ画面表示12;ﾀﾞｳﾝﾛｰﾄﾞ画面表示)
	Dim agstrWkDate			    'ｼｽﾃﾑ日付(ｾﾚｸﾄﾎﾞｯｸｽ用)
	Dim agintWorkError			'ﾜｰｸﾃｰﾌﾞﾙ作成ｴﾗｰｺｰﾄﾞ
	'検索ｺﾝﾎﾞﾎﾞｯｸｽ用ﾃｰﾌﾞﾙ
	Dim apstrSrcKigyouTbl()		'企業ﾃｰﾌﾞﾙ
	Dim apintSrcKigyouCnt		'企業ﾃｰﾌﾞﾙ取得数
	'Cookie値
	Dim aglngCnt                'ｶｳﾝﾀ
	Dim agintKensu              '件数
	Dim asstrJoken              '出力条件(1;納品日集計2;納品日単位)
	Dim asstrRadData            '出力方法(1;食材別2;店舗別3;食材単位)
	Dim asstrSort               '出力順(1;納品日店舗2;店舗納品日3;店舗食材納品日)
	
	Dim apstrLblNouhinbiDate	'納品日ラベル

' Add -S- Rev 13.2.22
	Dim agintTokusyuFlg			'食材特殊フォーマット使用フラグ (0:使用しない/1:使用する)
	Dim agintNouhinFlg			'納品先使用フラグ               (0:使用しない/1:使用する)
' Add -E- Rev 13.2.22
	
	'Cookie値操作JavaScriptを作成
	Call csGetCookie
	Call csSetCookie
	
	'ﾒｲﾝ
	Call asMain

Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'DB接続
	If Not cfConnectDatabase() Then 
		agintError = 99
		Exit Sub
	End If
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngShiireCd = Session("wk_ComCD")	'仕入先ｺｰﾄﾞ
	If isnull(Session("wk_BrcCD")) Then
		'営業所CD未指定ﾛｸﾞｲﾝ時
		aglngEigyouCd = 0
	Else
		'営業所CD指定ﾛｸﾞｲﾝ時
		aglngEigyouCd = Session("wk_BrcCD")
	End If

	aglngPhase = Request("hidPhase")            '処理ﾌｪｰｽﾞ
	'ｺﾏﾝﾄﾞ実行時ﾜｰｸﾃｰﾌﾞﾙ作成
	If aglngPhase <> "" Then
		
		agintWorkError  = 1                     'ﾜｰｸﾃｰﾌﾞﾙ作成ｴﾗｰｺｰﾄﾞ初期値
		agstrSessionID  = Session.SessionID	    'ｾｯｼｮﾝID
		agstrDateTime	= cfSetDatetime		    '引継現在日時
		agstrNouhinbi   = Request("selYear") & "/" & Right(("0" & Request("selMonth")), 2) & "/" & Right(("0" & Request("selDay")), 2)       '納品日From
		agstrNouhinbiTo = Request("selYearTo") & "/" & Right(("0" & Request("selMonthTo")), 2) & "/" & Right(("0" & Request("selDayTo")), 2) '納品日To
		asstrJoken      = Request("rdbJoken")   '出力条件
		asstrRadData    = Request("rdbDisp")    '出力方法
		asstrSort       = Request("rdbSort")    '出力順
		aglngKigyouCd   = Request("selKigyou")  '企業ｺｰﾄﾞ
		aglngTenpoCd    = Request("hidTenpoCd") '店舗ｺｰﾄﾞ
' Add -S- Rev 13.2.22
		' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
		' ダウンロード時のみ、M_発注基本より項目の出力判断を行う
		' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
		If aglngPhase = 12 Then
			' M_発注基本の取得
			If afGetHKihonData(aglngKigyouCd, aglngEigyouCd, agintTokusyuFlg, agintNouhinFlg) = False Then
				Call asErrorHTML
				Exit Sub
			End If
		End If
' Add -E- Rev 13.2.22
		'ﾜｰｸﾃﾞｰﾀ作成
' Upd -S- Rev 13.2.22
'		Call afInsData(agstrSessionID,agstrDateTime,agstrNouhinbi,agstrNouhinbiTo,aglngShiireCd,aglngEigyouCd,aglngKigyouCd,aglngTenpoCd,agintWorkError)
		Call afInsData(agstrSessionID,agstrDateTime,agstrNouhinbi,agstrNouhinbiTo,aglngShiireCd,aglngEigyouCd,aglngKigyouCd,aglngTenpoCd,agintTokusyuFlg,agintNouhinFlg,agintWorkError)
' Upd -E- Rev 13.2.22
		'javascript書出
		Call asJavascript2()
	
	End If
	
	'件数/Cookie値取得
	agintKensu = Request.Cookies("gjr240selKensu")
	If agintKensu = "" Then
		agintKensu = "5"
	End If
	
	'出力条件/Cookie値取得	
	asstrJoken = Request.Cookies("gjr240rdbJoken")
	If asstrJoken = "" Then
		asstrJoken = "1"
	End If
	
	'出力方法/Cookie値取得	
	asstrRadData = Request.Cookies("gjr240radDisp")
	If asstrRadData = "" Then
		asstrRadData = "1"
	End If
	
	'出力順/Cookie値取得	
	asstrSort = Request.Cookies("gjr240radSort")
	If asstrSort = "" Then
		asstrSort = "1"
	End If
	
	'ｼｽﾃﾑ日付取得(ｾﾚｸﾄﾎﾞｯｸｽ用)
	agstrWkDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	'ｾﾚｸﾄﾎﾞｯｸｽ用ﾃﾞｰﾀ取得
	If afGetSelectData() = False Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'画面表示
	Call asKensakuHTML
		
	'javascript書出
	Call asJavascript()
	
	'データベース接続解除
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afGetSelectData()
'************************************************************************
'*  関数名　　: Function afGetSelectData() 
'*  版数　　　: 001
'*  機能概要　: 企業ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
On Error Resume Next
	
	afGetSelectData = False
		
	'企業ﾃﾞｰﾀ取得
	xStr = afGetSqlSelectKigyouList(aglngShiireCd, aglngEigyouCd,1)
	Select case cfMkArraySearchData(xStr, apintSrcKigyouCnt, apstrSrcKigyouTbl, False)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		agintError = 1
		Exit Function
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afGetSelectData(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gjr240")
		agintError = 99
		Exit Function	
	End Select
	
	afGetSelectData = True

End Function

Function afGetLblNouhinbiDate()
'************************************************************************
'*  関数名		: Function afGetLblNouhinbiDate()
'*  機能概要	: 納品日ラベル取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*	更新履歴	: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=2"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
			apstrLblNouhinbiDate = "納品日"
		Case SQL_SUCCESS
			apstrLblNouhinbiDate = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function


Sub asKensakuHTML()
'************************************************************************
'*  関数名		: Sub asKensakuHTML() 
'*  機能概要	: 検索HTML文作成
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'*				: 2010/06/07 Rev 10.6.7 検索条件の追加による修正 by 西野
'*				: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xIdx		   'ﾙｰﾌﾟｶｳﾝﾀ
	Dim intYear		   'ｼｽﾃﾑ日付(年) 
	Dim intMonth	   'ｼｽﾃﾑ日付(月) 
	Dim intDay		   'ｼｽﾃﾑ日付(日)
	Dim inthidYear	   '検索条件日付From(年) 
	Dim inthidMonth	   '検索条件日付From(月) 
	Dim inthidDay	   '検索条件日付From(日)
	Dim inthidYearTo   '検索条件日付To(年)
	Dim inthidMonthTo  '検索条件日付To(月)
	Dim inthidDayTo	   '検索条件日付To(日)
	Dim strKigyouCd	   '企業CD
	
	'ｼｽﾃﾑ日付取得
	intYear  = Cint(DatePart("yyyy", now))
	intMonth = Cint(DatePart("m", now))
	intDay   = Cint(DatePart("d", now))
	'検索条件
	inthidYear  = Request("selYear")
	inthidMonth = Request("selMonth")
	inthidDay   = Request("selDay")
	inthidYearTo  = Request("selYearTo")
	inthidMonthTo = Request("selMonthTo")
	inthidDayTo   = Request("selDayTo")
	strKigyouCd = Request("selKigyou")

%>

<%If aglngPhase = "11" And agintWorkError =1 Then       'ﾌﾟﾚﾋﾞｭｰ画面の呼出%>
	<BODY onload="asCrwWindowOpen();setSort(<%=asstrJoken%>,<%=asstrRadData%>);" onunload="ajSyokuzaiWin();ajCrwWindowChk();">
<%Elseif  (aglngPhase = "12" And agintWorkError = 1) Or ( agintWorkError <> "" And agintWorkError <> 1 )Then 'ﾀﾞｳﾝﾛｰﾄﾞ画面の呼出/ｴﾗｰ画面の呼出%>
	<BODY onload="frmKensaku.submit();setSort(<%=asstrJoken%>,<%=asstrRadData%>);">
<%Else %>
	<BODY onload="afGetYoubi();afGetYoubiTo();setSort(<%=asstrJoken%>,<%=asstrRadData%>);" onunload="ajSyokuzaiWin();ajCrwWindowChk();">
<%End if%>
	<TABLE border="0" cellspacing="0" cellpadding="0" height="100%" width="100%" align="center">
	<TR><TD>
	    <%If aglngPhase = "12" And agintWorkError = 1 Then         'ﾀﾞｳﾝﾛｰﾄﾞ画面の呼出%>
		<FORM method="post" name="frmKensaku" target="_self" action="download.asp" onsubmit="return false">
		<%Elseif agintWorkError <> "" And agintWorkError <> 1 Then 'ｴﾗｰ画面の呼出%>
		<FORM method="post" name="frmKensaku" target="fraMeisai" action="meisai.asp" onsubmit="return false">
		<%Else %>
		<FORM method="post" name="frmKensaku" target="fraKensakuJouken" action="kensakujyouken.asp" onsubmit="return false">
		<%End if%>
		<TABLE width="430px" border="1" cellspacing="1" cellpadding="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
		<!--【ｾﾚｸﾄﾎﾞｯｸｽ】出力件数-->
		<TR>
			<TD nowrap align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">件数</FONT></TD>
			<TD nowrap align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<SELECT size="1" id="KensuList" name="selKensuList" style="WIDTH:45px">
				<%	
				For aglngCnt=5 To 25 Step 5
					If aglngCnt=Cint(agintKensu) Then	%>
					<option value="<%=aglngCnt%>" selected><%=aglngCnt%></option>
					<%Else%>
					<option value="<%=aglngCnt%>"><%=aglngCnt%></option>
					<%End If
				Next
				%>
				</select>件</TD>
			<TD align="left" bgcolor="<% = REFER_TABLE_FIELD %>" rowspan="7" >
				<input TYPE="button" VALUE="入力リセット" onclick="reset();afGetYoubi();afGetYoubiTo();setSort(frmKensaku.hidJoken.value,frmKensaku.hidDisp.value);">
			</td>
		</TR>
		<!--【ｾﾚｸﾄﾎﾞｯｸｽ】納品日・受注日-->
		<TR>
			<TD nowrap align="left" rowspan="2" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white"><DIV id="hidukeName"><% = apstrLblNouhinbiDate %></DIV></FONT></TD>
			<TD nowrap align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<SELECT size="1" id="selYear" name="selYear" onchange="afGetYoubi();">
				<%For xIdx = (intYear - 1) To (intYear + 1)%>
					<OPTION value="<% = xIdx %>" 
					<% If ( inthidYear <> "" And Cint(inthidYear) = xIdx ) Then
							Response.Write("selected") 
					   Elseif ( inthidYear = "" And intYear = xIdx )Then
							Response.Write("selected") 
					   End If %> ><% = xIdx %></OPTION>
				<%Next%>
				</SELECT>年
				
				<SELECT size="1" id="selMonth" name="selMonth" onchange="afGetYoubi();">
				<%For xIdx = 1 To 12%>
					<OPTION value="<% = xIdx %>" 
					<% If ( inthidMonth <> "" And Cint(inthidMonth) = xIdx ) Then 
							Response.Write("selected") 
					   Elseif ( inthidMonth = "" And intMonth = xIdx )Then
							Response.Write("selected") 
					   End If %> ><% = xIdx %></OPTION>
				<%Next%>
				</SELECT>月
				<SELECT size="1" id="selDay" name="selDay" onchange="afGetYoubi();">
				<%For xIdx = 1 To 31%>
					<OPTION value="<% = xIdx %>" 
					<% If ( inthidDay <> "" And Cint(inthidDay) = xIdx ) Then 
							Response.Write("selected") 
					   Elseif ( inthidDay = "" And intDay = xIdx ) Then 
							Response.Write("selected") 
					   End If %> ><% = xIdx %></OPTION>
				<%Next%>
				</SELECT>日
				<FONT id="Week"></FONT>&nbsp;&nbsp;～</TD>
		</TR>
		<TR>
			<TD align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<SELECT size="1" id="selYearTo" name="selYearTo" onchange="afGetYoubiTo();">
				<%For xIdx = (intYear - 1) To (intYear + 1)%>
					<OPTION value="<% = xIdx %>" 
					<% If ( inthidYearTo <> "" And Cint(inthidYearTo) = xIdx ) Then
							Response.Write("selected") 
					   Elseif ( inthidYearTo = "" And intYear = xIdx )Then
							Response.Write("selected") 
					   End If %> ><% = xIdx %></OPTION>
				<%Next%>
				</SELECT>年
				
				<SELECT size="1" id="selMonthTo" name="selMonthTo" onchange="afGetYoubiTo();">
				<%For xIdx = 1 To 12%>
					<OPTION value="<% = xIdx %>" 
					<% If ( inthidMonthTo <> "" And Cint(inthidMonthTo) = xIdx ) Then 
							Response.Write("selected") 
					   Elseif ( inthidMonthTo = "" And intMonth = xIdx )Then
							Response.Write("selected") 
					   End If %> ><% = xIdx %></OPTION>
				<%Next%>
				</SELECT>月
				<SELECT size="1" id="selDayTo" name="selDayTo" onchange="afGetYoubiTo();">
				<%For xIdx = 1 To 31%>
					<OPTION value="<% = xIdx %>" 
					<% If ( inthidDayTo <> "" And Cint(inthidDayTo) = xIdx ) Then 
							Response.Write("selected") 
					   Elseif ( inthidDayTo = "" And intDay = xIdx ) Then 
							Response.Write("selected") 
					   End If %> ><% = xIdx %></OPTION>
				<%Next%>
				</SELECT>日
				<FONT id="WeekTo"></FONT></TD>
		</TR>
		
		<!--【ﾗｼﾞｵﾎﾞﾀﾝ】出力条件-->
		<TR>
			<TD nowrap align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">出力条件&nbsp;&nbsp;&nbsp;&nbsp;</FONT></TD>
			<TD nowrap align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<label for="rdbJoken_1">
					<INPUT type="radio" name="rdbJoken" id="rdbJoken_1" value=1 <% If asstrJoken = "1" Then Response.Write("checked") End If%>
					 onclick = "frmKensaku.hidJoken.value=1;setSort(1,frmKensaku.hidDisp.value);"><% = apstrLblNouhinbiDate %>集計
				</label>
				<label for="rdbJoken_2">
					<INPUT type="radio" name="rdbJoken" id="rdbJoken_2" value=2 <% If asstrJoken = "2" Then Response.Write("checked") End If%>
					 onclick = "frmKensaku.hidJoken.value=2;setSort(2,frmKensaku.hidDisp.value);"><% = apstrLblNouhinbiDate %>単位
				</label>
			</td>
		</TR>
				
		<!--【ｾﾚｸﾄﾎﾞｯｸｽ】企業名-->
		<TR>
			<TD nowrap align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">企業名</FONT></TD>
			<TD nowrap align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<SELECT size="1" id="selKigyou" name="selKigyou" style="width:100%">
				<%For xIdx = 0 To (apintSrcKigyouCnt - 1)%>
					<OPTION value="<% = apstrSrcKigyouTbl(0, xIdx) %>"
					<% If ( strKigyouCd <> "" And Cstr(strKigyouCd) = Cstr(apstrSrcKigyouTbl(0, xIdx)) ) Then 
							Response.Write("selected")
					   End If%>				
					><% = apstrSrcKigyouTbl(1, xIdx) %></OPTION>
				<%Next%>
				</SELECT></TD>
		</TR>
		
		<!--【ﾗｼﾞｵﾎﾞﾀﾝ】出力方法-->
		<TR>
			<TD nowrap align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">出力方法</FONT></TD>
			<TD nowrap align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<label for="rdbDisp_1">
					<INPUT type="radio" name="rdbDisp" id="rdbDisp_1" value=1 <% If asstrRadData = "1" Then Response.Write("checked") End If%>
					 onclick = "frmKensaku.hidDisp.value=1;setSort(frmKensaku.hidJoken.value,1);">食材別店舗情報
				</label>
				<label for="rdbDisp_2">
					<INPUT type="radio" name="rdbDisp" id="rdbDisp_2" value=2 <% If asstrRadData = "2" Then Response.Write("checked") End If%>
					 onclick = "frmKensaku.hidDisp.value=2;setSort(frmKensaku.hidJoken.value,2);">店舗別食材情報
				</label>
				<label for="rdbDisp_3">
					<INPUT type="radio" name="rdbDisp" id="rdbDisp_3" value=3 <% If asstrRadData = "3" Then Response.Write("checked") End If%>
					 onclick = "frmKensaku.hidDisp.value=3;setSort(frmKensaku.hidJoken.value,3);">食材情報のみ
				</label>
			</TD>
		</TR>
		
		<!--【ﾗｼﾞｵﾎﾞﾀﾝ】出力順-->
		<TR>
			<TD nowrap align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">出力順</FONT></TD>
			<TD nowrap align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<label for="rdbSort_1">
					<INPUT type="radio" name="rdbSort" id="rdbSort_1" value=1 <% If asstrSort = "1" Then Response.Write("checked") End If%> ><% = apstrLblNouhinbiDate %>、店舗
				</label>
				<label for="rdbSort_2">
					<INPUT type="radio" name="rdbSort" id="rdbSort_2" value=2 <% If asstrSort = "2" Then Response.Write("checked") End If%> >店舗、<% = apstrLblNouhinbiDate %>
				</label>
				<label for="rdbSort_3">
					<INPUT type="radio" name="rdbSort" id="rdbSort_3" value=3 <% If asstrSort = "3" Then Response.Write("checked") End If%> >店舗、食材、<% = apstrLblNouhinbiDate %></TD>
				</label>
			</TD>
		</TR>
		</TABLE>
		
		<!--【引継項目】-->
			<INPUT type="hidden" name="hidSessionID"   value="<%=agstrSessionID%>">
			<INPUT type="hidden" name="hidDateTime"    value="<%=agstrDateTime%>">
			<INPUT type="hidden" name="hidSiiresakiCd" value="<%=aglngShiireCd%>">
			<INPUT type="hidden" name="hidEigyosyoCd"  value="<%=aglngEigyouCd%>">
			<INPUT type="hidden" name="hidWorkError"   value="<%=agintWorkError%>">
			<INPUT type="hidden" name="hidPhase"       value="0">
			<INPUT type="hidden" name="hidTenpoFlg"    value="0">
			
			<INPUT type="hidden" name="hidJoken"    value="<%=asstrJoken%>">
			<INPUT type="hidden" name="hidDisp"    value="<%=asstrRadData%>">
<%' Add -S- Rev 13.2.22 %>
			<INPUT type="hidden" name="hidTokusyuFlg"  value="<%=agintTokusyuFlg%>">
			<INPUT type="hidden" name="hidNouhinFlg"   value="<%=agintNouhinFlg%>">
<%' Add -E- Rev 13.2.22 %>
		
		</FORM>
	</TD></TR>
	</TABLE>
	</BODY>
	<%If aglngPhase <> "0" And aglngPhase <> "" Then%>
	<script language="JavaScript">
	<!--
		parent.fraCommand.afDisOff();
	
	//-->
	</script>
	<%End If%>
	</HTML>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
%>
	<SCRIPT Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</SCRIPT>
	<BODY onload="GotoError();"></BODY>
<%
End Sub
%>

<%
Sub asJavascript()
'************************************************************************
'*  関数名　　: Sub asJavascript() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数呼び出し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'*          　: 2010/06/07 Rev 10.6.7 検索条件の追加による修正  by 西野
'************************************************************************
%>

<SCRIPT Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//データチェック
function afChkData()
{
	//納品日・受注日 -- 日付妥当性
	<% csChkDate "document.frmKensaku.selYear","document.frmKensaku.selMonth","document.frmKensaku.selDay" %>
	<% csChkDate "document.frmKensaku.selYearTo","document.frmKensaku.selMonthTo","document.frmKensaku.selDayTo" %>
	//納品日(From,To)大小比較チェック
	<% csDatecompare "document.frmKensaku.selYear", "document.frmKensaku.selMonth", "document.frmKensaku.selDay", _
					 "document.frmKensaku.selYearTo","document.frmKensaku.selMonthTo","document.frmKensaku.selDayTo" %>
	
	return true;
}

//クッキー保存
function asjSetCookie()
{
	var rdbJokenValue
	for (i = 0; i < document.frmKensaku.rdbJoken.length; i++ ) {
		if (document.frmKensaku.rdbJoken[i].checked) {
			rdbJokenValue = document.frmKensaku.rdbJoken[i].value;
		}
	}
	csSetCookie("gjr240rdbJoken", rdbJokenValue);
	
	var rdbDispValue
	for (i = 0; i < document.frmKensaku.rdbDisp.length; i++ ) {
		if (document.frmKensaku.rdbDisp[i].checked) {
			rdbDispValue = document.frmKensaku.rdbDisp[i].value;
		}
	}
	csSetCookie("gjr240radDisp", rdbDispValue);
	
	var rdbSortValue
	for (i = 0; i < document.frmKensaku.rdbSort.length; i++ ) {
		if (document.frmKensaku.rdbSort[i].checked) {
			rdbSortValue = document.frmKensaku.rdbSort[i].value;
		}
	}
	csSetCookie("gjr240radSort", rdbSortValue);
	
	csSetCookie("gjr240selKensu",document.frmKensaku.selKensuList.value);
}

//食材情報を開く
var apSyokuzaiWin;
function asSyokuzaiWindowOpen(xSessionID,xDateTime,xrdbJoken,xrdbDisp,xrdbSort,xselKensu)
{
var url
var option
var xPrm

	xPrm ='hidSessionID=' + xSessionID +'&hidDateTime=' + xDateTime  +'&rdbJoken=' + xrdbJoken +'&rdbDisp=' + xrdbDisp +'&rdbSort=' + xrdbSort +'&selKensuList=' + xselKensu
		 	
	url = 'meisai_syokuzai.asp?' + xPrm
	option = 'width=1010,height=685,' 
	option = option + 'toolbar=no,menubar=no,scrollbar=yes,directories=no'
	option = option + 'status=no,location=no,resizable=yes'
	
	apCrwWin = window.open(url,'DownloadWin',option)
}
	
//食材情報を閉じる
function ajSyokuzaiWin()
{
	if (apSyokuzaiWin==null||apSyokuzaiWin==""){
		return true;	}
	if (apSyokuzaiWin.closed){
		return true;
	}else{
		apSyokuzaiWin.close();}
}
	
//ﾌﾟﾚﾋﾞｭｰｳｨﾝﾄﾞｳを閉じる
var apCrwWin;
function ajCrwWindowChk()
{
	if (apCrwWin==null){
		return true;	}
	if (apCrwWin.closed){
		return true;
	}else{
		apCrwWin.close();}
}

//曜日のｾｯﾄ
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.selYear","document.frmKensaku.selMonth","document.frmKensaku.selDay","Week" %>
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.selYearTo","document.frmKensaku.selMonthTo","document.frmKensaku.selDayTo","WeekTo" %>
	return true;
}

//出力条件・出力方法による出力順制御
function setSort(jokenflg,dispflg)
{
var setFlg = false
var checkFlg = false
	
	//出力条件=納品日集計 または　出力方法=食材情報のみの場合　出力順制御不可
	if ((jokenflg==1)||(dispflg==3)){
		for (i = 0; i < document.frmKensaku.rdbSort.length; i++ ) {
			document.frmKensaku.rdbSort[i].disabled = true;
			document.frmKensaku.rdbSort[i].checked = false;}
		setFlg=true;}

	//出力方法=食材別店舗情報の場合　出力順の店舗食材納品日選択不可
	if ((setFlg==false)&&(jokenflg=1)&&(dispflg==1)){
			document.frmKensaku.rdbSort[0].disabled = false;
			document.frmKensaku.rdbSort[1].disabled = false;
			document.frmKensaku.rdbSort[2].disabled = true;
			document.frmKensaku.rdbSort[2].checked = false;
			//出力順にチェックが1つもない場合は、納品日店舗を選択
			for (i = 0; i < document.frmKensaku.rdbSort.length-1; i++ ) {
				if (document.frmKensaku.rdbSort[i].checked==true){
				checkFlg = true;}}
			if (checkFlg == false){document.frmKensaku.rdbSort[0].checked = true;}
			setFlg=true;}
	
	//制御無しの場合
	if (setFlg==false){
		for (i = 0; i < document.frmKensaku.rdbSort.length; i++ ) {
		document.frmKensaku.rdbSort[i].disabled = false;}
		//出力順にチェックが1つもない場合は、納品日店舗を選択
		for (i = 0; i < document.frmKensaku.rdbSort.length; i++ ) {
			if (document.frmKensaku.rdbSort[i].checked==true){
			checkFlg = true;}}
		if (checkFlg == false){document.frmKensaku.rdbSort[0].checked = true;}}
		
}

//-->
</SCRIPT>

<%
End Sub
%>

<%
Sub asJavascript2()
'************************************************************************
'*  関数名　　: Sub asJavascript2() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数呼び出し(ﾌﾟﾚﾋﾞｭｰ画面の呼出)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
%>

<SCRIPT Language="JavaScript">
<!--

function asCrwWindowOpen()
{
var url
var option
var xPrm
		 
	xPrm ='hidPage=' + csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime')
		 + '&hidSessionID=' + '<%=agstrSessionID%>' +'&hidDateTime=' + '<%=agstrDateTime%>' + '&rdbJoken=' + '<%=asstrJoken%>'
		 + '&rdbDisp=' + '<%=asstrRadData%>' + '&rdbSort=' + '<%=asstrSort%>' + '&hidOrigin=' + 0 +'&hidKigyouCd=' + <%=aglngKigyouCd%>

	url = 'crw.asp?' + xPrm
	option = 'width=1010,height=685,' 
	option = option + 'toolbar=no,menubar=no,scrollbar=yes,directories=no'
	option = option + 'status=no,location=no,resizable=yes'
	apCrwWin = window.open(url,'CrwWin',option)
}

//-->
</SCRIPT>

<%
End Sub
%>