<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名		: kensakujyouken.asp
'*  機能概要		: 検索条件画面を表示
'*  備考			:
'*  更新履歴		: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'*					: 2010/06/07 Rev 10.6.7 検索条件の追加による修正 by 西野
'*					: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*					: Rev 13.2.22 納品先追加対応(広島駅弁当) by 福岡
'*                  : Rev 15.1.29 サーバー移行対応 by 山村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</HEAD>

<%	
	'変数宣言
	Dim agstrSessionID          'SESSIONID
	Dim agstrDateTime           '引継日時
	Dim aglngShiireCd		    '仕入先ｺｰﾄﾞ
	Dim aglngEigyouCd		    '営業所ｺｰﾄﾞ
	Dim aglngKigyouCd		    '企業ｺｰﾄﾞ
	Dim agstrKigyouNm		    '企業名称
	Dim aglngTenpoCd            '店舗ｺｰﾄﾞ
	Dim agstrNouhinbi           '納品日From
	Dim agstrNouhinbiTo         '納品日To 
	Dim asstrJoken              '出力条件(1;納品日集計2;納品日単位) 
	Dim asstrRadData			'出力方法(1;食材別2;店舗別3;食材単位)
	Dim asstrSort               '出力順(1;納品日店舗2;店舗納品日3;店舗食材納品日)
	Dim agintHyojiKensu         '表示件数(企業一覧)
	Dim aglngPhase              '処理ﾌｪｰｽﾞ(0;初期値1;店舗情報表示10;明細画面表示11;ﾌﾟﾚﾋﾞｭｰ画面表示12;ﾀﾞｳﾝﾛｰﾄﾞ画面表示)
	Dim apintTenpoFlg           '店舗ﾌﾗｸﾞ(1のとき店舗用明細画面の表示)
	Dim agintWorkError			'ﾜｰｸﾃｰﾌﾞﾙ作成ｴﾗｰｺｰﾄﾞ
	Dim aglngCd                 'Meisai.aspのCheck値保存用(企業ｺｰﾄﾞ/店舗ｺｰﾄﾞ)
	Dim aglngFlg                'Meisai.aspのCheck値保存用(1;ﾁｪｯｸあり)
	Dim aglngSelectKigyouCd		'選択企業ｺｰﾄﾞ
	Dim aglngSelectTenpoCd      '選択店舗ｺｰﾄﾞ
	'検索用ﾃｰﾌﾞﾙ
	Dim apstrDataTbl()		    '企業/店舗ﾃｰﾌﾞﾙ
	Dim apintDatauCnt		    '企業/店舗ﾃｰﾌﾞﾙ取得数
	'Cookie値
	Dim aglngCnt                'カウンタ
	Dim agintHyojiKensu2        '表示件数(食材一覧)
	'定数
	Const COL_CD     = 0        '企業ｺｰﾄﾞ/店舗ｺｰﾄﾞ
	
	Dim apstrLblNouhinbiDate	'納品日ラベル

' Add -S- Rev 13.2.22
	Dim agintTokusyuFlg			'食材特殊フォーマット使用フラグ (0:使用しない/1:使用する)
	Dim agintNouhinFlg			'納品先使用フラグ               (0:使用しない/1:使用する)
' Add -E- Rev 13.2.22
	
	'クッキー値操作JavaScriptを作成
	Call csGetCookie
	Call csSetCookie
	
	'ﾒｲﾝ
	Call asMain

Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not(cfConnectDatabase) Then 
		Call asTransErrorMsg(99)
		Exit Sub
	End If
			
	'ﾌｨｰﾙﾄﾞ設定
	aglngShiireCd   = Request("hidSiiresakiCd")     '仕入先ｺｰﾄﾞ
	aglngEigyouCd   = Request("hidEigyosyoCd")      '営業所ｺｰﾄﾞ
	agintHyojiKensu = Request("selKensuList")       '表示件数(企業一覧)
	asstrJoken      = Request("rdbJoken")           '出力条件 
	asstrRadData    = Request("rdbDisp")            '出力方法
	asstrSort       = Request("rdbSort")            '出力順 
	apintTenpoFlg   = Request("hidTenpoFlg")        '店舗ﾌﾗｸﾞ
	aglngPhase      = Request("hidPhase")           '処理ﾌｪｰｽﾞ

	If aglngPhase = "0" Then
		aglngKigyouCd = Request("selKigyou")        '企業ｺｰﾄﾞ
		agstrNouhinbi = Request("selYear") & "/" & Right(("0" & Request("selMonth")), 2) & "/" & Right(("0" & Request("selDay")), 2)         '納品日From
		agstrNouhinbiTo = Request("selYearTo") & "/" & Right(("0" & Request("selMonthTo")), 2) & "/" & Right(("0" & Request("selDayTo")), 2) '納品日To 
		'表示件数/Cookie値取得
		agintHyojiKensu2 = Request.Cookies("gjr240selHyoujiKensu")
		If agintHyojiKensu2 = "" Then
			agintHyojiKensu2 = "5"
		End If
	Else	
		aglngKigyouCd    = Request("hidKigyouCd")   '企業ｺｰﾄﾞ
		agstrKigyouNm    = Request("hidKigyouNm")   '企業名称
		agstrNouhinbi    = Request("hidNouhinbi")   '納品日From
		agstrNouhinbiTo  = Request("hidNouhinbiTo") '納品日To 
		agintHyojiKensu2 = Request("selKensuList2") '表示件数(食材一覧)
	End If

	'ｺﾏﾝﾄﾞ実行時ﾜｰｸﾃｰﾌﾞﾙ作成
	If aglngPhase = "10" Or aglngPhase = "11" Or aglngPhase = "12" Then
		
		agintWorkError = 1                          'ﾜｰｸﾃｰﾌﾞﾙ作成ｴﾗｰｺｰﾄﾞ初期値
		agstrSessionID = Session.SessionID	        'SESSIONID
		agstrDateTime	= cfSetDatetime		        '引継現在日時
		'選択企業・選択店舗のｾｯﾄ
		Call afSetCd()
' Add -S- Rev 13.2.22
		' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
		' ダウンロード時のみ、M_発注基本より項目の出力判断を行う
		' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
		If aglngPhase = 12 Then
			' M_発注基本の取得
			If afGetHKihonData(aglngSelectKigyouCd, aglngEigyouCd, agintTokusyuFlg, agintNouhinFlg) = False Then
				Call asTransErrorMsg(999)
				Exit Sub
			End If
		End If
' Add -E- Rev 13.2.22
		'ﾜｰｸﾃﾞｰﾀ作成
' Upd -S- Rev 13.2.22
'		If afInsData(agstrSessionID,agstrDateTime,agstrNouhinbi,agstrNouhinbiTo,aglngShiireCd,aglngEigyouCd,aglngSelectKigyouCd,aglngSelectTenpoCd,agintWorkError) = False Then
		If afInsData(agstrSessionID,agstrDateTime,agstrNouhinbi,agstrNouhinbiTo,aglngShiireCd,aglngEigyouCd,aglngSelectKigyouCd,aglngSelectTenpoCd,agintTokusyuFlg,agintNouhinFlg,agintWorkError) = False Then
' Upd -E- Rev 13.2.22
		   Call asTransErrorMsg(999)
		   Exit Sub
		End If
		'javascript書出
		Call asJavascript2()
	
	End If
	
	Select Case apintTenpoFlg
	Case "1"
		'店舗ﾃﾞｰﾀ取得
		If afGetTenpoData() = False Then
			Exit Sub
		End If
	Case Else
		'企業ﾃﾞｰﾀ取得
		If afGetKigyouData() = False Then
			Exit Sub
		End If
	End Select
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate() Then
		Exit Sub
	End If
	
	'画面表示
	Call asEditHTML
	
	'javascript書出
	Call asJavascript()
	
	'データベース接続解除
	Call cfCloseDatabase

End Sub
%>

<%
Sub afSetCd()
'************************************************************************
'*  関数名　　: Sub afSetCd() 
'*  版数　　　: 001
'*  機能概要　: 明細画面で選択したｺｰﾄﾞを企業ｺｰﾄﾞ・店舗ｺｰﾄﾞとしてｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
Dim aglngSelectCd
Dim xIdx		   'ﾙｰﾌﾟｶｳﾝﾀ
Dim xFirstFlg 
On Error Resume Next

	aglngCd = Split(Request("hidCd"),",")
	aglngFlg = Split(Request("hidChkFlg"),",")
	xFirstflg = 0
	
	For xIdx = 0 To Ubound(aglngCd,1)
		If Trim(aglngFlg(xIdx)) = "1" then
		    If xFirstFlg = 0 Then
				aglngSelectCd = aglngCd(xIdx)
				xFirstFlg = 1
			Else
				aglngSelectCd = aglngSelectCd & "," & Trim(aglngCd(xIdx))
			End If
		End if
	Next
	
	'店舗ﾌﾗｸﾞ1のときは店舗一覧より遷移 0のときは企業一覧より遷移
	If apintTenpoFlg = "1" Then 
		aglngSelectKigyouCd = aglngKigyouCd  '企業ｺｰﾄﾞ
		aglngSelectTenpoCd = aglngSelectCd   '店舗ｺｰﾄﾞ
	Else
		aglngSelectKigyouCd = aglngSelectCd  '企業ｺｰﾄﾞ
	End If

End Sub
%>

<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  版数　　　: 001
'*  機能概要　: 店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする        by 北原
'*  更新履歴　: 2010/06/07 Rev 10.6.7 納品日条件を期間に変更 by 西野
'************************************************************************
Dim agstrResultFlg
On Error Resume Next
	
	afGetTenpoData = False
		
	'店舗ﾃﾞｰﾀ取得
	'SQL文作成
	xStr = " "
	xStr = xStr & "SELECT DISTINCT 発注店舗CD "
	xStr = xStr & "FROM "
    xStr = xStr & "( "
	xStr = xStr & "		SELECT "
	xStr = xStr & "				DISTINCT H_発注F.店舗CD AS 発注店舗CD "
	xStr = xStr & "		FROM  H_発注F "
	xStr = xStr & "		WHERE "
	xStr = xStr & "				納品日 >= '" & agstrNouhinbi & "' AND "
	xStr = xStr & "				納品日 <= '" & agstrNouhinbiTo & "' AND "
	xStr = xStr & "				H_発注F.企業CD=" & aglngKigyouCd & " AND "
	xStr = xStr & "				仕入先CD=" & aglngShiireCd & " AND "
	xStr = xStr & "				営業所CD=" & aglngEigyouCd & " AND "
	xStr = xStr & "				発注締フラグ=0 AND "
	xStr = xStr & "				発注数量<>0 "
	xStr = xStr & "		UNION ALL "
	xStr = xStr & "		SELECT "
	xStr = xStr & "				DISTINCT H_発注予定F.店舗CD AS 発注店舗CD "
	xStr = xStr & "		FROM  H_発注予定F " 
	xStr = xStr & "		WHERE "
	xStr = xStr & "				納品日 >= '" & agstrNouhinbi & "' AND "
	xStr = xStr & "				納品日 <= '" & agstrNouhinbiTo & "' AND "
	xStr = xStr & "				H_発注予定F.企業CD=" & aglngKigyouCd & " AND "
	xStr = xStr & "				仕入先CD=" & aglngShiireCd & " AND "
	xStr = xStr & "				営業所CD=" & aglngEigyouCd & " AND "
	xStr = xStr & "				発注日='' AND "
	xStr = xStr & "				発注予定数量<>0 "
	xStr = xStr & ")発注F "
	'[表示順]
	xStr = xStr & " ORDER BY 発注店舗CD"
	
	agstrResultFlg = cfMkArraySearchData(xStr, apintDatauCnt, apstrDataTbl, False)
	Select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		Call asTransErrorMsg(0)
		Exit Function
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afGetTenpoData(kensakujyouken.asp):" & err.Description & "【SQL】" & xStr, "Error","gjr240")
		Call asTransErrorMsg(999)
		Exit Function	
	End Select
	
	afGetTenpoData = True

End Function
%>

<%
Function afGetKigyouData()
'************************************************************************
'*  関数名　　: Function afGetKigyouData() 
'*  版数　　　: 001
'*  機能概要　: 企業ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
Dim agstrResultFlg
On Error Resume Next
	
	afGetKigyouData = False
		
	'企業ﾃﾞｰﾀ取得
	'**選択なしのときは全企業を取得**
	If aglngKigyouCd = "0" Then
		
		xStr = afGetSqlSelectKigyouList(aglngShiireCd, aglngEigyouCd,0)
		agstrResultFlg = cfMkArraySearchData(xStr, apintDatauCnt, apstrDataTbl, False)
		Select case agstrResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'ﾃﾞｰﾀ無し処理
			Call asTransErrorMsg(0)
			Exit Function
		Case SQL_NG
		'Dbｴﾗｰ時処理
			Call csOutputLogTxt(err.number, "afGetKigyouData(kensakujyouken.asp):" & err.Description & "【SQL】" & xStr, "Error","gjr240")
			Call asTransErrorMsg(999)
			Exit Function	
		End Select
	
	Else
	
	'**企業が選択されているときは選択企業をｾｯﾄ**
		apintDatauCnt = 1
		Redim apstrDataTbl(0,0)
		apstrDataTbl(0,0) = aglngKigyouCd
	
	End If
	
	afGetKigyouData = True

End Function

Function afGetLblNouhinbiDate()
'************************************************************************
'*  関数名		: Function afGetLblNouhinbiDate()
'*  機能概要	: 納品日ラベル取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*	更新履歴	: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : Rev 15.1.29 サーバー移行対応 by 山村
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
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(kensakujyouken.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Call asTransErrorMsg(999)
			Exit Function
		Case SQL_DATA_NONE
			apstrLblNouhinbiDate = "納品日"
		Case SQL_SUCCESS
			apstrLblNouhinbiDate = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML()
'*  版数　　　: 001
'*  機能概要　: 検索HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'*			  : 2010/06/07 Rev 10.6.7 検索条件の追加による修正 by 西野
'************************************************************************
Dim xIdx		'ﾙｰﾌﾟｶｳﾝﾀ
%>

<%If aglngPhase = "10" And agintWorkError =1 Then       '食材明細画面の呼出%>
	<BODY onload="parent.fraKensaku.ajSyokuzaiWin();parent.fraKensaku.asSyokuzaiWindowOpen('<%=agstrSessionID%>','<%=agstrDateTime%>','<%=asstrJoken%>','<%=asstrRadData%>','<%=asstrSort%>',<%=agintHyojiKensu2%>)">
<%Elseif aglngPhase = "11" And agintWorkError =1 Then   'ﾌﾟﾚﾋﾞｭｰ画面の呼出%>
	<BODY onload="asCrwWindowOpen();parent.fraKensaku.setSort(<%=asstrJoken%>,<%=asstrRadData%>);" >
<%Else%>
	<BODY onload="frmKensakujyoken.submit();">
<%End if%>

	<TABLE border="0" cellspacing="0" cellpadding="0" height="100%" width="100%" align="center">
	<TR><TD>

	<%If aglngPhase = "12" And agintWorkError = 1 Then%>
		<FORM method="post" name="frmKensakujyoken" target="_self" action="download.asp" onsubmit="return false">
	<%Else%>
		<FORM method="post" name="frmKensakujyoken" target="fraMeisai" action="meisai.asp" onsubmit="return false">
	<%End If %>	
		<TABLE width="430px" align="center">
		<!--【ﾎﾞﾀﾝ】明細表示/ﾌﾟﾚﾋﾞｭｰ/ﾀﾞｳﾝﾛｰﾄﾞ-->
		<TR>
			<TD align="center">
			<INPUT type="button" value="明細表示" name="btnMeisaiHyoji" style="WIDTH:75px;HEIGHT:20px;background-color:gold;" onclick="if(fnChkSelect(<%= apintTenpoFlg%>)){afExecute(10);}">
			<INPUT type="button" value="プレビュー" name="btnPreview" style="WIDTH:75px;HEIGHT:20px;background-color:gold;" onclick="if(fnChkSelect(<%= apintTenpoFlg%>)){afExecute(11);}">
			<INPUT type="button" value="ダウンロード" name="btnDownload" style="WIDTH:75px;HEIGHT:20px;background-color:gold;" onclick="if(fnChkSelect(<%= apintTenpoFlg%>)){afExecute(12);}"></TD>
		</TR>
		</TABLE>	
		<TABLE width="430px" border="1" cellspacing="1" cellpadding="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
		
		<!--【ｾﾚｸﾄﾎﾞｯｸｽ】出力件数-->
		<TR>
			<TD align="left" bgcolor="<% = REFER_TABLE_TITLE %>" width="80px">
				<FONT color="white">件数</FONT></TD>
			<TD align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<SELECT size="1" id="HyoujiKensuList" name="selKensuList2" style="WIDTH:45px">
				<%	
				For aglngCnt=5 To 25 Step 5
					If aglngCnt=Cint(agintHyojiKensu2) Then	%>
					<option value="<%=aglngCnt%>" selected><%=aglngCnt%></option>
					<%Else%>
					<option value="<%=aglngCnt%>"><%=aglngCnt%></option>
					<%End If
				Next
				If 50=Cint(agintHyojiKensu2) Then	%>
					<option value="50" selected>50</option>
			  <%Else%>
					<option value="50">50</option>
			  <%End If	
			    If 100=Cint(agintHyojiKensu2) Then %>
					<option value=100 selected>100</option>
			  <%Else%>
					<option value="100">100</option>
			  <%End If%>	
				</select>件</TD>
		</TR>
		
		<!--【ﾗﾍﾞﾙ】出力方法-->
		<TR height="21px">
			<TD align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">出力方法</FONT></TD>
			<TD align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<% If asstrRadData = "1" Then%>食材別店舗情報<% End If%>
				<% If asstrRadData = "2" Then%>店舗別食材情報<% End If%>
				<% If asstrRadData = "3" Then%>食材情報のみ<% End If%></TD>
		</TR>
		
		<!--【ﾗﾍﾞﾙ】出力順-->
		<% if asstrSort <> "" then %>
		<TR height="21px">
			<TD align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">出力順</FONT></TD>
			<TD align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<% If asstrSort = "1" Then%><% = apstrLblNouhinbiDate %>、店舗<% End If%>
				<% If asstrSort = "2" Then%>店舗、<% = apstrLblNouhinbiDate %><% End If%>
				<% If asstrSort = "3" Then%>店舗、食材、<% = apstrLblNouhinbiDate %><% End If%></TD>
		</TR>
		<% end if%>
		
		</TABLE>
		
		<!--【引継項目】選択企業CD,選択店舗CD-->
		<% For xIdx = 0 To Ubound(apstrDataTbl,2)%>
			<input type="hidden" name="hidCd" value="<%=apstrDataTbl(COL_CD,xIdx)%>">
			<%If aglngPhase = "10" Or aglngPhase = "11" Or aglngPhase = "12" Then%>
			<input type="hidden" name="hidChkFlg" value="<%=Trim(aglngFlg(xIdx))%>">
			<%Else%>
			<input type="hidden" name="hidChkFlg">
			<%End If%>
		<%Next%>
		<INPUT type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
		<INPUT type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
		<INPUT type="hidden" name="hidSiiresakiCd" value="<%=aglngShiireCd%>">
		<INPUT type="hidden" name="hidEigyosyoCd" value="<%=aglngEigyouCd%>">
		<INPUT type="hidden" name="hidKigyouCd" value="<%=aglngKigyouCd%>">
		<INPUT type="hidden" name="hidKigyouNm" value="<%=agstrKigyouNm%>">
		<INPUT type="hidden" name="hidNouhinbi" value="<%=agstrNouhinbi%>">	
		<INPUT type="hidden" name="hidNouhinbiTo" value="<%=agstrNouhinbiTo%>">
		<INPUT type="hidden" name="selKensuList" value="<%=agintHyojiKensu%>">
		<INPUT type="hidden" name="hidPhase" value="<%=aglngPhase%>">
		<INPUT type="hidden" name="rdbJoken" value="<%=asstrJoken%>">
		<INPUT type="hidden" name="rdbDisp" value="<%=asstrRadData%>">
		<INPUT type="hidden" name="rdbSort" value="<%=asstrSort%>">
		<INPUT type="hidden" name="hidTenpoFlg" value="<%=apintTenpoFlg%>">
<%' Add -S- Rev 13.2.22 %>
		<INPUT type="hidden" name="hidTokusyuFlg" value="<%=agintTokusyuFlg%>">
		<INPUT type="hidden" name="hidNouhinFlg"  value="<%=agintNouhinFlg%>">
<%' Add -E- Rev 13.2.22 %>
		</FORM>
	
	</TD></TR>
	</TABLE>
	</BODY>
	<script language="JavaScript">
	<!--
		
		parent.fraCommand.afDisOff();
			  
	//-->
	</script>
	</HTML>
<%
End Sub
%>

<%
Sub asTransErrorMsg(agintErrorCd)
'************************************************************************
'*  関数名      : asTransErrorMsg()
'*  版数        : 001
'*  機能概要    : ｴﾗｰﾒｯｾｰｼﾞをmeisai.aspに表示
'*  引数        : メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
%>	
<BODY onload="frmKensakujyoken.submit();">
	<FORM method="post" name="frmKensakujyoken" target="fraMeisai" action="meisai.asp" onsubmit="return false">
	<TABLE border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<INPUT type="hidden" name="hidWorkError" value="<%=agintErrorCd%>">
	</TABLE>
	</FORM>
</BODY>
<!-- Err.Number : <% =Err.Number %> -->
<!-- Err.Description : <% =Err.Description %> -->
</HTML>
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
'************************************************************************
%>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//クッキー保存
function asjSetCookie()
{	
	csSetCookie("gjr240selHyoujiKensu", document.frmKensakujyoken.selKensuList2.value);
}

//ｺﾏﾝﾄﾞﾎﾞﾀﾝ押下時処理
function afExecute(xPhase){
	
	//ｸｯｷｰ保存
	asjSetCookie();
	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ制御
	parent.fraCommand.afDisOn();
	afDisOn();
	//ﾌﾟﾚﾋﾞｭｰ画面の表示
	frmKensakujyoken.action='kensakujyouken.asp';
	frmKensakujyoken.target='_self';
	switch(xPhase) {
	case 10:
		frmKensakujyoken.hidPhase.value='10';
		break;
	case 11:
		frmKensakujyoken.hidPhase.value='11';
		break;
	case 12:
		frmKensakujyoken.hidPhase.value='12';
		break;
	}
	frmKensakujyoken.submit();
}

//明細・ﾌﾟﾚﾋﾞｭｰ・ﾀﾞｳﾝﾛｰﾄﾞﾎﾞﾀﾝDisabled制御
function afDisOn(){

	frmKensakujyoken.btnMeisaiHyoji.disabled=true;
	frmKensakujyoken.btnPreview.disabled=true;
	frmKensakujyoken.btnDownload.disabled=true;
	
}

//明細・ﾌﾟﾚﾋﾞｭｰ・ﾀﾞｳﾝﾛｰﾄﾞﾎﾞﾀﾝDisabled解除
function afDisOff(){

	frmKensakujyoken.btnMeisaiHyoji.disabled=false;
	frmKensakujyoken.btnPreview.disabled=false;
	frmKensakujyoken.btnDownload.disabled=false;
	
}

//チェックボックス設定
function fnChkSelect(xTenpoFlg)
{
	if (<% = ubound(apstrDataTbl,2) + 1%>==1){
		for (i2=0;i2< <% =ubound(apstrDataTbl,2) + 1%>;i2++){
			if (parent.fraKensakuJouken.document.frmKensakujyoken.hidChkFlg.value==1){
				return true;
			}
		}
		if (xTenpoFlg == 0){
			alert("1つ以上企業を選択して下さい");
		}else{
			alert("1つ以上店舗を選択して下さい");}
		return false;
	}else{
		for (i2=0;i2< <% =ubound(apstrDataTbl,2) + 1%>;i2++){
			if (parent.fraKensakuJouken.document.frmKensakujyoken.hidChkFlg[i2].value==1){
				return true;
			}
		}
		if (xTenpoFlg == 0){
			alert("1つ以上企業を選択して下さい");
		}else{
			alert("1つ以上店舗を選択して下さい");}
		return false;
	}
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
		 +'&hidSessionID=' + '<%=agstrSessionID%>' +'&hidDateTime=' + '<%=agstrDateTime%>' + '&rdbJoken=' + '<%=asstrJoken%>' 
		 +'&rdbDisp=' + '<%=asstrRadData%>' + '&rdbSort=' + '<%=asstrSort%>' + '&hidOrigin=' + 1 +'&hidKigyouCd=' + <%=aglngKigyouCd%>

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