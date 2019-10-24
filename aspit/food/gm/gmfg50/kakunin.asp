<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｸｰﾎﾟﾝﾏｽﾀ確認画面の表示
'*  備考　　　　　:
'*  更新履歴　	  : 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintPhase					'ﾌｪｰｽﾞ
	Dim aglngCouponCd				'ｸｰﾎﾟﾝ番号
	Dim agstrCouponNm   			'ｸｰﾎﾟﾝ名称
	Dim agintSetteiTaisyo			'設定対象区分
	Dim aglngTaisyoCd               '設定対象CD
	Dim agintCouponKbn				'ｸｰﾎﾟﾝ区分
	Dim aglngCouponDet				'ｸｰﾎﾟﾝ内容
	Dim agintTirasiCoop				'ﾁﾗｼ連携
	Dim aglngSikibetuCd             '識別番号
	Dim agintYear_S					'開始日付(年)
	Dim agintMonth_S				'開始日付(月)
	Dim agintDate_S					'開始日付(日)
	Dim agintYear_E					'終了日付(年)
	Dim agintMonth_E				'終了日付(月)
	Dim agintDate_E					'終了日付(日)
	Dim apstrFromDate               '開始日付年月日
	Dim apstrToDate                 '終了日付年月日
    Dim agintCouponObj              'ｸｰﾎﾟﾝ対象
    Dim agintTopping                'ﾄｯﾋﾟﾝｸﾞ適用
    Dim aglngOrder                  '優先順位
    Dim aglngKigyoCd                'ﾛｸﾞｲﾝ企業CD
    Dim agstrButtonname			    'ﾌｫｰﾑﾎﾞﾀﾝ名(value)	
	Dim aglngTotalTaisyoData        '設定対象ﾃﾞｰﾀ数
    Dim agstrGetTaisyoData()        '設定対象ﾃﾞｰﾀ（配列）
    Dim aglngTotalCouponData        'ｸｰﾎﾟﾝﾃﾞｰﾀ数
	Dim agstrGetCouponData()        'ｸｰﾎﾟﾝﾃﾞｰﾀ（配列）
	Dim aglngTotalTirasiData		'ﾁﾗｼﾃﾞｰﾀﾚｺｰﾄﾞ数
	Dim agstrGetTirasiData()		'ﾁﾗｼﾃﾞｰﾀ（配列）
	
	'ﾒｲﾝ
	Call asMain
	
Sub asMain()
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not(cfConnectDatabase) Then 
		Call asDisplayMsg(99)
		Exit Sub
	End If
	
	'ﾌｨｰﾙﾄﾞ設定
	agintPhase         = request("hidPhase")
	aglngCouponCd      = Request("hidCouponCd")				'ｸｰﾎﾟﾝ番号
	agstrCouponNm      = Request("txtCouponNm")				'ｸｰﾎﾟﾝ名称
	agintSetteiTaisyo  = Request("hidSetteiTaisyo")     	'設定対象
	aglngTaisyoCd      = Request("selTaisyo")		        '設定対象CD
	agintCouponKbn     = Request("hidCouponKbn")		    'ｸｰﾎﾟﾝ区分
	aglngCouponDet     = Request("txtCouponDet")		    'ｸｰﾎﾟﾝ内容
	agintTirasiCoop    = Left(Request("hidTirasiCoop"),1)   'ﾁﾗｼ連携
	aglngSikibetuCd    = Request("txtSikibetuCd")           '識別番号
	agintYear_S        = Request("txtYear_S")               '開始日付(年)
	agintMonth_S	   = Request("selMonth_S")              '開始日付(月)
	agintDate_S		   = Request("selDate_S")               '開始日付(日)
	agintYear_E		   = Request("txtYear_E")               '終了日付(年)
	agintMonth_E	   = Request("selMonth_E")              '終了日付(月)
	agintDate_E		   = Request("selDate_E")               '終了日付(日)
	agintCouponObj     = Request("hidCouponObj")		    'ｸｰﾎﾟﾝ対象
	agintTopping       = Left(Request("hidTopping"),1)      'ﾄｯﾋﾟﾝｸﾞ適用
	aglngOrder         = Request("txtOrder")		        '優先順位
	aglngKigyoCd       = Session("wk_ComCD")				'ﾛｸﾞｲﾝ企業CD
	
	If agintYear_S <> "" Then
		apstrFromDate=request("txtYear_S") & "年" & request("selMonth_S") & "月" & request("selDate_S") & "日 ～"
	end if
	If agintYear_E <> "" Then
		apstrToDate=request("txtYear_E") & "年" & request("selMonth_E") & "月" & request("selDate_E") & "日"
	End If
			
	Select Case agintSetteiTaisyo
	Case 0
		'選択業態ﾃﾞｰﾀ取得
		If afGetGyoutaiData() = False Then
			Exit Sub
		End If
	Case 1
		'選択店舗ﾃﾞｰﾀ取得
		If afGetTenpoData() = False Then
			Exit Sub
		End If	
	End Select
	
	'販促ﾁﾗｼ名称ﾃﾞｰﾀ取得
	If agintTirasiCoop = 1 Then
		If afGetTirasiData() = False Then
			Exit Sub
		End If	
	End If
	
	'使用可能販促ﾁﾗｼﾁｪｯｸ
	If agintPhase <> 13 And agintTirasiCoop = 1 Then
		If afCheckTirasi() = False Then
			Exit Sub
		End If
	End If

	Select Case agintPhase
	Case 11
	'登録
		'ﾃﾞｰﾀﾁｪｯｸ
		If afTourokuChk() = False Then Exit Sub
		%>
		<BODY>
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="580px">
			<TR align="center">
				<TD align="center">
				<P><CENTER><FONT color="red"><STRONG>以下の内容を登録しますか？</STRONG></FONT></CENTER>
		<%
		agstrButtonname = "登録"
		Call asEdithtml
	Case 12
	'更新
		'ﾃﾞｰﾀﾁｪｯｸ
		If Not afDeleteChk Then Exit Sub
		%>
		<BODY>
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="580px">
			<TR align="center">
				<TD align="center">
				<P><CENTER><FONT color="red"><STRONG>以下の内容で更新しますか？</STRONG></FONT></CENTER>
		<%
		agstrButtonname = "更新"
		Call asEdithtml
	Case 13
	'削除
		'ﾃﾞｰﾀﾁｪｯｸ
		If Not afDeleteChk Then Exit Sub
		%>
		<BODY>
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="580px">
			<TR align="center">
				<TD align="center">
				<P><CENTER><FONT color="red"><STRONG>以下の内容を削除しますか？</STRONG></FONT></CENTER>
		<%
		agstrButtonname = "削除"
		Call asEdithtml

	End select
	
	'ﾃﾞｰﾀｰﾍﾞｰｽ接続解除
	Call cfCloseDatabase

End sub
%>

<%
Function afGetGyoutaiData()
'************************************************************************
'*  関数名　　: Function afGetGyoutaiData()
'*  版数　　　: 001
'*  機能概要　: 選択業態ﾃﾞｰﾀを取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
On Error Resume Next

	afGetGyoutaiData = false

	xStr = "		SELECT "
	xStr = xStr & "		M_業態.業態CD, M_業態.業態名称 "
	xStr = xStr & " FROM "
	xStr = xStr & "		M_業態 "
	If agintPhase = 13 Then
	xStr = xStr & "	INNER JOIN "
	xStr = xStr & "		(SELECT 企業CD,業態CD FROM M_ｸｰﾎﾟﾝ WHERE 企業CD=" & aglngKigyoCd & " AND ｸｰﾎﾟﾝ番号=" & aglngCouponCd & ") "
	xStr = xStr & "		M_ｸｰﾎﾟﾝ ON "
	xStr = xStr & "		M_業態.企業CD=M_ｸｰﾎﾟﾝ.企業CD AND M_業態.業態CD=M_ｸｰﾎﾟﾝ.業態CD "
	End If
	xStr = xStr & " WHERE "
	xStr = xStr & "		M_業態.企業CD=" & aglngKigyoCd 
	If agintPhase <> 13 And aglngTaisyoCd <> "" Then
	xStr = xStr & "		AND M_業態.業態CD IN (" & aglngTaisyoCd & ") " 
	End If
	xStr = xStr & " ORDER BY M_業態.業態CD"
	Select case cfMkArraySearchData(xStr, aglngTotalTaisyoData,agstrGetTaisyoData, False)
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		Call asDisplayMsgReturn(1)
		Exit Function
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afGetGyoutaiData(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
		Call asDisplayMsg(999)
		Exit Function	
	End Select

	afGetGyoutaiData = True

End Function
%>

<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData()
'*  版数　　　: 001
'*  機能概要　: 選択店舗ﾃﾞｰﾀを取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
On Error Resume Next

	afGetTenpoData = false

	xStr = "		SELECT "
	xStr = xStr & "		M_店舗.店舗CD, M_店舗.店舗名称 "
	xStr = xStr & " FROM "
	xStr = xStr & "		M_店舗 "
	If agintPhase = 13 Then
	xStr = xStr & "	INNER JOIN "
	xStr = xStr & "		(SELECT 企業CD,店舗CD FROM M_ｸｰﾎﾟﾝ WHERE 企業CD=" & aglngKigyoCd & " AND ｸｰﾎﾟﾝ番号=" & aglngCouponCd & ") "
	xStr = xStr & "		M_ｸｰﾎﾟﾝ ON "
	xStr = xStr & "		M_店舗.企業CD=M_ｸｰﾎﾟﾝ.企業CD AND M_店舗.店舗CD=M_ｸｰﾎﾟﾝ.店舗CD "
	End If	
	xStr = xStr & " WHERE "
	xStr = xStr & "		M_店舗.企業CD=" & aglngKigyoCd
	If agintPhase <> 13 And aglngTaisyoCd <> "" Then
	xStr = xStr & "		AND M_店舗.店舗CD IN (" & aglngTaisyoCd & ") " 
	End If
	xStr = xStr & " ORDER BY M_店舗.店舗CD"
	Select case cfMkArraySearchData(xStr, aglngTotalTaisyoData,agstrGetTaisyoData, False)
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		Call asDisplayMsgReturn(2)
		Exit Function
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afGetTenpoData(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
		Call asDisplayMsg(999)
		Exit Function	
	End Select

	afGetTenpoData = True

End Function
%>

<%
Function afGetTirasiData()
'************************************************************************
'*  関数名　　: Function afGetTirasiData()
'*  版数　　　: 001
'*  機能概要　: ﾁﾗｼ名称を取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
On Error Resume Next

	afGetTirasiData = false

	xStr = "		SELECT "
	xStr = xStr & "		M_販促ﾁﾗｼ.ﾁﾗｼ名称 "
	xStr = xStr & " FROM "
	xStr = xStr & "		M_販促ﾁﾗｼ "	
	xStr = xStr & " WHERE "
	xStr = xStr & "		M_販促ﾁﾗｼ.企業CD=" & aglngKigyoCd & " AND ﾁﾗｼ識別番号 = " & aglngSikibetuCd
	Select case cfMkArraySearchData(xStr, aglngTotalTirasiData,agstrGetTirasiData, False)
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		If agintPhase <> "13" Then 
			Call asDisplayMsgReturn(3)
			Exit Function
		Else
			Redim agstrGetTirasiData(0,0)
			agstrGetTirasiData(0,0) = ""
		End If
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afGetTirasiData(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
		Call asDisplayMsg(999)
		Exit Function	
	End Select

	afGetTirasiData = True

End Function
%>

<%
Function afCheckTirasi()
'************************************************************************
'*  関数名　　: Function afCheckTirasi()
'*  版数　　　: 001
'*  機能概要　: 使用可能販促ﾁﾗｼﾁｪｯｸ
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
Dim aglngChkTaisyoCd
Dim xIdx
Dim aglngChkTotalTirasiData	'ﾁﾗｼﾃﾞｰﾀﾚｺｰﾄﾞ数
Dim agstrChkGetTirasiData()	'ﾁﾗｼﾃﾞｰﾀ（配列）
On Error Resume Next

	afCheckTirasi = false
	
	aglngChkTaisyoCd=Split(Request("selTaisyo"),",")
	
	'選択されたチラシが全店用の場合は処理抜ける
	xStr = "SELECT 業態CD,店舗CD FROM M_販促ﾁﾗｼ WHERE 企業CD=" & aglngKigyoCd & " AND ﾁﾗｼ識別番号 = " & aglngSikibetuCd
	Select case cfMkArraySearchData(xStr, aglngChkTotalTirasiData,agstrChkGetTirasiData, False)
	Case SQL_DATA_NONE,SQL_DATA_DEL,SQL_NG
		'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afCheckTirasi(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
		Call asDisplayMsg(999)
		Exit Function	
	End Select	
	if agstrChkGetTirasiData(0,0) = 0 and agstrChkGetTirasiData(1,0) = 0 then
		afCheckTirasi = True
		exit function
	end if

	For xIdx = 0 To Ubound(aglngChkTaisyoCd,1)

		xStr = "		SELECT * "
		xStr = xStr & " FROM "
		xStr = xStr & "		M_販促ﾁﾗｼ "	
		xStr = xStr & " WHERE "
		xStr = xStr & "		M_販促ﾁﾗｼ.企業CD=" & aglngKigyoCd & " AND ﾁﾗｼ識別番号 = " & aglngSikibetuCd
		Select Case agintSetteiTaisyo
		Case 0
			xStr = xStr & " AND 業態CD = " & Trim(aglngChkTaisyoCd(xIdx)) & " AND 店舗CD = 0 "
		Case 1
			xStr = xStr & " AND 業態CD = 0 AND 店舗CD = " & Trim(aglngChkTaisyoCd(xIdx)) 
		Case 2
			xStr = xStr & " AND 業態CD = 0 AND 店舗CD = 0 " 
		End Select
		
		Select case cfMkArraySearchData(xStr, aglngChkTotalTirasiData,agstrChkGetTirasiData, False)
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'ﾃﾞｰﾀ無し処理
			Call asDisplayMsgReturn(4)
			Exit Function
		Case SQL_NG
		'Dbｴﾗｰ時処理
			Call csOutputLogTxt(err.number, "afCheckTirasi(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
			Call asDisplayMsg(999)
			Exit Function	
		End Select
	
	Next

	afCheckTirasi = True

End Function
%>

<%
Function afTourokuChk()
'************************************************************************
'*  関数名　　: Function afTourokuChk()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ登録時のﾁｪｯｸ
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
On Error Resume Next

	afTourokuChk = False
		
	'重複ﾁｪｯｸ
	xStr = "		SELECT "
	xStr = xStr & "		ｸｰﾎﾟﾝ番号,ｸｰﾎﾟﾝ名称  "
	xStr = xStr & " FROM "
	xStr = xStr & "		M_ｸｰﾎﾟﾝ "	
	xStr = xStr & " WHERE "
	xStr = xStr & "		企業CD=" & Session("WK_ComCD") & " AND ｸｰﾎﾟﾝ番号 = " & aglngCouponCd
	Select case cfMkArraySearchData(xStr, aglngTotalCouponData,agstrGetCouponData, False)
	Case SQL_SUCCESS 
	'ﾃﾞｰﾀ重複
		Call asDisplayMsgReturn(5)
		Exit Function
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afTourokuChk(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
		Call asDisplayMsg(999)
		Exit Function	
	End Select
	
	afTourokuChk = True
		
End Function
%>

<%
Function afDeleteChk()
'************************************************************************
'*  関数名　　: Function afDeleteChk()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新時のﾁｪｯｸ
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
On Error Resume Next

	afDeleteChk = False
		
	'存在ﾁｪｯｸ
	xStr = "		SELECT "
	xStr = xStr & "		ｸｰﾎﾟﾝ番号,ｸｰﾎﾟﾝ名称  "
	xStr = xStr & " FROM "
	xStr = xStr & "		M_ｸｰﾎﾟﾝ "	
	xStr = xStr & " WHERE "
	xStr = xStr & "		企業CD=" & Session("WK_ComCD") & " AND ｸｰﾎﾟﾝ番号 = " & aglngCouponCd
	Select case cfMkArraySearchData(xStr, aglngTotalCouponData,agstrGetCouponData, False)
	Case  SQL_DATA_NONE,SQL_DATA_DEL 
	'ﾃﾞｰﾀ無し処理
		Call asDisplayMsg(0)
		Exit Function
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afDeleteChk(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
		Call asDisplayMsg(999)
		Exit Function	
	End Select
	
	afDeleteChk = True
		
End Function
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
Dim xIdx
%>
<FORM action="meisai.asp" method="post" name="frmKakunin" target="fraMeisai">
<TABLE WIDTH="325px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	
	<!--【ﾗﾍﾞﾙ】ｸｰﾎﾟﾝ番号-->
	<TR height="27px">
	    <TD nowrap width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン番号</FONT></TD>
		<TD noWrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>"><LABEL><% =aglngCouponCd%></LABEL></TD>
		<INPUT type="hidden" name="hidCouponCd" value="<% =aglngCouponCd%>">
	</TR>
	
	<!--【ﾗﾍﾞﾙ】ｸｰﾎﾟﾝ番号-->
	<TR height="27px">
	    <TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン名称</FONT></TD>
	    <TD width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>"><LABEL><%=agstrCouponNm%></LABEL></TD>
		<INPUT type="hidden" name="txtCouponNm" value="<% =agstrCouponNm %>">
	</TR>
	
	<!--【ﾗﾍﾞﾙ】設定対象-->	
	<TR height="27px">
	    <TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">設定対象</FONT></TD>
	    <TD noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>"><LABEL>
	    <%If Cint(agintSetteiTaisyo)="0" Then%>業態<%Elseif Cint(agintSetteiTaisyo)="1" Then%>店舗<%Else%>全店舗<%End If%></LABEL></TD>
	    <INPUT type="hidden" name="hidSetteiTaisyo" value="<% =agintSetteiTaisyo %>">
	</TR>

<%If Cint(agintSetteiTaisyo)<>"2" Then%>
	<TR>
		<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white"><%If Cint(agintSetteiTaisyo)="0" Then%>業態<%Else%>店舗<%End If%></FONT></TD>
		<TD bgcolor="<% = MASTER_TABLE_FIELD %>">
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_FIELD %>" bordercolordark="<% = MASTER_TABLE_FIELD %>" bordercolorlight="<% = MASTER_TABLE_FIELD %>">
			<% For xIdx = 0 To Ubound(agstrGetTaisyoData,2)	%>
				<TR>
					<TD width="245px" height="21px" bgcolor="<% = MASTER_TABLE_FIELD %>"><LABEL><%=agstrGetTaisyoData(1,xIdx)%></LABEL></TD>
				</TR>
			<% Next	%>
			</TABLE>
		</TD>
	</TR>	
<%End If%>

	<!--【ﾗﾍﾞﾙ】ｸｰﾎﾟﾝ区分-->	
	<TR height="27px">
	    <TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン区分</FONT></TD>
	    <TD noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>"><LABEL>
	    <%If Cint(agintCouponKbn)="0" Then%>割引<%Else%>値引<%End If%></LABEL></TD>
	    <INPUT type="hidden" name="hidCouponKbn" value="<% =agintCouponKbn %>">
	</TR>
	
    <!--【ﾗﾍﾞﾙ】ｸｰﾎﾟﾝ内容-->	
	<TR height="27px">
	    <TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン内容</FONT></TD>
	    <TD noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>"><LABEL><%=aglngCouponDet%>
	    <%If Cint(agintCouponKbn)="0" Then%>％引き<%Else%>円引き<%End If%></LABEL></TD>
	    <INPUT type="hidden" name="txtCouponDet" value="<% =aglngCouponDet %>">
	</TR>
	
	<!--【ﾗﾍﾞﾙ】ﾁﾗｼ連携-->	
	<TR height="27px">
	    <TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">チラシ連携</FONT></TD>
	    <TD noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>"><LABEL>
	    <%If Cint(agintTirasiCoop)=0 Then%>無し<%Else%>有り&nbsp;「<%=agstrGetTirasiData(0,0)%>」<%End If%></LABEL></TD>
	    <INPUT type="hidden" name="hidTirasiCoop" value="<% =agintTirasiCoop %>">
	    <INPUT type="hidden" name="txtSikibetuCd" value="<% =aglngSikibetuCd %>">
	</TR>
	
	<!--【ﾗﾍﾞﾙ】期間-->
<%'If Cint(agintTirasiCoop)="0" Then%>
	<TR height="20px">
		<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">期間</FONT></TD>
		<TD bgcolor="<% = MASTER_TABLE_FIELD %>">
			<TABLE width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_FIELD %>" bordercolordark="<% = MASTER_TABLE_FIELD %>" bordercolorlight="<% = MASTER_TABLE_FIELD %>">
				<TR>
					<TD noWrap width="245px" height="21px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><%=apstrFromDate%></LABEL></TD>
				</TR>
			<% If apstrToDate<>""Then %>
				<TR>
					<TD noWrap width="245px" height="21px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><%=apstrToDate%></LABEL></TD>
				</TR>
			<% End If %>
			</TABLE>
		</TD>
	</TR>
<%'End If%>

	<!--【ﾗﾍﾞﾙ】ｸｰﾎﾟﾝ対象-->	
	<TR height="27px">
	    <TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン対象</FONT></TD>
	    <TD noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>"><LABEL>
	    <%If Cint(agintCouponObj)=0 Then%>全体<%Else%>単品<%End If%></LABEL></TD>
	    <INPUT type="hidden" name="hidCouponObj" value="<% =agintCouponObj %>">
	</TR>
	
	<!--【ﾗﾍﾞﾙ】ﾄｯﾋﾟﾝｸﾞ適用-->
<%If Cint(agintCouponKbn)="0" And Cint(agintCouponObj)="1" Then%>
	<TR height="27px">
	    <TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">トッピング適用</FONT></TD>
	    <TD noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>"><LABEL>
	    <%If Cint(agintTopping)=1 Then%>する<%Else%>しない<%End If%></LABEL></TD>
	</TR>
<%End If%>
		<INPUT type="hidden" name="hidTopping" value="<% =agintTopping %>">
	
	<!--【ﾗﾍﾞﾙ】表示優先順位-->
	<TR height="27px">
	    <TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">表示優先順位</FONT></TD>
	    <TD noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>"><LABEL><%=cfSetSpace(aglngOrder)%></LABEL></TD>
	    <INPUT type="hidden" name="txtOrder" value="<%=aglngOrder%>">
	</TR>
	
	<!--【hidden】引継項目-->
	<INPUT type="hidden" name="hidPhase">
	<INPUT type="hidden" name="selTaisyo" value="<%=aglngTaisyoCd%> ">	
	<INPUT type="hidden" name="txtYear_S"  value="<%=agintYear_S%>">
	<INPUT type="hidden" name="selMonth_S" value="<%=agintMonth_S%>">
	<INPUT type="hidden" name="selDate_S"  value="<%=agintDate_S%>">
	<INPUT type="hidden" name="txtYear_E"  value="<%=agintYear_E%>">
	<INPUT type="hidden" name="selMonth_E" value="<%=agintMonth_E%>">
	<INPUT type="hidden" name="selDate_E"  value="<%=agintDate_E%>">
		
</TABLE>
	<P>
<TABLE align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
	<TR>
		<TD align="center">
			<INPUT type="button" value="<%=agstrButtonname%>" style="HEIGHT: 25px; WIDTH: 110px" 
			onclick="<%If agintPhase=11 Then%>frmKakunin.hidPhase.value=11<%Elseif agintPhase=12 Then%>frmKakunin.hidPhase.value=12<%Elseif agintPhase=13 Then%>frmKakunin.hidPhase.value=13<%End If%>
			frmKakunin.submit();" id="button1" name="button1"></TD>
		<TD align="center">
			<INPUT type="button" value="戻る" onclick="afPhaseSet();frmKakunin.submit();" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="button2"></TD>
			
</TABLE></FORM></TD></TR>
</TABLE>
</BODY>
</HTML>
<%
End sub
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
			apstrMsg = "クーポン番号「" & aglngCouponCd & "」は他のユーザーにより削除されています"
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
'*  関数名      : Sub asDisplayMsgReturn(apintMsgCd)
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
	Dim apstrMsg
	
	Select Case apintMsgCd
		Case 1
			apstrMsg = "選択された業態は削除されています<br>業態を選びなおしてください"
		Case 2
			apstrMsg = "選択された店舗は削除されています<br>店舗を選びなおしてください"
	    Case 3
			apstrMsg = "選択された販促チラシは削除されています<br>販促チラシを選びなおしてください"
		Case 4
			apstrMsg = "選択された販促チラシを使用できない業態(店舗)が存在します"
		Case 5
			apstrMsg = "クーポン番号「" & aglngCouponCd & "」はすでに登録されています"
	End Select
	
	'登録時は処理ﾌｪｰｽﾞ1で戻る 更新・削除時は処理ﾌｪｰｽﾞ5で戻る
	If agintPhase = 11 Then
		agintPhase = 2
	Else
		agintPhase = 5
	End If

%>		
<BODY>
<FORM action="meisai.asp" method="post" name="frmKakunin" target="fraMeisai">	
	<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><TR align="center"><TD NOWRAP align="center">
	<CENTER><FONT color="red"><STRONG><%=apstrMsg%></STRONG></FONT>
	<P>
		<INPUT type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.submit();" id=submit1 name=submit1></CENTER></TD></TR>
	
	<!--【hidden】引継項目-->	
		<INPUT type="hidden" name="hidPhase" value="<%=agintPhase%>">	
		<INPUT type="hidden" name="hidCouponCd" value="<% =aglngCouponCd%>">
		<INPUT type="hidden" name="txtCouponNm" value="<% =agstrCouponNm %>">
		<INPUT type="hidden" name="hidSetteiTaisyo" value="<% =agintSetteiTaisyo %>">
		<INPUT type="hidden" name="selTaisyo" value="<%=aglngTaisyoCd%> ">
		<INPUT type="hidden" name="hidCouponKbn" value="<% =agintCouponKbn %>">
		<INPUT type="hidden" name="txtCouponDet" value="<% =aglngCouponDet %>">
		<INPUT type="hidden" name="hidTirasiCoop" value="<% =agintTirasiCoop %>">
		<INPUT type="hidden" name="txtSikibetuCd" value="<% =aglngSikibetuCd %>">	
		<INPUT type="hidden" name="txtYear_S"  value="<%=agintYear_S%>">
		<INPUT type="hidden" name="selMonth_S" value="<%=agintMonth_S%>">
		<INPUT type="hidden" name="selDate_S"  value="<%=agintDate_S%>">
		<INPUT type="hidden" name="txtYear_E"  value="<%=agintYear_E%>">
		<INPUT type="hidden" name="selMonth_E" value="<%=agintMonth_E%>">
		<INPUT type="hidden" name="selDate_E"  value="<%=agintDate_E%>">
		<INPUT type="hidden" name="hidCouponObj" value="<% =agintCouponObj %>">
		<INPUT type="hidden" name="hidTopping" value="<% =agintTopping %>">
		<INPUT type="hidden" name="txtOrder" value="<% =aglngOrder %>">
	</TABLE>

</FORM>
</BODY>
</HTML>
<%
End Sub
%>

<SCRIPT Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
//処理ﾌｪｰｽﾞｾｯﾄ
function afPhaseSet(){
	if (<%=agintPhase%>==11){
		frmKakunin.hidPhase.value=2;
	}else{
		frmKakunin.hidPhase.value=5;
	}
}	

//-->
</SCRIPT>
