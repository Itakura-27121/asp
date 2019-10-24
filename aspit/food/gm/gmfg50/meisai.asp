<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｸｰﾎﾟﾝﾏｽﾀ明細画面の表示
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
	Dim agstrSysDate                'ｼｽﾃﾑ日付取得
	Dim agintYear_S					'開始日付(年)
	Dim agintMonth_S				'開始日付(月)
	Dim agintDate_S					'開始日付(日)
	Dim agintYear_E					'終了日付(年)
	Dim agintMonth_E				'終了日付(月)
	Dim agintDate_E					'終了日付(日)
	Dim agintYear_S_C				'開始日付(年)ﾁﾗｼ連携有り
	Dim agintMonth_S_C				'開始日付(月)ﾁﾗｼ連携有り
	Dim agintDate_S_C				'開始日付(日)ﾁﾗｼ連携有り
	Dim agintYear_E_C				'終了日付(年)ﾁﾗｼ連携有り
	Dim agintMonth_E_C				'終了日付(月)ﾁﾗｼ連携有り
	Dim agintDate_E_C				'終了日付(日)ﾁﾗｼ連携有り
    Dim agintCouponObj              'ｸｰﾎﾟﾝ対象
    Dim agintTopping                'ﾄｯﾋﾟﾝｸﾞ適用
    Dim aglngOrder                  '優先順位
	Dim aglngKigyoCd				'ﾛｸﾞｲﾝ企業CD
	Dim agstrKitenbi                '基点日
	
	Dim aglngTotalTaisyoData        'ｸｰﾎﾟﾝ対象ﾃﾞｰﾀ数
    Dim agstrGetTaisyoData()        'ｸｰﾎﾟﾝ対象ﾃﾞｰﾀ（配列）
	Dim aglngTotalGyotaiData		'業態ﾃﾞｰﾀﾚｺｰﾄﾞ数
	Dim agstrGetGyotaiData()		'業態ﾃﾞｰﾀ（配列）
	Dim aglngTotalTenpoData			'店舗ﾃﾞｰﾀﾚｺｰﾄﾞ数
	Dim agstrGetTenpoData()			'店舗ﾃﾞｰﾀ（配列）
	Dim aglngTotalTirasiGData		'ﾁﾗｼ業態ﾃﾞｰﾀﾚｺｰﾄﾞ数
	Dim agstrGetTirasiGData()		'ﾁﾗｼ業態ﾃﾞｰﾀ（配列）
	Dim aglngTotalTirasiTData		'ﾁﾗｼ店舗ﾃﾞｰﾀﾚｺｰﾄﾞ数
	Dim agstrGetTirasiTData()		'ﾁﾗｼ店舗ﾃﾞｰﾀ（配列）
	Dim aglngTotalTirasiAData		'ﾁﾗｼ全店ﾃﾞｰﾀﾚｺｰﾄﾞ数
	Dim agstrGetTirasiAData()		'ﾁﾗｼ全店ﾃﾞｰﾀ（配列
    Dim aglngTotalCouponData        'ｸｰﾎﾟﾝﾃﾞｰﾀ数
	Dim agstrGetCouponData()        'ｸｰﾎﾟﾝﾃﾞｰﾀ（配列

	'ﾒｲﾝ
	Call asMain
	
sub asMain()
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not(cfConnectDatabase) Then 
		Call asDisplayMsg(99)
		Exit Sub
	End If
	
	'ﾌｨｰﾙﾄﾞ設定
	agintPhase         = Request("hidPhase")                '処理ﾌｪｰｽﾞ
	aglngCouponCd      = Request("hidCouponCd")				'ｸｰﾎﾟﾝ番号
	agstrCouponNm      = Request("txtCouponNm")				'ｸｰﾎﾟﾝ名称
	aglngCouponDet     = Request("txtCouponDet")		    'ｸｰﾎﾟﾝ内容
	aglngOrder         = Request("txtOrder")		        '優先順位
	aglngKigyoCd       = Session("wk_ComCD")				'ﾛｸﾞｲﾝ企業CD
	
	agintSetteiTaisyo  = Request("hidSetteiTaisyo")     	'設定対象
	If agintSetteiTaisyo = "" Then
		agintSetteiTaisyo=0
	End If
	
	agintCouponKbn     = Request("hidCouponKbn")		    'ｸｰﾎﾟﾝ区分
	If agintCouponKbn = "" Then
		agintCouponKbn=0
	End If
	
	agintTirasiCoop    = Request("hidTirasiCoop")		    'ﾁﾗｼ連携
	If agintTirasiCoop = "" Then
		agintTirasiCoop=0
	End If	
		
	aglngSikibetuCd    = Request("txtSikibetuCd")   	    '識別番号
	If aglngSikibetuCd = "" Then
		aglngSikibetuCd=0
	End If

	'ｼｽﾃﾑ日付取得
	agstrSysDate=cfSetDatetime
			
	'新規登録の場合、開始日付にｼｽﾃﾑ日付をｾｯﾄ ※更新時は後から上書きされます
	
	agintYear_S        = Cint(DatePart("yyyy", agstrSysDate))'開始日付(年)
	agintMonth_S       = Cint(DatePart("m", agstrSysDate))   '開始日付(月)
	agintDate_S        = Cint(DatePart("d", agstrSysDate))   '開始日付(日)
	agintYear_E		   = ""                             '終了日付(年)
	agintMonth_E	   = 0                              '終了日付(月)
	agintDate_E		   = 0                              '終了日付(日)

	agintYear_S_C      = ""                             '開始日付(年)チラシ
	agintMonth_S_C     = 0                              '開始日付(月)チラシ
	agintDate_S_C      = 0                              '開始日付(日)チラシ
	agintYear_E_C	   = ""                             '終了日付(年)チラシ
	agintMonth_E_C	   = 0                              '終了日付(月)チラシ
	agintDate_E_C	   = 0                              '終了日付(日)チラシ
	
	'確認画面からの引継値
	if trim(Request("txtYear_S"))<>"" then
		if agintTirasiCoop = 0 then
			agintYear_S        = Request("txtYear_S")           '開始日付(年)
			agintMonth_S	   = Request("selMonth_S")          '開始日付(月)
			If agintMonth_S = "" Then
				agintMonth_S = 0
			End If
			agintDate_S		   = Request("selDate_S")           '開始日付(日)
			if agintDate_S = "" Then
				agintDate_S = 0
			End If
			agintYear_E		   = Request("txtYear_E")           '終了日付(年)
			agintMonth_E	   = Request("selMonth_E")          '終了日付(月)
			If agintMonth_E = "" Then
				agintMonth_E = 0
			End If
			agintDate_E		   = Request("selDate_E")           '終了日付(日)
			if agintDate_E = "" Then
				agintDate_E = 0
			End If
		else
			agintYear_S_C        = Request("txtYear_S")           '開始日付(年)
			agintMonth_S_C	   = Request("selMonth_S")          '開始日付(月)
			If agintMonth_S_C = "" Then
				agintMonth_S_C = 0
			End If
			agintDate_S_C		   = Request("selDate_S")           '開始日付(日)
			if agintDate_S_C = "" Then
				agintDate_S_C = 0
			End If
			agintYear_E_C		   = Request("txtYear_E")           '終了日付(年)
			agintMonth_E_C	   = Request("selMonth_E")          '終了日付(月)
			If agintMonth_E_C = "" Then
				agintMonth_E_C = 0
			End If
			agintDate_E_C		   = Request("selDate_E")           '終了日付(日)
			if agintDate_E_C = "" Then
				agintDate_E_C = 0
			End If	
		end if
	end if
	
	agintCouponObj     = Request("hidCouponObj")		    'ｸｰﾎﾟﾝ対象
	If agintCouponObj = "" Then
		agintCouponObj=0
	End If
	
	agintTopping       = Request("hidTopping")		        'ﾄｯﾋﾟﾝｸﾞ適用
	If agintTopping = "" Then
		agintTopping=0
	End If
	
	'ｾﾚｸﾄﾎﾞｯｸｽ用業態ﾃﾞｰﾀ取得
	If afGetGyoutaiData() = False Then Exit Sub
	
	'ｾﾚｸﾄﾎﾞｯｸｽ用店舗ﾃﾞｰﾀ取得
	If afGetTenpoData() = False Then Exit Sub
	
	'ｾﾚｸﾄﾎﾞｯｸｽ用ﾁﾗｼ業態ﾃﾞｰﾀ取得
	If afGetTirasiGData() = False Then Exit Sub
	
	'ｾﾚｸﾄﾎﾞｯｸｽ用ﾁﾗｼ店舗ﾃﾞｰﾀ取得
	If afGetTirasiTData() = False Then Exit Sub
	
	'ｾﾚｸﾄﾎﾞｯｸｽ用ﾁﾗｼ全店ﾃﾞｰﾀ取得
	If afGetTirasiAData() = False Then Exit Sub

	Select Case agintPhase
		
		Case 1,2,3
		'新規登録・ｷｬﾝｾﾙ時・複写登録時
			Call asShinkiHTML
		'javascript書出
			Call asJavascript()
		Case 4,5
		'更新時表示
			If asMeisaiHTML()= False Then Exit Sub
		'javascript書出
			Call asJavascript()
		Case 11,12,13
		'登録・更新・削除処理
			Call asDataUpdate
		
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
'*  機能概要　: 業態ﾃﾞｰﾀを取得する
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
On Error Resume Next

	afGetGyoutaiData = false
	
	xStr = "		SELECT "
	xStr = xStr & "		M_業態.業態CD, M_業態.業態名称,'' "
	xStr = xStr & " FROM "
	xStr = xStr & "		M_業態 "	
	xStr = xStr & " WHERE "
	xStr = xStr & "		M_業態.企業CD=" & aglngKigyoCd
	xStr = xStr & " ORDER BY M_業態.業態CD "
	Select case cfMkArraySearchData(xStr, aglngTotalGyotaiData,agstrGetGyotaiData, False)
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		Call asDisplayMsg(1)
		Exit Function
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afGetGyoutaiData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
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
'*  機能概要　: 店舗ﾃﾞｰﾀを取得する
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
On Error Resume Next

	afGetTenpoData = false
	
	'基点日
	agstrKitenbi = format(cfSetdatetime(),"yyyy/mm/dd")
	
	xStr = "		SELECT "
	xStr = xStr & "		M_店舗.店舗CD, M_店舗.店舗名称,'' "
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
	xStr = xStr & "		M_店舗.企業CD=" & aglngKigyoCd & " AND 店舗区分 = 0 AND "
	xStr = xStr & "		(CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & "		 THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & "		 ELSE '9999/99/99' END)>='" & agstrKitenbi & "' "
	xStr = xStr & " ORDER BY M_店舗.店舗CD"

	Select case cfMkArraySearchData(xStr, aglngTotalTenpoData, agstrGetTenpoData, False)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		Call asDisplayMsg(2)
		Exit Function
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afGetTenpoData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
		Call asDisplayMsg(999)
		Exit Function	
	End Select

	afGetTenpoData = True

End Function
%>

<%
Function afGetTirasiGData()
'************************************************************************
'*  関数名　　: Function afGetTirasiGData()
'*  版数　　　: 001
'*  機能概要　: ﾁﾗｼ業態ﾃﾞｰﾀを取得する(全店用も取得)
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
On Error Resume Next

	afGetTirasiGData = false
		
	xStr = "		SELECT "
	xStr = xStr & "		M_販促ﾁﾗｼ.ﾁﾗｼ識別番号, M_販促ﾁﾗｼ.ﾁﾗｼ名称 "
	xStr = xStr & " FROM "
	xStr = xStr & "		M_販促ﾁﾗｼ "
	xStr = xStr & " WHERE "
	xStr = xStr & "		M_販促ﾁﾗｼ.企業CD=" & aglngKigyoCd & " AND 販促終了 >= '" & agstrKitenbi & "' AND "
	xStr = xStr & "		((M_販促ﾁﾗｼ.業態CD<>0 AND M_販促ﾁﾗｼ.店舗CD=0) OR (M_販促ﾁﾗｼ.業態CD=0 AND M_販促ﾁﾗｼ.店舗CD=0)) "
	xStr = xStr & " UNION "
	xStr = xStr & "		SELECT 0, '' "  
	xStr = xStr & " ORDER BY M_販促ﾁﾗｼ.ﾁﾗｼ識別番号 "

	Select case cfMkArraySearchData(xStr, aglngTotalTirasiGData, agstrGetTirasiGData, False)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		Call asDisplayMsg(3)
		Exit Function
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afGetTirasiGData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
		Call asDisplayMsg(999)
		Exit Function	
	End Select

	afGetTirasiGData = True

End Function
%>

<%
Function afGetTirasiTData()
'************************************************************************
'*  関数名　　: Function afGetTirasiTData()
'*  版数　　　: 001
'*  機能概要　: ﾁﾗｼ店舗ﾃﾞｰﾀを取得する(全店用も取得)
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
On Error Resume Next

	afGetTirasiTData = false
		
	xStr = "		SELECT "
	xStr = xStr & "		M_販促ﾁﾗｼ.ﾁﾗｼ識別番号, M_販促ﾁﾗｼ.ﾁﾗｼ名称 "
	xStr = xStr & " FROM "
	xStr = xStr & "		M_販促ﾁﾗｼ "
	xStr = xStr & " WHERE "
	xStr = xStr & "		M_販促ﾁﾗｼ.企業CD=" & aglngKigyoCd & " AND 販促終了 >= '" & agstrKitenbi & "' AND "
	xStr = xStr & "		((M_販促ﾁﾗｼ.業態CD=0 AND M_販促ﾁﾗｼ.店舗CD<>0) OR (M_販促ﾁﾗｼ.業態CD=0 AND M_販促ﾁﾗｼ.店舗CD=0)) "
	xStr = xStr & " UNION "
	xStr = xStr & "		SELECT 0, '' " 
	xStr = xStr & " ORDER BY M_販促ﾁﾗｼ.ﾁﾗｼ識別番号 "

	Select case cfMkArraySearchData(xStr, aglngTotalTirasiTData, agstrGetTirasiTData, False)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		Call asDisplayMsg(3)
		Exit Function
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afGetTirasiTData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
		Call asDisplayMsg(999)
		Exit Function	
	End Select

	afGetTirasiTData = True
	
End Function
%>

<%
Function afGetTirasiAData()
'************************************************************************
'*  関数名　　: Function afGetTirasiAData()
'*  版数　　　: 001
'*  機能概要　: ﾁﾗｼ全店ﾃﾞｰﾀを取得する
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
On Error Resume Next

	afGetTirasiAData = false
		
	xStr = "		SELECT "
	xStr = xStr & "		M_販促ﾁﾗｼ.ﾁﾗｼ識別番号, M_販促ﾁﾗｼ.ﾁﾗｼ名称 "
	xStr = xStr & " FROM "
	xStr = xStr & "		M_販促ﾁﾗｼ "
	xStr = xStr & " WHERE "
	xStr = xStr & "		M_販促ﾁﾗｼ.企業CD=" & aglngKigyoCd & " AND 販促終了 >= '" & agstrKitenbi & "' AND "
	xStr = xStr & "		M_販促ﾁﾗｼ.業態CD=0 AND M_販促ﾁﾗｼ.店舗CD=0 "
	xStr = xStr & " UNION "
	xStr = xStr & "		SELECT 0, '' "   
	xStr = xStr & " ORDER BY M_販促ﾁﾗｼ.ﾁﾗｼ識別番号 "

	Select case cfMkArraySearchData(xStr, aglngTotalTirasiAData, agstrGetTirasiAData, False)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		Call asDisplayMsg(3)
		Exit Function
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "agstrGetTirasiAData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
		Call asDisplayMsg(999)
		Exit Function	
	End Select

	afGetTirasiAData = True
	
End Function
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
'HTML作成
Dim xIdx
Dim yIdx
On Error Resume Next

	'設定対象CD
	aglngTaisyoCd=split(request("selTaisyo"),",")
	
	'設定対象区分=業態
    If agintSetteiTaisyo = 0 Then
		For xIdx = 0 To Ubound(aglngTaisyoCd,1)
		    For yIdx = 0 To Ubound(agstrGetGyotaiData,2)
				If Clng(aglngTaisyoCd(xIdx)) = Clng(agstrGetGyotaiData(0,yIdx)) Then
					agstrGetGyotaiData(2,yIdx) = "selected"
					Exit For
				End If
			Next
		Next
	End If
	
	'設定対象区分=店舗
	If agintSetteiTaisyo = 1 Then
		For xIdx = 0 To Ubound(aglngTaisyoCd,1)
		    For yIdx = 0 To Ubound(agstrGetTenpoData,2)
				If Clng(aglngTaisyoCd(xIdx)) = Clng(agstrGetTenpoData(0,yIdx)) Then
					agstrGetTenpoData(2,yIdx) = "selected"
					Exit For
				End If
			Next
		Next
	End If

	'HTML作成
	Call asHTML_HEADDER
	
%>
<BODY onload="afTaisyoDataSet(<%=agintSetteiTaisyo%>);afCouponDetSet(<%=agintCouponKbn%>);afTirasiDataSet(<%=agintSetteiTaisyo%>);afToppingSet(<%=agintCouponKbn%>,<%=agintCouponObj%>);afSikibetuCdSet(<%=aglngSikibetuCd%>)">
<TABLE align="center" height="100%" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<TR align="center">
<TD nowrap align="center">		
	<FORM action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<TABLE WIDTH="580px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		
		<!--【ﾃｷｽﾄ】ｸｰﾎﾟﾝ番号-->
		<TR>
			<TD width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン番号</FONT></TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="text" name="hidCouponCd" value="<%=aglngCouponCd%>" style="HEIGHT: 22px; WIDTH: 80px; text-align: right" maxlength="8">
			</TD>
		</TR>
		
		<!--【ﾃｷｽﾄ】ｸｰﾎﾟﾝ名称-->		
		<TR>
			<TD height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン名称</FONT></TD>
			<TD height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="text" name="txtCouponNm" value="<%=agstrCouponNm%>" style="HEIGHT: 22px; WIDTH: 100%" maxlength="50">
			</TD>
		</TR>
		
		<!--【ﾗｼﾞｵ】設定対象-->		
		<TR>
			<TD bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">設定対象</FONT></TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="radio" name="rdoSetteiTaisyo" value="0" <%If agintSetteiTaisyo="0" Then Response.Write("checked") End If %> onclick="hidSetteiTaisyo.value=this.value;afTaisyoDataSet(0);afSikibetuCdSet(<%=aglngSikibetuCd%>);afTirasiDataSet(0);">業態&nbsp;
				<INPUT type="radio" name="rdoSetteiTaisyo" value="1" <%If agintSetteiTaisyo="1" Then Response.Write("checked") End If %> onclick="hidSetteiTaisyo.value=this.value;afTaisyoDataSet(1);afSikibetuCdSet(<%=aglngSikibetuCd%>);afTirasiDataSet(1);">店舗&nbsp;
				<INPUT type="radio" name="rdoSetteiTaisyo" value="2" <%If agintSetteiTaisyo="2" Then Response.Write("checked") End If %> onclick="hidSetteiTaisyo.value=this.value;afTaisyoDataSet(2);afSikibetuCdSet(<%=aglngSikibetuCd%>);afTirasiDataSet(2);if(frmKakunin.selTaisyo!=undefined){selTaisyo.disabled=true;}">全店
				<INPUT type="hidden" name="hidSetteiTaisyo" value="<% = agintSetteiTaisyo %>">
			</TD>
		</TR>
	</TABLE>
	
	<DIV id="idTaisyoData" ></DIV>
	
	<TABLE WIDTH="580px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				
		<!--【ﾗｼﾞｵ】ｸｰﾎﾟﾝ区分-->
		<TR>
			<TD width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン区分</FONT></TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="radio" name="rdoCouponKbn" value="0" <%If agintCouponKbn="0" Then Response.Write("checked") End If %> onclick="hidCouponKbn.value=this.value;afCouponDetSet(0);afToppingSet(this.value,hidCouponObj.value);">割引&nbsp;
				<INPUT type="radio" name="rdoCouponKbn" value="1" <%If agintCouponKbn="1" Then Response.Write("checked") End If %> onclick="hidCouponKbn.value=this.value;afCouponDetSet(1);afToppingSet(this.value,hidCouponObj.value);">値引
				<INPUT type="hidden" name="hidCouponKbn" value="<%=agintCouponKbn%>">
			</TD>
		</TR>
	</TABLE>
	
	<DIV id="idCouponDeta" ></DIV>
	<DIV id="idTirasiData" ></DIV>
	
	<TABLE WIDTH="580px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			
		<!--【ﾃｷｽﾄ・ｾﾚｸﾄ】期間-->
		<TR>
			<TD width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">期間</FONT></TD>
			<TD NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" size="2">
				<INPUT type="text" name="txtYear_S" value="<%=agintYear_S%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">
				年&nbsp;
				<SELECT name="selMonth_S" style="HEIGHT: 22px; WIDTH: 40px">
					<OPTION value=""></option>
					<% For xIdx = 1 To 12 %>
						<OPTION value="<%=xIdx%>" <%If (xIdx=Cint(agintMonth_S)) Then Response.Write("selected") End If%>><%=xIdx%></OPTION>
					<% Next %>
				</SELECT>&nbsp;月&nbsp;
				<SELECT name="selDate_S" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% For xIdx = 1 To 31 %>
						<OPTION value="<%=xIdx%>" <%If (xIdx=Cint(agintDate_S)) Then Response.Write("selected") End If%>><%=xIdx%></OPTION>	
					<% Next %>
				</SELECT>&nbsp;日 ～
			<BR>
				<INPUT type="text" name="txtYear_E" value="<%=agintYear_E%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">
				年&nbsp;
				<SELECT name="selMonth_E" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% For xIdx = 1 To 12 %>
						<OPTION value="<%=xIdx%>" <%If (xIdx=Cint(agintMonth_E)) Then Response.Write("selected") End If%>><%=xIdx%></OPTION>
					<% Next %>
				</SELECT>&nbsp;月&nbsp;
				<SELECT name="selDate_E" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% For xIdx = 1 To 31 %>
						<OPTION value="<%=xIdx%>" <%If (xIdx=Cint(agintDate_E)) Then Response.Write("selected") End If%>><%=xIdx%></OPTION>	
					<% Next %>					
				</SELECT>&nbsp;日	
			</TD>
		</TR>
		
		<!--【ﾗｼﾞｵ】ｸｰﾎﾟﾝ対象-->
		<TR>
			<TD bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン対象</FONT></TD>
			<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="radio" name="rdoCouponObj" value="0" <%If agintCouponObj="0" Then Response.Write("checked") End If %> onclick="hidCouponObj.value=this.value;afToppingSet(hidCouponKbn.value,this.value);">全体&nbsp;
				<INPUT type="radio" name="rdoCouponObj" value="1" <%If agintCouponObj="1" Then Response.Write("checked") End If %> onclick="hidCouponObj.value=this.value;afToppingSet(hidCouponKbn.value,this.value);">単品
				<INPUT type="hidden" name="hidCouponObj" value="<%=agintCouponObj%>">
			</TD>
		</TR>
		
		<!--【ﾗｼﾞｵ】ﾄｯﾋﾟﾝｸﾞ適用-->
		<TR>
			<TD bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">トッピング適用</FONT></TD>
			<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="radio" name="rdoTopping" value="1" <%If agintTopping="1" Then Response.Write("checked") End If %> onclick="hidTopping.value=this.value">する&nbsp;
				<INPUT type="radio" name="rdoTopping" value="0" <%If agintTopping="0" Then Response.Write("checked") End If %> onclick="hidTopping.value=this.value">しない
				<INPUT type="hidden" name="hidTopping" value="<%=agintTopping%>">
			</TD>
		</TR>
		
		<!--【ﾃｷｽﾄ】表示優先順位-->
		<TR>
			<TD bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">表示優先順位</FONT></TD>
			<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="text" name="txtOrder" value="<%=aglngOrder%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 80px">
			</TD>
		</TR>
	</TABLE>
		
		<!--【hidden】引継項目-->
		<INPUT type="hidden" name="hidPhase">
		<INPUT type="hidden" name="hidTaisyo">
		<P>
		<TABLE align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<TR>
			<TD>
				<INPUT type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" 
				onclick="if(afChkKakunin(0)){frmKakunin.hidPhase.value=11;frmKakunin.submit();}" id="button1" name="button1"></TD>
			<TD>
				<INPUT type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="afReset();"></td>
		</TABLE>
		
	</FORM>
</TD></TR>
</TABLE>
</BODY>
</HTML>

<%
End sub
%>

<%
Function asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
Dim xIdx    
Dim yIdx
On Error Resume Next

	asMeisaiHTML = False

	If agintPhase = 4 Then

		xStr = "		SELECT "
		xStr = xStr & "		ｸｰﾎﾟﾝ番号, "
		xStr = xStr & "		ｸｰﾎﾟﾝ名称, "
		xStr = xStr & "		CASE WHEN 業態CD<>0 AND 店舗CD=0 THEN 0 WHEN 業態CD=0 AND 店舗CD<>0 THEN 1 ELSE 2 END, "
		xStr = xStr & "		ｸｰﾎﾟﾝ区分, "
		xStr = xStr & "		ｸｰﾎﾟﾝ内容, "
		xStr = xStr & "		ﾁﾗｼ連携区分, "
		xStr = xStr & "		CASE WHEN ﾁﾗｼ連携区分=0 THEN 0 ELSE ﾁﾗｼ識別番号 END AS ﾁﾗｼ識別番号, "
		xStr = xStr & "		SUBSTRING(ｸｰﾎﾟﾝ開始,1,4) AS ｸｰﾎﾟﾝ開始年, "
		xStr = xStr & "		SUBSTRING(ｸｰﾎﾟﾝ開始,6,2) AS ｸｰﾎﾟﾝ開始月, "
		xStr = xStr & "		SUBSTRING(ｸｰﾎﾟﾝ開始,9,2) AS ｸｰﾎﾟﾝ開始日, "
		xStr = xStr & "		SUBSTRING(ｸｰﾎﾟﾝ終了,1,4) AS ｸｰﾎﾟﾝ終了年, "
		xStr = xStr & "		SUBSTRING(ｸｰﾎﾟﾝ終了,6,2) AS ｸｰﾎﾟﾝ終了月, "
		xStr = xStr & "		SUBSTRING(ｸｰﾎﾟﾝ終了,9,2) AS ｸｰﾎﾟﾝ終了日, "
		xStr = xStr & "		ｸｰﾎﾟﾝ対象, "
		xStr = xStr & "		ﾄｯﾋﾟﾝｸﾞ適用区分, "
		xStr = xStr & "		CASE WHEN 優先順位 = 9999 THEN NULL ELSE 優先順位 END AS 優先順位, "
		xStr = xStr & "		業態CD, "
		xStr = xStr & "		店舗CD "
		xStr = xStr & " FROM "
		xStr = xStr & "		M_ｸｰﾎﾟﾝ "	
		xStr = xStr & " WHERE "
		xStr = xStr & "		企業CD =" & aglngKigyoCd & " AND ｸｰﾎﾟﾝ番号 =" & aglngCouponCd
		Select case cfMkArraySearchData(xStr, aglngTotalTaisyoData, agstrGetTaisyoData, False)
		case SQL_DATA_NONE,SQL_DATA_DEL
		'ﾃﾞｰﾀ無し処理
			Call asDisplayMsg(4)
			Exit Function
		Case SQL_NG
		'Dbｴﾗｰ時処理
			Call csOutputLogTxt(err.number, "afGetSelectData(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg50")
			Call asDisplayMsg(999)
			Exit Function	
		End Select
	
		'ﾌｨｰﾙﾄﾞ設定
		aglngCouponCd      = agstrGetTaisyoData(0,0)   'ｸｰﾎﾟﾝ番号
		agstrCouponNm      = agstrGetTaisyoData(1,0)   'ｸｰﾎﾟﾝ名称
		agintSetteiTaisyo  = agstrGetTaisyoData(2,0)   '設定対象区分
		agintCouponKbn	   = agstrGetTaisyoData(3,0)   'ｸｰﾎﾟﾝ区分
		aglngCouponDet	   = agstrGetTaisyoData(4,0)   'ｸｰﾎﾟﾝ内容
		agintTirasiCoop	   = agstrGetTaisyoData(5,0)   'ﾁﾗｼ連携
		aglngSikibetuCd    = agstrGetTaisyoData(6,0)   '識別番号
		'開始日付(年)'開始日付(月)'開始日付(日)	
		If agstrGetTaisyoData(7,0) <> "0000" Then      
			if cint(agintTirasiCoop) =0 then
				agintYear_S	   = agstrGetTaisyoData(7,0) 
				agintMonth_S   = agstrGetTaisyoData(8,0)  
				agintDate_S	   = agstrGetTaisyoData(9,0) 
			else
				agintYear_S_C  = agstrGetTaisyoData(7,0) 
				agintMonth_S_C = agstrGetTaisyoData(8,0)  
				agintDate_S_C  = agstrGetTaisyoData(9,0) 
			end if
		End If
		'終了日付(年)'終了日付(月)'終了日付(日)
		If agstrGetTaisyoData(10,0) <> "9999" Then
			if cint(agintTirasiCoop) =0 then
				agintYear_E	   = agstrGetTaisyoData(10,0) 
				agintMonth_E   = agstrGetTaisyoData(11,0)  
				agintDate_E	   = agstrGetTaisyoData(12,0) 
			else
				agintYear_E_C  = agstrGetTaisyoData(10,0) 
				agintMonth_E_C = agstrGetTaisyoData(11,0)  
				agintDate_E_C  = agstrGetTaisyoData(12,0) 
			
			end if
		End If

		agintCouponObj     = agstrGetTaisyoData(13,0)  'ｸｰﾎﾟﾝ対象
		agintTopping       = agstrGetTaisyoData(14,0)  'ﾄｯﾋﾟﾝｸﾞ適用
		aglngOrder         = agstrGetTaisyoData(15,0)  '優先順位

	    '設定対象区分=業態
		If agintSetteiTaisyo = 0 Then
			For xIdx = 0 To Ubound(agstrGetTaisyoData,2)
				For yIdx = 0 To Ubound(agstrGetGyotaiData,2)
					If Clng(agstrGetTaisyoData(16,xIdx)) = Clng(agstrGetGyotaiData(0,yIdx)) Then
						agstrGetGyotaiData(2,yIdx) = "selected"
						Exit For
					End If
				Next
			Next
		End If
	
		'設定対象区分=店舗
		If agintSetteiTaisyo = 1 Then
			For xIdx = 0 To Ubound(agstrGetTaisyoData,2)
				For yIdx = 0 To Ubound(agstrGetTenpoData,2)
					If Clng(agstrGetTaisyoData(17,xIdx)) = Clng(agstrGetTenpoData(0,yIdx)) Then
						agstrGetTenpoData(2,yIdx) = "selected"
						Exit For
					End If
				Next
			Next
		End If
    
    Else 
		aglngTaisyoCd=split(request("selTaisyo"),",")

		'設定対象区分=業態
		If agintSetteiTaisyo = 0 Then
			For xIdx = 0 To Ubound(aglngTaisyoCd,1)
				For yIdx = 0 To Ubound(agstrGetGyotaiData,2)
					If Clng(aglngTaisyoCd(xIdx)) = Clng(agstrGetGyotaiData(0,yIdx)) Then
						agstrGetGyotaiData(2,yIdx) = "selected"
						Exit For
					End If
				Next
			Next
		End If
	
		'設定対象区分=店舗
		If agintSetteiTaisyo = 1 Then
			For xIdx = 0 To Ubound(aglngTaisyoCd,1)
				For yIdx = 0 To Ubound(agstrGetTenpoData,2)
					If Clng(aglngTaisyoCd(xIdx)) = Clng(agstrGetTenpoData(0,yIdx)) Then
						agstrGetTenpoData(2,yIdx) = "selected"
						Exit For
					End If
				Next
			Next
		End If

    End If
    	
	'HTML作成
	Call asHTML_HEADDER
	
%>
<BODY  onload="afTaisyoDataSet(<%=agintSetteiTaisyo%>);afCouponDetSet(<%=agintCouponKbn%>);afTirasiDataSet(<%=agintSetteiTaisyo%>);afToppingSet(<%=agintCouponKbn%>,<%=agintCouponObj%>);afSikibetuCdSet(<%=aglngSikibetuCd%>)">
<TABLE align="center" height="100%" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<TR align="center">
<TD nowrap align="center">		
	<FORM action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<TABLE WIDTH="580px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		
		<!--【ﾗﾍﾞﾙ】ｸｰﾎﾟﾝ番号-->
		<TR>
			<TD width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン番号</FONT></TD>
			<TD height="26px" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><%=aglngCouponCd%></LABEL>
				<INPUT type="hidden" name="hidCouponCd" value="<%=aglngCouponCd%>" style="HEIGHT: 22px; WIDTH: 80px; text-align: right" maxlength="8">
			</TD>
		</TR>
		
		<!--【ﾃｷｽﾄ】ｸｰﾎﾟﾝ名称-->		
		<TR>
			<TD height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン名称</FONT></TD>
			<TD height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="text" name="txtCouponNm" value="<%=agstrCouponNm%>" style="HEIGHT: 22px; WIDTH: 100%" maxlength="50">
			</TD>
		</TR>
		
		<!--【ﾗﾍﾞﾙ】設定対象-->		
		<TR>
			<TD bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">設定対象</FONT></TD>
			<TD height="26px" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL>
				<%If Cint(agintSetteiTaisyo)="0" Then%>業態<%Elseif Cint(agintSetteiTaisyo)="1" Then%>店舗<%Else%>全店舗<%End If%></LABEL>
				<INPUT type="hidden" name="hidSetteiTaisyo" value="<% = agintSetteiTaisyo %>">
			</TD>
		</TR>
	</TABLE>
	
	<DIV id="idTaisyoData"></DIV>
	
	<TABLE WIDTH="580px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				
		<!--【ﾗｼﾞｵ】ｸｰﾎﾟﾝ区分-->
		<TR>
			<TD width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン区分</FONT></TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="radio" name="rdoCouponKbn" value="0" <%If agintCouponKbn="0" Then Response.Write("checked") End If %> onclick="hidCouponKbn.value=this.value;afCouponDetSet(0);afToppingSet(this.value,hidCouponObj.value);">割引&nbsp;
				<INPUT type="radio" name="rdoCouponKbn" value="1" <%If agintCouponKbn="1" Then Response.Write("checked") End If %> onclick="hidCouponKbn.value=this.value;afCouponDetSet(1);afToppingSet(this.value,hidCouponObj.value);">値引
				<INPUT type="hidden" name="hidCouponKbn" value="<%=agintCouponKbn%>">
			</TD>
		</TR>
	
	</TABLE>
		
	<DIV id="idCouponDeta" ></DIV>
	<DIV id="idTirasiData" ></DIV>
	
	<TABLE WIDTH="580px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				
		<!--【ﾃｷｽﾄ・ｾﾚｸﾄ】期間-->
		<TR>
			<TD width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">期間</FONT>
			</TD>
			<TD NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" size="2">
				<INPUT type="text" name="txtYear_S" value="<%=agintYear_S%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">
				年&nbsp;
				<SELECT name="selMonth_S" style="HEIGHT: 22px; WIDTH: 40px">
					<OPTION value=""></option>
					<% For xIdx = 1 To 12 %>
						<OPTION value="<%=xIdx%>" <%If (xIdx=Cint(agintMonth_S)) Then Response.Write("selected") End If%>><%=xIdx%></OPTION>
					<% Next %>
				</SELECT>&nbsp;月&nbsp;
				<SELECT name="selDate_S" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% For xIdx = 1 To 31 %>
						<OPTION value="<%=xIdx%>" <%If (xIdx=Cint(agintDate_S)) Then Response.Write("selected") End If%>><%=xIdx%></OPTION>	
					<% Next %>
				</SELECT>&nbsp;日 ～
			<BR>
				<INPUT type="text" name="txtYear_E" value="<%=agintYear_E%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">
				年&nbsp;
				<SELECT name="selMonth_E" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% For xIdx = 1 To 12 %>
						<OPTION value="<%=xIdx%>" <%If (xIdx=Cint(agintMonth_E)) Then Response.Write("selected") End If%>><%=xIdx%></OPTION>
					<% Next %>
				</SELECT>&nbsp;月&nbsp;
				<SELECT name="selDate_E" style="HEIGHT: 22px; WIDTH: 40px">
					<option value=""></option>
					<% For xIdx = 1 To 31 %>
						<OPTION value="<%=xIdx%>" <%If (xIdx=Cint(agintDate_E)) Then Response.Write("selected") End If%>><%=xIdx%></OPTION>	
					<% Next %>					
				</SELECT>&nbsp;日	
			</TD>
		</TR>
		
		<!--【ﾗｼﾞｵ】ｸｰﾎﾟﾝ対象-->
		<TR>
			<TD bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">クーポン対象</FONT></TD>
			<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="radio" name="rdoCouponObj" value="0" <%If agintCouponObj="0" Then Response.Write("checked") End If %> onclick="hidCouponObj.value=this.value;afToppingSet(hidCouponKbn.value,this.value);">全体&nbsp;
				<INPUT type="radio" name="rdoCouponObj" value="1" <%If agintCouponObj="1" Then Response.Write("checked") End If %> onclick="hidCouponObj.value=this.value;afToppingSet(hidCouponKbn.value,this.value);">単品
				<INPUT type="hidden" name="hidCouponObj" value="<%=agintCouponObj%>">
			</TD>
		</TR>
		
		<!--【ﾗｼﾞｵ】ﾄｯﾋﾟﾝｸﾞ適用-->
		<TR>
			<TD bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">トッピング適用</FONT></TD>
			<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="radio" name="rdoTopping" value="1" <%If agintTopping="1" Then Response.Write("checked") End If %> onclick="hidTopping.value=this.value">する&nbsp;
				<INPUT type="radio" name="rdoTopping" value="0" <%If agintTopping="0" Then Response.Write("checked") End If %> onclick="hidTopping.value=this.value">しない
				<INPUT type="hidden" name="hidTopping" value="<%=agintTopping%>">
			</TD>
		</TR>
		
		<!--【ﾃｷｽﾄ】表示優先順位-->
		<TR>
			<TD bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">表示優先順位</FONT></TD>
			<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="text" name="txtOrder" value="<%=aglngOrder%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 80px">
			</TD>
		</TR>
	</TABLE>
		
		<!--【hidden】引継項目-->
		<INPUT type="hidden" name="hidPhase">
		<INPUT type="hidden" name="hidTaisyo">
		<P>
		<TABLE align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<TR>
			<TD>
				<INPUT type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" 
				       onclick="if(afChkKakunin(1)){frmKakunin.hidPhase.value=12;frmKakunin.submit();}" id="button1" name="button1"></TD>
			<TD>
				<INPUT type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="afReset();"></TD>
    		<TD>
				<INPUT type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="afjWinClose();frmKakunin.hidPhase.value=13;frmKakunin.submit();" id="button2" name="button2"></TD>
			<TD>
				<INPUT type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afjWinClose();frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=1;frmKakunin.submit();" id="button2" name="btnCopyAdd"></TD>
		</TABLE>
	</FORM>
</TD></TR>
</TABLE>
</BODY>
</HTML>

<%

	asMeisaiHTML = True

End Function
%>

<%
Sub asDataUpdate()
'************************************************************************
'*  関数名　　: Sub asDataUpdate()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************	
Dim apstrFromDate               'ｸｰﾎﾟﾝ開始
Dim apstrToDate                 'ｸｰﾎﾟﾝ終了
Dim xIdx                        'ｲﾝﾃﾞｯｸｽ
Dim xTo
Dim xCnt
On Error Resume Next
	
	'設定対象CD
	aglngTaisyoCd=split(request("selTaisyo"),",")
	
	'ｸｰﾎﾟﾝ開始
'	If agintTirasiCoop = "0" Then
	If request("txtYear_S")<>"" Then
		apstrFromDate = Request("txtYear_S") & "/" & right("00" + Request("selMonth_S"),2) & "/" & right("00" + Request("selDate_S"),2)
	Else
	    apstrFromDate = "0000/00/00"
	End If

	'ｸｰﾎﾟﾝ終了
'	If agintTirasiCoop = "0" And request("txtYear_E")<>"" Then
	If request("txtYear_E")<>"" Then
		apstrToDate = Request("txtYear_E") & "/" & right("00" + Request("selMonth_E"),2) & "/" & right("00" + Request("selDate_E"),2)
	Else
		apstrToDate="9999/99/99"
	End If
	
	'優先順位
	If aglngOrder = "" Then
		aglngOrder = "9999"
	End If
	
	'登録時
	If agintPhase = "11" Then
		'ﾃﾞｰﾀ重複ﾁｪｯｸ
		If afTourokuChk() = False Then Exit Sub
	End If
	
	'**ﾄﾗﾝｻﾞｸｼｮﾝ開始**
	objConn.BeginTrans
	
	'**更新・削除時**
	If agintPhase = "12" Or agintPhase = "13" Then
	
		xStr = "		DELETE FROM "
		xStr = xStr & "		M_ｸｰﾎﾟﾝ "
		xStr = xStr & " WHERE "
		xStr = xStr & "		企業CD=" & aglngKigyoCd & " AND ｸｰﾎﾟﾝ番号 = " & aglngCouponCd
		
		objConn.execute xStr,xCnt
			
		If err<>0 Then
			Call csOutputLogTxt(Err.Number,"asInsert(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg50")
			Call csInsLog(1,xStr,xCnt,err.number,err.Description,False)
			objConn.RollbackTrans
			Call asDisplayMsg(999)
			Exit Sub
		Else
			Call csInsLog(1,xStr,xCnt,err.number,err.Description,False)
		End if

	End If
	
    '**登録・更新時**
	If agintPhase = "11" Or agintPhase = "12" Then

		If agintSetteiTaisyo = "2" Then
			xTo = 0
		Else
			xTo = Ubound(aglngTaisyoCd)
		End if
			
		For xIdx = 0 To xTo 
			
			xStr = "INSERT INTO M_ｸｰﾎﾟﾝ("
			xStr = xStr & "  企業CD, "
			xStr = xStr & "  業態CD, "
			xStr = xStr & "  店舗CD, "
			xStr = xStr & "  ｸｰﾎﾟﾝ番号, "
			xStr = xStr & "  ｸｰﾎﾟﾝ名称, "
			xStr = xStr & "  ｸｰﾎﾟﾝ対象, "
			xStr = xStr & "  ｸｰﾎﾟﾝ区分, "
			xStr = xStr & "  ｸｰﾎﾟﾝ内容, "
			xStr = xStr & "  ﾄｯﾋﾟﾝｸﾞ適用区分, "
			xStr = xStr & "  ﾁﾗｼ連携区分, "
			xStr = xStr & "  ﾁﾗｼ識別番号, "
			xStr = xStr & "  ｸｰﾎﾟﾝ開始, "
			xStr = xStr & "  ｸｰﾎﾟﾝ終了, "
			xStr = xStr & "  優先順位, "
			xStr = xStr & "  ﾕｰｻﾞID, "
			xStr = xStr & "  更新日付 "
			xStr = xStr & " )VALUES ( "
			xStr = xStr & aglngKigyoCd & ","
			Select Case agintSetteiTaisyo
				Case 0 '業態
					xStr = xStr & aglngTaisyoCd(xIdx) & ","
					xStr = xStr & "0," 
				Case 1 '店舗
					xStr = xStr & "0, "
					xStr = xStr & aglngTaisyoCd(xIdx) & ","
				Case 2 '全店
					xStr = xStr & "0,0, "
			End Select
			xStr = xStr & aglngCouponCd & ",'"
			xStr = xStr & agstrCouponNm & "', "
			xStr = xStr & agintCouponObj & ", "
			xStr = xStr & agintCouponKbn & ", "
			xStr = xStr & aglngCouponDet & ", "
			xStr = xStr & agintTopping & ", "
			xStr = xStr & agintTirasiCoop & ", "
			xStr = xStr & aglngSikibetuCd & ",'"
			xStr = xStr & apstrFromDate & "','"
			xStr = xStr & apstrToDate & "',"
			xStr = xStr & aglngOrder & ",'"
			xStr = xStr & aglngKigyoCd & "','"
			xStr = xStr & cfSetDatetime & "')"
	
			objConn.execute xStr,xCnt
					
			If err<>0 Then
				Call csOutputLogTxt(Err.Number,"asInsert(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg50")
				Call csInsLog(1,xStr,xCnt,err.number,err.Description,False)
				objConn.RollbackTrans
				Call asDisplayMsg(999)
				Exit Sub
			Else
				Call csInsLog(1,xStr,xCnt,err.number,err.Description,False)
			End if
	
		Next
	
	End If
	
	'**ｺﾐｯﾄ**
	objConn.CommitTrans
	
	Select Case agintPhase
	Case 11
		Call asDisplayMsg(5)
	Case 12
	    Call asDisplayMsg(6)
	Case 13
	    Call asDisplayMsg(7)
	End Select
	
End Sub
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
	Select case cfMkArraySearchData(xStr, ,agstrGetCouponData, False)
	Case SQL_SUCCESS 
	'ﾃﾞｰﾀ重複
		Call asDisplayMsgReturn(1)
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
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
Dim apstrMsg

	Select Case apintMsgCd
	Case 1
		apstrMsg = "業態マスタに必要なデータがありませんでした"
	Case 2
		apstrMsg = "店舗マスタに必要なデータがありませんでした"
	Case 3
		apstrMsg = "販促マスタに必要なデータがありませんでした"
	Case 4
		apstrMsg = "クーポン番号「" & aglngCouponCd & "」は他のユーザーにより削除されています"
	Case 5
		apstrMsg = "登録が終了しました"
	Case 6
		apstrMsg = "更新が終了しました"
	Case 7
		apstrMsg = "削除が終了しました"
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
End sub
%>

<%
Sub asDisplayMsgReturn(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsgReturn()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************
	Dim apstrMsg
	
	Select Case apintMsgCd
		Case 1
			apstrMsg = "クーポン番号「" & aglngCouponCd & "」はすでに登録されています"
	End Select

%>		
<BODY>
	<FORM action="meisai.asp" method="post" name="frmKakunin" target="fraMeisai">	
	<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><TR align="center"><TD NOWRAP align="center">
	<CENTER><FONT color="red"><STRONG><%=apstrMsg%></STRONG></FONT>
	<P>
		<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=submit1 name=submit1></CENTER></TD></TR>
	
	<!--【hidden】引継項目-->	
		<INPUT type="hidden" name="hidPhase" value="1">	
		<INPUT type="hidden" name="hidCouponCd" value="<% =aglngCouponCd%>">
		<INPUT type="hidden" name="txtCouponNm" value="<% =agstrCouponNm %>">
		<INPUT type="hidden" name="hidSetteiTaisyo" value="<% =agintSetteiTaisyo %>">
		<INPUT type="hidden" name="hidselTaisyoCd" value="<%=aglngTaisyoCd%> ">
		<INPUT type="hidden" name="hidCouponKbn" value="<% =agintCouponKbn %>">
		<INPUT type="hidden" name="txtCouponDet" value="<% =aglngCouponDet %>">
		<INPUT type="hidden" name="hidTirasiCoop" value="<% =agintTirasiCoop %>">	
		<INPUT type="hidden" name="txtYear_S"  value="<%=agintYear_S%>">
		<INPUT type="hidden" name="selMonth_S" value="<%=agintMonth_S%>">
		<INPUT type="hidden" name="selDate_S"  value="<%=agintDate_S%>">
		<INPUT type="hidden" name="txtYear_E"  value="<%=agintYear_E%>">
		<INPUT type="hidden" name="selMonth_E" value="<%=agintMonth_E%>">
		<INPUT type="hidden" name="selDate_E"  value="<%=agintDate_E%>">
		<INPUT type="hidden" name="hidCouponObj" value="<% =agintCouponObj %>">
		<INPUT type="hidden" name="hidTopping" value="<% =agintTopping %>">
		<INPUT type="hidden" name="txtOrder" value="<% =aglngOrder %>">
	
	</TABLE></FORM>
</BODY>
</HTML>
<%
End Sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/01 Rev 001 新規作成  by 北原
'************************************************************************

%>
<SCRIPT Language="JavaScript">
<!--
function afTaisyoDataSet(xValue)
{
// innerHTML(設定対象)
var xHTML = ""
<%	Dim xIdx%>
	switch(xValue){
		case 0:
			xHTML = "<TABLE WIDTH=580px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
			xHTML=xHTML+ "<TR><td width=100px bgcolor=<%=MASTER_TABLE_TITLE%>><FONT color=white>業態名</FONT></TD>"
			xHTML=xHTML+ "<TD bgcolor='<% = MASTER_TABLE_FIELD %>'>"
			xHTML=xHTML+ "<SELECT name=selTaisyo style='WIDTH: 100%;'size=4 multiple>"
			<% For xIdx=0 to aglngTotalGyotaiData-1	%>
				<% If (agstrGetGyotaiData(1,xIdx)<>"") Then	%>
					xHTML=xHTML+ "<OPTION value='<%=agstrGetGyotaiData(0,xIdx)%>' <%=agstrGetGyotaiData(2,xIdx)%>><%=agstrGetGyotaiData(1,xIdx)%></OPTION>"
				<% End If%>
			<% Next	%>	
			xHTML=xHTML+ "</SELECT></TD></TR></TABLE>"
			idTaisyoData.innerHTML=xHTML
			frmKakunin.hidSetteiTaisyo.value=xValue
			frmKakunin.hidTaisyo.value=xValue
			break;				
		case 1:
			xHTML = "<TABLE WIDTH=580px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
			xHTML=xHTML+ "<TR><td width=100px bgcolor=<%=MASTER_TABLE_TITLE%>><FONT color=white>店舗名</FONT></TD>"
			xHTML=xHTML+ "<TD bgcolor=<% = MASTER_TABLE_FIELD %>>"
			xHTML=xHTML+ "<SELECT name=selTaisyo style='WIDTH: 82%;'size=4 multiple>"
			<% For xIdx=0 to aglngTotalTenpoData-1 %>
				<% If agstrGetTenpoData(1,xIdx)<>"" then %>
						xHTML=xHTML+ "<option value='<%=agstrGetTenpoData(0,xIdx)%>' <%=agstrGetTenpoData(2,xIdx)%>><%=agstrGetTenpoData(1,xIdx)%>"
				<% End If%>
			<% Next	%>
			xHTML=xHTML+ "</SELECT>"
			xHTML=xHTML+ "<INPUT align='center' type='button' width='120px' name='btnTenp' value='店舗検索' onclick=\"afjWinClose();csOpenTenpoSubWinS_multiChk('frmKakunin.selTaisyo',<%=aglngKigyoCd%>,'<%=agstrKitenbi%>',0,0,'','undefined',4);\">"
			xHTML=xHTML+ "</TD></TR></TABLE>"
			idTaisyoData.innerHTML=xHTML
			frmKakunin.hidSetteiTaisyo.value=xValue
			frmKakunin.hidTaisyo.value=xValue
			break;
		case 2:
			if (frmKakunin.hidTaisyo.value!=''){
				frmKakunin.selTaisyo.disabled = true;}
			if (frmKakunin.hidTaisyo.value==1){
				frmKakunin.btnTenp.disabled = true;}
			afjWinClose();
			frmKakunin.hidSetteiTaisyo.value=xValue
			break;
	}
}

function afCouponDetSet(xValue)
{
// innerHTML(ｸｰﾎﾟﾝ内容)
var xHTML = ""
	switch(xValue){
		case 0:
			xHTML = "<TABLE WIDTH=580px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
			xHTML=xHTML+ "<TR><td width=100px bgcolor=<%=MASTER_TABLE_TITLE%>><FONT color=white>クーポン内容</FONT></TD>"
			xHTML=xHTML+ "<TD bgcolor='<% = MASTER_TABLE_FIELD %>'>"
			xHTML=xHTML+ "<INPUT type='text' name='txtCouponDet' value='<%=aglngCouponDet%>' maxlength='5' style='text-align:right; HEIGHT: 20px; WIDTH: 80px'>&nbsp&nbsp;％引き"
			xHTML=xHTML+ "</TD></TR></TABLE>"
			idCouponDeta.innerHTML=xHTML
			break;				
		case 1:
			xHTML = "<TABLE WIDTH=580px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
			xHTML=xHTML+ "<TR><td width=100px bgcolor=<%=MASTER_TABLE_TITLE%>><FONT color=white>クーポン内容</FONT></TD>"
			xHTML=xHTML+ "<TD bgcolor='<% = MASTER_TABLE_FIELD %>'>"
			xHTML=xHTML+ "<INPUT type='text' name='txtCouponDet' value='<%=aglngCouponDet%>' maxlength='5' style='text-align:right; HEIGHT: 20px; WIDTH: 80px'>&nbsp&nbsp;円引き"
			xHTML=xHTML+ "</TD></TR></TABLE>"
			idCouponDeta.innerHTML=xHTML
			break;
	}
}

function afTirasiDataSet(xValue)
{
// innerHTML(ﾁﾗｼ連携)
var xHTML = ""
var xTirasiCDFlg

	switch(xValue){
		case 0:
			xTirasiCDFlg = 0
			xHTML = "<TABLE WIDTH=580px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
			xHTML=xHTML+ "<TR><td width=100px bgcolor=<%=MASTER_TABLE_TITLE%>><FONT color=white>チラシ連携</FONT></TD>"
			xHTML=xHTML+ "<TD bgcolor='<% = MASTER_TABLE_FIELD %>'>"
			xHTML=xHTML+ "<INPUT type='radio' name='rdoTirasiCoop' value='0' <%If Cint(agintTirasiCoop)=0 Then Response.Write("checked") End If %> onclick='hidTirasiCoop.value=this.value;afTirasiCoopSet(this.value)'>無し&nbsp&nbsp;"
			xHTML=xHTML+ "<INPUT type='radio' name='rdoTirasiCoop' value='1' <%If Cint(agintTirasiCoop)=1 Then Response.Write("checked") End If %> onclick='hidTirasiCoop.value=this.value;afTirasiCoopSet(this.value)'>有り&nbsp&nbsp;"	
			xHTML=xHTML+ "<INPUT type='hidden' name='hidTirasiCoop' value='<%=agintTirasiCoop%>'>"
			xHTML=xHTML+ "<INPUT type='text' name='txtSikibetuCd' <%If Clng(aglngSikibetuCd)=0 Then %> value='' <%Else%> value='<%=aglngSikibetuCd%>' <%End If%> maxlength='8' style='text-align:right; HEIGHT: 20px; WIDTH: 80px'>&nbsp;"
			xHTML=xHTML+ "<SELECT name=selSikibetuCd style='WIDTH: 277px;' onchange='afSikibetuCdSet(this.value);'>"
			<% For xIdx=0 to aglngTotalTirasiGData-1 %>
				<%If Clng(aglngSikibetuCd)=Clng(agstrGetTirasiGData(0,xIdx)) Then %>
					xTirasiCDFlg = 1
				<%End If%>
				xHTML=xHTML+ "<OPTION value='<%=agstrGetTirasiGData(0,xIdx)%>' <%If Clng(aglngSikibetuCd)=Clng(agstrGetTirasiGData(0,xIdx)) Then Response.Write("selected") End If %>><%=agstrGetTirasiGData(1,xIdx)%></OPTION>"		
			<% Next	%>	
			xHTML=xHTML+ "</SELECT></TD></TR></TABLE>"
			idTirasiData.innerHTML=xHTML
			frmKakunin.hidSetteiTaisyo.value=xValue
			afTirasiCoopSet(frmKakunin.hidTirasiCoop.value);
			if (xTirasiCDFlg==0) {
				afSikibetuCdSet(0);
			}
			break;				
		case 1:
			xTirasiCDFlg = 0
			xHTML = "<TABLE WIDTH=580px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
			xHTML=xHTML+ "<TR><td width=100px bgcolor=<%=MASTER_TABLE_TITLE%>><FONT color=white>チラシ連携</FONT></TD>"
			xHTML=xHTML+ "<TD bgcolor='<% = MASTER_TABLE_FIELD %>'>"
			xHTML=xHTML+ "<INPUT type='radio' name='rdoTirasiCoop' value='0' <%If Cint(agintTirasiCoop)=0 Then Response.Write("checked") End If %> onclick='hidTirasiCoop.value=this.value;afTirasiCoopSet(this.value)'>無し&nbsp&nbsp;"
			xHTML=xHTML+ "<INPUT type='radio' name='rdoTirasiCoop' value='1' <%If Cint(agintTirasiCoop)=1 Then Response.Write("checked") End If %> onclick='hidTirasiCoop.value=this.value;afTirasiCoopSet(this.value)'>有り&nbsp&nbsp;"	
			xHTML=xHTML+ "<INPUT type='hidden' name='hidTirasiCoop' value='<%=agintTirasiCoop%>'>"
			xHTML=xHTML+ "<INPUT type='text' name='txtSikibetuCd' <%If Clng(aglngSikibetuCd)=0 Then %> value='' <%Else%> value='<%=aglngSikibetuCd%>' <%End If%> maxlength='8' style='text-align:right; HEIGHT: 20px; WIDTH: 80px'>&nbsp;"		
			xHTML=xHTML+ "<SELECT name=selSikibetuCd style='WIDTH: 277px;' onchange='afSikibetuCdSet(this.value);'>"
			<% For xIdx=0 to aglngTotalTirasiTData-1 %>
				<%If Clng(aglngSikibetuCd)=Clng(agstrGetTirasiTData(0,xIdx)) Then %>
					xTirasiCDFlg = 1
				<%End If%>
				xHTML=xHTML+ "<OPTION value='<%=agstrGetTirasiTData(0,xIdx)%>' <%If Clng(aglngSikibetuCd)=Clng(agstrGetTirasiTData(0,xIdx)) Then Response.Write("selected") End If %>><%=agstrGetTirasiTData(1,xIdx)%></OPTION>"
			<% Next	%>	
			xHTML=xHTML+ "</SELECT></TD></TR></TABLE>"
			idTirasiData.innerHTML=xHTML
			frmKakunin.hidSetteiTaisyo.value=xValue
			afTirasiCoopSet(frmKakunin.hidTirasiCoop.value);
			if (xTirasiCDFlg==0) {
				afSikibetuCdSet(0);
			}
			break;
		case 2:
			xTirasiCDFlg = 0
			xHTML = "<TABLE WIDTH=580px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
			xHTML=xHTML+ "<TR><td width=100px bgcolor=<%=MASTER_TABLE_TITLE%>><FONT color=white>チラシ連携</FONT></TD>"
			xHTML=xHTML+ "<TD bgcolor='<% = MASTER_TABLE_FIELD %>'>"
			xHTML=xHTML+ "<INPUT type='radio' name='rdoTirasiCoop' value='0' <%If Cint(agintTirasiCoop)=0 Then Response.Write("checked") End If %> onclick='hidTirasiCoop.value=this.value;afTirasiCoopSet(this.value)'>無し&nbsp&nbsp;"
			xHTML=xHTML+ "<INPUT type='radio' name='rdoTirasiCoop' value='1' <%If Cint(agintTirasiCoop)=1 Then Response.Write("checked") End If %> onclick='hidTirasiCoop.value=this.value;afTirasiCoopSet(this.value)'>有り&nbsp&nbsp;"	
			xHTML=xHTML+ "<INPUT type='hidden' name='hidTirasiCoop' value='<%=agintTirasiCoop%>'>"
			xHTML=xHTML+ "<INPUT type='text' name='txtSikibetuCd' <%If Clng(aglngSikibetuCd)=0 Then %> value='' <%Else%> value='<%=aglngSikibetuCd%>' <%End If%> maxlength='8' style='text-align:right; HEIGHT: 20px; WIDTH: 80px'>&nbsp;"
			xHTML=xHTML+ "<SELECT name=selSikibetuCd style='WIDTH: 277px;' onchange='afSikibetuCdSet(this.value);'>"
			<% For xIdx=0 to aglngTotalTirasiAData-1 %>
				<%If Clng(aglngSikibetuCd)=Clng(agstrGetTirasiAData(0,xIdx)) Then %>
					xTirasiCDFlg = 1
				<%End If%>
				xHTML=xHTML+ "<OPTION value='<%=agstrGetTirasiAData(0,xIdx)%>' <%If Clng(aglngSikibetuCd)=Clng(agstrGetTirasiAData(0,xIdx)) Then Response.Write("selected") End If %>><%=agstrGetTirasiAData(1,xIdx)%></OPTION>"
			<% Next	%>
			xHTML=xHTML+ "</SELECT></TD></TR></TABLE>"
			idTirasiData.innerHTML=xHTML
			frmKakunin.hidSetteiTaisyo.value=xValue
			afTirasiCoopSet(frmKakunin.hidTirasiCoop.value);
			if (xTirasiCDFlg==0) {
				afSikibetuCdSet(0);
			}
			break;
	}
}

//-->
</SCRIPT>
<%
End Sub
%>

<%
Sub asJavascript()
'************************************************************************
'*  関数名　　: asJavascript
'*  版数　　　: 001
'*  機能概要　: asJavascript
'*  引数　　　: 無し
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

//ｸｰﾎﾟﾝ区分・ｸｰﾎﾟﾝ対象によるﾄｯﾋﾟﾝｸﾞ適用の制御
function afToppingSet(xValue,xValue2){
	if (xValue==0&&xValue2==1){
		frmKakunin.rdoTopping[0].disabled=false;
		frmKakunin.rdoTopping[1].disabled=false;
	}else{
		frmKakunin.hidTopping.value=0;
		frmKakunin.rdoTopping[1].checked=true;
		frmKakunin.rdoTopping[0].disabled=true;
		frmKakunin.rdoTopping[1].disabled=true;
	}
}

//ﾁﾗｼ連携によるﾁﾗｼ連携ﾘｽﾄ・期間の制御
function afTirasiCoopSet(xValue){
	if (xValue==0){
		frmKakunin.selSikibetuCd[0].selected=true;
		frmKakunin.selSikibetuCd.disabled=true;
		frmKakunin.txtSikibetuCd.value='';
		frmKakunin.txtSikibetuCd.disabled=true;
		
		frmKakunin.txtYear_S.value='<%=agintYear_S%>';
		frmKakunin.selMonth_S[<%=agintMonth_S%>].selected=true;
		frmKakunin.selDate_S[<%=agintDate_S%>].selected=true;
		frmKakunin.txtYear_E.value='<%=agintYear_E%>';
		frmKakunin.selMonth_E[<%=agintMonth_E%>].selected=true;
		frmKakunin.selDate_E[<%=agintDate_E%>].selected=true;
	}else{
	
		frmKakunin.selSikibetuCd.disabled=false;
		frmKakunin.txtSikibetuCd.disabled=false;
		frmKakunin.selSikibetuCd.value='<%=aglngSikibetuCd%>';
		<% if trim(aglngSikibetuCd) <> "0" then%>
			frmKakunin.txtSikibetuCd.value='<%=aglngSikibetuCd%>';
		<%else%> 
			frmKakunin.txtSikibetuCd.value='';
		<%end if%>
		frmKakunin.txtYear_S.value='<%=agintYear_S_C%>';
		frmKakunin.selMonth_S[<%=agintMonth_S_C%>].selected=true;
		frmKakunin.selDate_S[<%=agintDate_S_C%>].selected=true;
		frmKakunin.txtYear_E.value='<%=agintYear_E_C%>';
		frmKakunin.selMonth_E[<%=agintMonth_E_C%>].selected=true;
		frmKakunin.selDate_E[<%=agintDate_E_C%>].selected=true;
	}
}

//ﾁﾗｼ連携による識別CDの制御
function afSikibetuCdSet(xValue){
	if (xValue==0){
		frmKakunin.txtSikibetuCd.value='';
	}else{
		frmKakunin.txtSikibetuCd.value=xValue;
	}
}

//複写登録時のｾｯﾄ内容
function afCompare(xMoto, xNow){
	if (xMoto!=xNow) {
		return false;
	}
	return true;
}

//入力ﾘｾｯﾄ
function afReset()
{
	frmKakunin.reset();
	afTaisyoDataSet(<%=agintSetteiTaisyo%>);
	afTirasiCoopSet(<%=agintTirasiCoop%>);
	afToppingSet(<%=agintCouponKbn%>,<%=agintCouponObj%>);
	afSikibetuCdSet(<%=aglngSikibetuCd%>);
	afjWinClose();
}

//更新データチェック
function afChkKakunin(xBtnPhase)
{
	<%'xBtnPhase : 0=登録,1=更新)%>

	//**ｸｰﾎﾟﾝ番号**
	if (xBtnPhase==0){	
		if (csFuncIsBlank(frmKakunin.hidCouponCd,'クーポン番号')==false){return false;}
	}
	if (csFuncToHankaku(frmKakunin.hidCouponCd)==false){return false;}
	<% csIsNumeric "frmKakunin.hidCouponCd" %>
	if (ChkMinus(frmKakunin.hidCouponCd)==false){return false;}
	if (csFuncChkLength(frmKakunin.hidCouponCd,8)==false){return false;}
	if (eval(frmKakunin.hidCouponCd.value)==0){
		alert("クーポン番号=0は設定できません");
		frmKakunin.hidCouponCd.focus();
		return false;
	}
	
	//**ｸｰﾎﾟﾝ名称**
	<% csChkSQL "document.frmKakunin.txtCouponNm" %>
	if (csFuncIsBlank(frmKakunin.txtCouponNm,'クーポン名称')==false){return false;}
	if (csFuncChkLength(frmKakunin.txtCouponNm,50)==false){return false;}
	
	//**設定対象(業態)**
	if (frmKakunin.hidSetteiTaisyo.value==0){
		if (frmKakunin.selTaisyo.value==""){
			alert("業態を選択して下さい");
			frmKakunin.selTaisyo.focus();
			return false;
		}
	}
	
	//**設定対象(店舗)**
	if (frmKakunin.hidSetteiTaisyo.value==1){
		if (frmKakunin.selTaisyo.value==""){
			alert("店舗を選択して下さい");
			frmKakunin.selTaisyo.focus();
			return false;
		}
	}
	
	//**ｸｰﾎﾟﾝ内容**
	if (csFuncIsBlank(frmKakunin.txtCouponDet,'クーポン内容')==false){return false;}
	<% csIsNumeric "document.frmKakunin.txtCouponDet" %>
	if (csFuncToHankaku(frmKakunin.txtCouponDet)==false){return false;}
	if (ChkMinus(frmKakunin.txtCouponDet)==false){return false;}
	if (frmKakunin.rdoCouponKbn[0].checked==true){
		if (frmKakunin.txtCouponDet.value==0){
			alert("0％は入力ができません");
			frmKakunin.txtCouponDet.focus();
			return false;}
		if (frmKakunin.txtCouponDet.value>100){
			alert("100％以下の値を入力してください");
			frmKakunin.txtCouponDet.focus();
			return false;}
		//if (csFuncIsNumeric2(frmKakunin.txtCouponDet,2,0)==false){return false;}
	}
	if (frmKakunin.rdoCouponKbn[1].checked==true){
		if (frmKakunin.txtCouponDet.value==0){
			alert("0円は入力ができません");
			frmKakunin.txtCouponDet.focus();
			return false;}
		if (frmKakunin.txtCouponDet.value<1){
			alert("1円より大きい値を入力してください");
			frmKakunin.txtCouponDet.focus();
			return false;}
		if (frmKakunin.txtCouponDet.value>99999){
			alert("99,999円より小さい値を入力してください");
			frmKakunin.txtCouponDet.focus();
			return false;
		}
		if (csFuncIsNumeric2(frmKakunin.txtCouponDet,5,0)==false){return false;}
	}
	
	//**ﾁﾗｼ連携**
	if (frmKakunin.rdoTirasiCoop[1].checked==true){
		if (frmKakunin.txtSikibetuCd.value==''){
			alert("販促チラシを入力してください");
			frmKakunin.txtSikibetuCd.focus();
			return false;
		}
	}
	
	//**期間**
	//年部分全角→半角
	if (csFuncToHankaku(frmKakunin.txtYear_S)==false){return false;}
	if (csFuncToHankaku(frmKakunin.txtYear_E)==false){return false;}
	//数値ﾁｪｯｸ
	<% csIsNumeric "document.frmKakunin.txtYear_S" %>
	<% csIsNumeric "document.frmKakunin.txtYear_E" %>
	//ﾏｲﾅｽ値ﾁｪｯｸ
	if (ChkMinus(frmKakunin.txtYear_S)==false){return false;}
	if (ChkMinus(frmKakunin.txtYear_E)==false){return false;}
	//日付入力有無ﾁｪｯｸ
	if (frmKakunin.hidTirasiCoop.value==0){
		//(ﾁﾗｼ連携無し→開始日付必須)
		if (frmKakunin.txtYear_S.value=="" || frmKakunin.selMonth_S.value=="" || frmKakunin.selDate_S.value==""){
			if (frmKakunin.txtYear_S.value==""){
				alert("開始日付を入力して下さい");
				frmKakunin.txtYear_S.focus();
				return false;
			}
			if (frmKakunin.selMonth_S.value==""){
				alert("開始日付を選択して下さい");
				frmKakunin.selMonth_S.focus();
				return false;
			}
			if (frmKakunin.selDate_S.value==""){
				alert("開始日付を選択して下さい");
				frmKakunin.selDate_S.focus();
				return false;
			}			
			//文字数ﾁｪｯｸ
			if (frmKakunin.txtYear_S.value.length!=4){
				alert("開始年数が適切ではありません");
				frmKakunin.txtYear_S.focus();	
				return false;
			}
		}
	}
	if (frmKakunin.txtYear_E.value!="" || frmKakunin.selMonth_E.value!="" || frmKakunin.selDate_E.value!=""){
		if (frmKakunin.txtYear_E.value==""){
			alert("終了日付を入力して下さい");
			frmKakunin.txtYear_E.focus();
			return false;
		}
		if (frmKakunin.selMonth_E.value==""){
			alert("終了日付を選択して下さい");
			frmKakunin.selMonth_E.focus();
			return false;
		}
		if (frmKakunin.selDate_E.value==""){
			alert("終了日付を選択して下さい");
			frmKakunin.selDate_E.focus();
			return false;
		}
		//文字数ﾁｪｯｸ
		if (frmKakunin.txtYear_E.value.length!=4){
			alert("終了年数が適切ではありません");
			frmKakunin.txtYear_E.focus();
			return false;
		}
	}
	//日付妥当性ﾁｪｯｸ
	if (frmKakunin.txtYear_S.value!=""){
		<% csChkDate "frmKakunin.txtYear_S","frmKakunin.selMonth_S","frmKakunin.selDate_S" %>
	}
	if (frmKakunin.txtYear_E.value!=""){
		<% csChkDate "frmKakunin.txtYear_E","frmKakunin.selMonth_E","frmKakunin.selDate_E" %>
	}
	//日付範囲ﾁｪｯｸ
	<% csDatecompare "frmKakunin.txtYear_S","frmKakunin.selMonth_S","frmKakunin.selDate_S","frmKakunin.txtYear_E","frmKakunin.selMonth_E","frmKakunin.selDate_E" %>

	
	//**優先順位**
	<% csIsNumeric "document.frmKakunin.txtOrder" %>
	if (csFuncToHankaku(frmKakunin.txtOrder)==false){return false;}
	if (ChkMinus(frmKakunin.txtOrder)==false){return false;}
	if (csFuncIsNumeric2(frmKakunin.txtOrder,4,0)==false){return false;}
	if (frmKakunin.txtOrder.value!=''&&frmKakunin.txtOrder.value < 1){
		alert("1位より大きい値を入力してください");
		frmKakunin.txtOrder.focus();
	return false;}

	afjWinClose();
		
	return true;
}

<% call csFuncIsBlank%>
<% call csFuncIsNumeric2%>
<% call csFuncToHankaku%>
<% call csFuncChkDate%>
<% call csFuncChkLength%>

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
