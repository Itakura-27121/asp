<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Buffer = TRUE%>
<%
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2004/04/06 Ver 001 版数を001とする  by toho大森
'*              : 2010/05/28 Ver 002 SVF化、閉店店舗対応 by 鈴木
'*              : 2010/08/24 Rev 10.8.24 買掛締なしかつ前回の締情報が存在しない場合のバグ修正 by M.Iiduka
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
	Dim apintError				'エラーコード
	Dim apstrSessionID			'SESSIONID
	Dim apstrSysDate			'ｼｽﾃﾑ日付
	Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
	Dim aplngLogonTenpoCd		'ﾛｸﾞｵﾝ店舗CD
	'前画面入力値
	Dim aplngReqSelKigyoCd		'選択企業CD(0:選択無し、それ以外は選択企業CD)
	Dim apstrReqSelDate			'対象日
	Dim apintReqMeisaiType		'明細形式(0:FC企業毎 1:支払先別合計)
	'企業ループ処理用変数
	Dim aplngLoopKigyoDataCnt
	Dim aparrLoopKigyoDataTbl()
	Dim aplngLoopKigyoCd
	Dim apstrLoopTenpoCdCSV
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.document.imgKensaku.src="../images/preview.gif";
}

-->
</script>
</head>
<%
	'メイン
	Call asMain	
%>

<%
Sub asMain()
	Dim xIdx
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'***** 進捗バー 初期化 *****
	apcntStatus=20
	Call csSetPGSTATUS_H()
	
	
	'ｾｯｼｮﾝ値・前画面入力値の取得
	apstrSessionID     = SESSION.SessionID
	apstrSysDate       = cfSetDatetime()
	aplngLogonKigyoCd  = CLng(Trim(CStr(Request("hidKigyoCd"))))	'ﾛｸﾞｵﾝ企業CD
	aplngLogonTenpoCd  = CLng(Trim(CStr(Session("wk_BrcCd"))))		'ﾛｸﾞｵﾝ店舗CD
	aplngReqSelKigyoCd = CLng(Trim(CStr(Request("selKigyo"))))		'選択企業CD
	apintReqMeisaiType = CInt(Trim(CStr(Request("hidMeisaiType"))))	'明細形式
	'対象日
	apstrReqSelDate    = Trim(CStr(Request("Taisyo_Year"))) & "/" & Trim(CStr(Request("Taisyo_Month"))) & "/" & Trim(CStr(Request("Taisyo_Day")))
	
	
	'DB接続
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):DB接続エラー(" & err.Description & ")", "Error","gkr200")
		apintError = 99
		Call asErrorHTML()
		Exit Sub
	End If
	
	'***** 進捗バー +1 *****
	Call csSetPGSTATUS_Bar(1)
	
	
	'処理対象企業の一覧を取得
	If Not afGetTargetKigyo Then
		Call cfCloseDatabase
		Call asErrorHTML()
		Exit Sub
	End If
	
	'***** 進捗バー +1 *****
	Call csSetPGSTATUS_Bar(1)
	
	
	'対象企業毎にデータ作成を行う
	For xIdx = 0 To UBound(aparrLoopKigyoDataTbl, 2)
		
		'ループ変数の初期化
		aplngLoopKigyoCd = CLng(Trim(CStr(aparrLoopKigyoDataTbl(0, xIdx))))
		apstrLoopTenpoCdCSV = ""
		
		'ワークデータ作成処理実行
		If Not afCreateWorkData() Then
			Call cfCloseDatabase
			Call asErrorHTML()
			Exit Sub
		End If
		
	Next
	
	'ワークデータの更新
	If Not afUpdateWorkData Then
		Call cfCloseDatabase
		Call asErrorHTML()
		Exit Sub
	End If
	
	'***** 進捗バー +1 *****
	Call csSetPGSTATUS_Bar(1)
	
	
	'レポート表示
	If Not afOpenRpt Then
		Call cfCloseDatabase
		Call asErrorHTML()
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afGetTargetKigyo()
'************************************************************************
'*  関数名　　: Function afGetTargetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 処理対象企業の配列を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: 2010/05/28 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
	afGetTargetKigyo = False
	
	xSql = ""
	xSql = xSql & "SELECT DISTINCT 企業CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE FCｵｰﾅｰ企業CD = " & aplngLogonKigyoCd
	If aplngReqSelKigyoCd <> 0 Then
		xSql = xSql & "   AND 企業CD = " & aplngReqSelKigyoCd
	End If
	xSql = xSql & " ORDER BY 企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngLoopKigyoDataCnt, aparrLoopKigyoDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTargetKigyo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 1
			Exit Function
	End Select
	
	'正常終了
	afGetTargetKigyo = True
End Function
%>

<%
Function afCreateWorkData()
'************************************************************************
'*  関数名　　: Function afCreateWorkData() 
'*  版数　　　: 001
'*  機能概要　: ワークデータ作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 田中
'*  更新履歴　: 2010/08/24 Rev 10.8.24 買掛締なしかつ前回の締情報が存在しない場合のバグ修正 by M.Iiduka
'************************************************************************
	Dim xIdx
	Dim xJdx
	Dim xSql
	Dim xstrTemp
	Dim xlngTempDataCnt
	Dim xarrTempDataTbl()
	'仕入先ループ処理用変数
	Dim xlngShiireDataCnt
	Dim xarrShiireDataTbl()
	Dim xlngLoopShiireCd			'仕入先CD
	Dim xstrLoopShiireNm			'仕入先略称
	Dim xintLoopShimeDay			'締日
	Dim xstrLoopDummyKaikakeDate	'ダミー買掛年月日
	Dim xstrLoopKaikakeShimeDate	'買掛締年月日
	Dim xstrLoopZenShimeDate		'前回締年月日
	Dim xstrLoopShimeDate			'今回締年月日
	'前回額
	Dim xlngLoopZenShiharai			'前回支払額
	Dim xlngLoopZenShiire			'前回仕入額
	Dim xlngLoopZenShiireSotoZei	'前回仕入外税対象額
	Dim xlngLoopZenShiireSyouhiZei	'前回仕入消費税額
	Dim xlngLoopZenZandaka			'前回残高
	'今回額
	Dim xlngLoopShiharai			'今回支払額
	Dim xlngLoopShiire				'今回仕入額
	Dim xlngLoopShiireSotoZei		'今回仕入外税対象額
	Dim xlngLoopShiireSyouhiZei		'今回仕入消費税額
	Dim xlngLoopZandaka				'今回残高
	
	afCreateWorkData = False
	
	'-----------------------------------------
	' 対象企業のFC店舗抽出
	'-----------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aplngLoopKigyoCd
	xSql = xSql & "   AND FCｵｰﾅｰ企業CD = " & aplngLogonKigyoCd
	xSql = xSql & " ORDER BY 店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xlngTempDataCnt, xarrTempDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afCreateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'対象データ無しの場合
			If aplngReqSelKigyoCd <> 0 Then
				'選択企業が有る場合、エラー終了
				apintError = 1
			Else
				'選択企業無しの場合、エラー終了とせず次企業の処理へ移る
				afCreateWorkData = True
			End If
			Exit Function
	End Select
	
	'取得データをCSV化する
	For xIdx = 0 To UBound(xarrTempDataTbl, 2)
		If apstrLoopTenpoCdCSV <> "" Then
			apstrLoopTenpoCdCSV = apstrLoopTenpoCdCSV & ","
		End If
		apstrLoopTenpoCdCSV = apstrLoopTenpoCdCSV & Trim(xarrTempDataTbl(0, xIdx))
	Next
		

	'----------------------------------------------------
	' M_企業仕入先存在チェック：親企業に仕入先が存在するか
	'----------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       M_企業仕入先.仕入先CD"
	xSql = xSql & "     , 仕入先略称"
	xSql = xSql & "     , 締日"
	xSql = xSql & "  FROM M_企業仕入先"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗仕入先選択"
	xSql = xSql & "    ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
	xSql = xSql & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
	xSql = xSql & " WHERE M_企業仕入先.企業CD = " & aplngLoopKigyoCd
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業仕入先.仕入先CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xlngShiireDataCnt, xarrShiireDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afCreateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'仕入先無しの場合
			If aplngReqSelKigyoCd <> 0 Then
				'選択企業が有る場合、エラー終了
				apintError = 2
			Else
				'選択企業無しの場合、エラー終了とせず次企業の処理へ移る
				afCreateWorkData = True
			End If
			Exit Function
	End Select
	
	'企業仕入先データ毎に残高集計
	'▼▼▼▼▼▼ 仕入先LOOP ▼▼▼▼▼▼
	For xIdx = 0 To UBound(xarrShiireDataTbl, 2)
		
		'ループ変数の初期化
		xstrLoopDummyKaikakeDate = ""
		xstrLoopKaikakeShimeDate = ""
		xstrLoopZenShimeDate = ""
		xstrLoopShimeDate = ""
		'前回額
		xlngLoopZenShiharai = 0
		xlngLoopZenShiire = 0
		xlngLoopZenShiireSotoZei = 0
		xlngLoopZenShiireSyouhiZei = 0
		xlngLoopZenZandaka = 0
		'今回額
		xlngLoopShiharai = 0
		xlngLoopShiire = 0
		xlngLoopShiireSotoZei = 0
		xlngLoopShiireSyouhiZei = 0
		xlngLoopZandaka = 0
		
		'ループ変数に仕入先別のデータをセット
		xlngLoopShiireCd = CLng(Trim(CStr(xarrShiireDataTbl(0, xIdx))))
		xstrLoopShiireNm = Trim(CStr(xarrShiireDataTbl(1, xIdx)))
		xintLoopShimeDay = CInt(Trim(CStr(xarrShiireDataTbl(2, xIdx))))
		
		
		'-----------------------------------------
		' 前回締日を求める
		'-----------------------------------------
		'対象日と同月の締年月日を求める
		If xintLoopShimeDay = 99 Then
			'月末の場合
			xstrLoopShimeDate = Format(DateAdd("d", -1, DateAdd("m", 1, Left(apstrReqSelDate,8) & "01")), "yyyy/mm/dd")
		Else
			'月末以外の場合
			xstrLoopShimeDate = Format(Left(apstrReqSelDate, 8) & RIGHT("0" & CStr(xintLoopShimeDay), 2), "yyyy/mm/dd")
		End If
		'対象日より過去で直近の締年月日(前回締年月日)を求める
		If apstrReqSelDate > xstrLoopShimeDate	Then
			'対象日より過去の場合
			xstrLoopZenShimeDate=xstrLoopShimeDate
		Else
			'対象日より後日の場合、前月の締日を求める
			If xintLoopShimeDay = 99 Then
				'月末の場合
				xstrLoopZenShimeDate = Format(DateAdd("d", -1, Left(xstrLoopShimeDate, 8) & "01"), "yyyy/mm/dd")
			Else
				'月末以外の場合
				xstrLoopZenShimeDate = Format(DateAdd("m", -1, xstrLoopShimeDate), "yyyy/mm/dd")
			End If
		End If
		
		
		'-----------------------------------------
		' ダミーの買掛締年月日を求める
		'-----------------------------------------
		'月末日を算出
		xstrTemp=Format(DateAdd("d", -1, DateAdd("m", 1, Left(apstrReqSelDate, 8) & "01")), "yyyy/mm/dd")
		If apstrReqSelDate=xstrTemp Then
			'対象日が月末日の場合、ダミーのデータを「99」にセット
			xstrLoopDummyKaikakeDate = Left(apstrReqSelDate, 8) & "99"
		Else
			'それ以外の場合
			xstrLoopDummyKaikakeDate = apstrReqSelDate
		End If
		
		
		'-----------------------------------------------------
		' S_FC買掛締Fのデータを取得
		' (買掛締年月日が対象日と等しい場合、「前月買掛残高」を取得)
		'-----------------------------------------------------
		xSql = ""
		xSql = xSql & "SELECT 買掛締年月日"
		xSql = xSql & "     , IsNull(前月買掛残高, 0)"
		xSql = xSql & "  FROM S_FC買掛締F"
		xSql = xSql & " WHERE FCｵｰﾅｰ企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "   AND 企業CD = " & aplngLoopKigyoCd
		xSql = xSql & "   AND 仕入先CD = " & xlngLoopShiireCd
		xSql = xSql & "   AND 買掛締年月日 >= '" & xstrLoopDummyKaikakeDate & "'"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xlngTempDataCnt, xarrTempDataTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afCreateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
				apintError = 99
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
				xlngLoopZenZandaka = 0
			Case Else
				xlngLoopZenZandaka = CLng(Trim(CStr(xarrTempDataTbl(1, 0))))
		End Select
		
		
		'--------------------------------------
		' 	★★締日に締情報が存在しない場合★★ 	
		' →再度S_FC買掛締Fを読んで必要なデータを取得 	
		' [締日に締情報がある場合は次のif文を通らない]  
		'--------------------------------------
		If xlngLoopZenZandaka = 0 Then
			'--------------------------------------------------------------------
			' 「前期買掛残高」のデータが「0」の場合、S_FC買掛締Fのデータを取得						    		             
			'	(買掛締年月日が対象日に直近のデータを取得,但し対象日が締日の場合を含まない)  
			'--------------------------------------------------------------------
			xSql = ""	
			xSql = xSql & "SELECT S_FC買掛締F.買掛締年月日"
			xSql = xSql & "     , IsNull(S_FC買掛締F.当月買掛残高, 0)"
			xSql = xSql & "  FROM S_FC買掛締F"
			xSql = xSql & "     , (SELECT MAX(企業CD) AS 企業CD"
			xSql = xSql & "             , MAX(仕入先CD) AS 仕入先CD"
			xSql = xSql & "             , MAX(買掛締年月日) AS 買掛締年月日"
			xSql = xSql & "          FROM (SELECT 企業CD"
			xSql = xSql & "                     , 仕入先CD"
			xSql = xSql & "                     , 買掛締年月日"
			xSql = xSql & "                  FROM S_FC買掛締F"
			xSql = xSql & "                 WHERE FCｵｰﾅｰ企業CD = " & aplngLogonKigyoCd
			xSql = xSql & "                   AND 企業CD = " & aplngLoopKigyoCd
			xSql = xSql & "                   AND 仕入先CD = " & xlngLoopShiireCd
			xSql = xSql & "                   AND 買掛締年月日 < '" & xstrLoopDummyKaikakeDate & "'"
			xSql = xSql & "               ) AS FC買掛締"
			xSql = xSql & "       ) FC買掛締F"
			xSql = xSql & " WHERE S_FC買掛締F.企業CD = FC買掛締F.企業CD"
			xSql = xSql & "   AND S_FC買掛締F.仕入先CD = FC買掛締F.仕入先CD"
			xSql = xSql & "   AND S_FC買掛締F.買掛締年月日 = FC買掛締F.買掛締年月日"
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xlngTempDataCnt, xarrTempDataTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afCreateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
					apintError = 99
					Exit Function
				Case SQL_DATA_NONE,SQL_DATA_DEL
					xlngLoopZenZandaka=0
				Case Else
					xstrLoopKaikakeShimeDate = xarrTempDataTbl(0, 0)
					xlngLoopZenZandaka = CLng(Trim(CStr(xarrTempDataTbl(1,0))))
			End Select

			'--------------------------------------------------
			' 	★★S_買掛締Fより必要なデータを取得した場合★★	
			'--------------------------------------------------
			If Not IsNull(xstrLoopKaikakeShimeDate) Then
				'------------------------------
				' 買掛締年月日のデータを日付になおす
				'------------------------------
				If Right(xstrLoopKaikakeShimeDate,2) = "99" Then
					'買掛締年月日が月末日の場合
					xstrLoopKaikakeShimeDate = Format(DateAdd("d", -1, Format(DateAdd("m", 1, Left(xstrLoopKaikakeShimeDate,8) & "01"), "yyyy/mm/dd")), "yyyy/mm/dd")
				End If

				'------------------------------------------------------------------------------
				' 	★★前回の締情報が存在しない場合(買掛締年月日が算出した前回締日より前の日付)★★
				' 		→買掛締年月日～前回締日までの金額を集計、前回残高金額を算出する
				' 	[前回の締情報が存在する場合(買掛締年月日=算出した前回締日の場合)は次のif文を通らない]
				'------------------------------------------------------------------------------
				If xstrLoopZenShimeDate > xstrLoopKaikakeShimeDate then
					'K_FC支払伝票HFのデータを集計
					xSql = ""
					xSql = xSql & "SELECT IsNull(SUM(伝票合計金額), 0) AS 金額"
					xSql = xSql & "  FROM K_FC支払伝票HF"
					xSql = xSql & " WHERE 企業CD     =  " & aplngLogonKigyoCd
					xSql = xSql & "   AND FC親企業CD =  " & aplngLoopKigyoCd
					xSql = xSql & "   AND 仕入先CD   =  " & xlngLoopShiireCd
					xSql = xSql & "   AND 支払日     > '" & xstrLoopKaikakeShimeDate & "'"
					xSql = xSql & "   AND 支払日    <= '" & xstrLoopZenShimeDate & "'"
					xSql = xSql & " GROUP BY"
					xSql = xSql & "       企業CD"
					xSql = xSql & "     , 仕入先CD"
					'SQL実行
					Select Case cfMkArraySearchData(xSQL, xlngTempDataCnt, xarrTempDataTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afCreateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
							apintError = 99
							Exit Function
						Case SQL_DATA_NONE,SQL_DATA_DEL
							xlngLoopZenShiharai = 0
						Case Else
							For xJdx = 0 To UBound(xarrTempDataTbl, 2)
								xlngLoopZenShiharai = xlngLoopZenShiharai + CLng(xarrTempDataTbl(0, xJdx))
							Next
					End Select

					'S_仕入伝票HFのデータを集計 
					xSql = ""
					xSql = xSql & "SELECT IsNull(SUM(A),0) AS A"
					xSql = xSql & "     , IsNull(SUM(B),0) AS B"
					xSql = xSql & "     , IsNull(SUM(C),0) AS C"
					xSql = xSql & "  FROM (SELECT SUM(CASE 伝票区分 WHEN 1 THEN -店舗伝票合計金額 ELSE 店舗伝票合計金額 END) AS A"
					xSql = xSql & "             , SUM(CASE 伝票区分 WHEN 1 THEN -店舗伝票外税対象金額 ELSE 店舗伝票外税対象金額 END) AS B"
					xSql = xSql & "             , SUM(CASE 伝票区分 WHEN 1 THEN -店舗伝票外税消費税金額 ELSE 店舗伝票外税消費税金額 END) AS C"
					xSql = xSql & "          FROM S_仕入伝票HF"
					xSql = xSql & "         WHERE 企業CD = " & aplngLoopKigyoCd
					xSql = xSql & "           AND 仕入先CD = " & xlngLoopShiireCd
					xSql = xSql & "           AND 店舗CD IN(" & apstrLoopTenpoCdCSV & ")"
					xSql = xSql & "           AND 支払区分 = 0" 
					xSql = xSql & "           AND 精算仕入日 > '" & xstrLoopKaikakeShimeDate & "'"
					xSql = xSql & "           AND 精算仕入日 <= '" & xstrLoopZenShimeDate & "'"
					xSql = xSql & "         GROUP BY"
					xSql = xSql & "               企業CD"
					xSql = xSql & "             , 仕入先CD"
					xSql = xSql & "         UNION ALL"
					xSql = xSql & "        SELECT 0 AS A"
					xSql = xSql & "             , 0 AS B"
					xSql = xSql & "             , SUM(店舗伝票外税消費税金額) AS C"
					xSql = xSql & "          FROM S_FC仕入調整伝票F"
					xSql = xSql & "         WHERE FCｵｰﾅｰ企業CD = " & aplngLogonKigyoCd
					xSql = xSql & "           AND 企業CD = " & aplngLoopKigyoCd
					xSql = xSql & "           AND 仕入先CD = " & xlngLoopShiireCd
					xSql = xSql & "           AND 精算仕入日 > '" & xstrLoopKaikakeShimeDate & "'"
					xSql = xSql & "           AND 精算仕入日 <= '" & xstrLoopZenShimeDate & "'"
					xSql = xSql & "         GROUP BY"
					xSql = xSql & "               企業CD"
					xSql = xSql & "             , 仕入先CD"
					xSql = xSql & "       ) AS SUMDT"
					'SQL実行
					Select Case cfMkArraySearchData(xSQL, xlngTempDataCnt, xarrTempDataTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afCreateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
							apintError = 99
							Exit Function
						Case SQL_DATA_NONE,SQL_DATA_DEL
							xlngLoopZenShiire          = 0
							xlngLoopZenShiireSotoZei   = 0
							xlngLoopZenShiireSyouhiZei = 0
						Case Else
							xlngLoopZenShiire          = CLng(xarrTempDataTbl(0, 0))
							xlngLoopZenShiireSotoZei   = CLng(xarrTempDataTbl(1, 0))
							xlngLoopZenShiireSyouhiZei = CLng(xarrTempDataTbl(2, 0))
					End Select

					'前回残高金額を算出する 
					xlngLoopZenZandaka = CLng(xlngLoopZenZandaka) + CLng(xlngLoopZenShiire) + CLng(xlngLoopZenShiireSyouhiZei) - CLng(xlngLoopZenShiharai)
				End If

			'----------------------------------------------------
			' 	★★S_買掛締Fに必要なデータが存在しない場合★★
			' 	→前回締日までの金額を集計し、前回残高金額を算出する
			'----------------------------------------------------
			Else
				'K_支払伝票HFのデータを集計
				xSql = ""
				xSql = xSql & "SELECT IsNull(SUM(伝票合計金額), 0)"
				xSql = xSql & "  FROM K_FC支払伝票HF"
				xSql = xSql & " WHERE 企業CD = " & aplngLogonKigyoCd
				xSql = xSql & "   AND FC親企業CD = " & aplngLoopKigyoCd
				xSql = xSql & "   AND 仕入先CD = " & xlngLoopShiireCd
				xSql = xSql & "   AND 支払日 <= '" & xstrLoopZenShimeDate & "'"
				xSql = xSql & " GROUP BY"
				xSql = xSql & "       企業CD"
				xSql = xSql & "     , 仕入先CD"
				'SQL実行
				Select Case cfMkArraySearchData(xSQL, xlngTempDataCnt, xarrTempDataTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afCreateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
						apintError = 99
						Exit Function
					Case SQL_DATA_NONE,SQL_DATA_DEL
						xlngLoopZenShiharai=0
					Case Else
						For xJdx = 0 To UBound(xarrTempDataTbl, 2)
							xlngLoopZenShiharai = xlngLoopZenShiharai + CLng(xarrTempDataTbl(0, xJdx))
						Next
				End Select

				'S_仕入伝票HFのデータを集計
				xSql = ""
				xSql = xSql & "SELECT IsNull(SUM(A), 0) AS A"
				xSql = xSql & "     , IsNull(SUM(B), 0) AS B"
				xSql = xSql & "     , IsNull(SUM(C), 0) AS C"
				xSql = xSql & "  FROM (SELECT SUM(CASE 伝票区分 WHEN 1 THEN -店舗伝票合計金額 ELSE 店舗伝票合計金額 END) AS A"
				xSql = xSql & "             , SUM(CASE 伝票区分 WHEN 1 THEN -店舗伝票外税対象金額 ELSE 店舗伝票外税対象金額 END) AS B"
				xSql = xSql & "             , SUM(CASE 伝票区分 WHEN 1 THEN -店舗伝票外税消費税金額 ELSE 店舗伝票外税消費税金額 END) AS C"
				xSql = xSql & "          FROM S_仕入伝票HF"
				xSql = xSql & "         WHERE 企業CD = " & aplngLoopKigyoCd
				xSql = xSql & "           AND 仕入先CD = " & xlngLoopShiireCd
				xSql = xSql & "           AND 店舗CD IN(" & apstrLoopTenpoCdCSV & ")"
				xSql = xSql & "           AND 支払区分 = 0" 
				xSql = xSql & "           AND 精算仕入日 <= '" & xstrLoopZenShimeDate & "'"
				xSql = xSql & "         GROUP BY"
				xSql = xSql & "               企業CD"
				xSql = xSql & "             , 仕入先CD"
				xSql = xSql & "         UNION ALL"
				xSql = xSql & "        SELECT 0 AS A"
				xSql = xSql & "             , 0 AS B"
				xSql = xSql & "             , SUM(店舗伝票外税消費税金額) AS C"
				xSql = xSql & "          FROM S_FC仕入調整伝票F"
				xSql = xSql & "         WHERE FCｵｰﾅｰ企業CD = " & aplngLogonKigyoCd
				xSql = xSql & "           AND 企業CD = " & aplngLoopKigyoCd
				xSql = xSql & "           AND 仕入先CD = " & xlngLoopShiireCd
				xSql = xSql & "           AND 精算仕入日 <= '" & xstrLoopZenShimeDate & "'"
				xSql = xSql & "         GROUP BY"
				xSql = xSql & "               企業CD"
				xSql = xSql & "             , 仕入先CD"
				xSql = xSql & "       ) AS SUMDT"
				'SQL実行
				Select Case cfMkArraySearchData(xSQL, xlngTempDataCnt, xarrTempDataTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afCreateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
						apintError = 99
						Exit Function
					Case SQL_DATA_NONE,SQL_DATA_DEL
						xlngLoopZenShiire          = 0
						xlngLoopZenShiireSotoZei   = 0
						xlngLoopZenShiireSyouhiZei = 0
					Case Else
						xlngLoopZenShiire          = CLng(xarrTempDataTbl(0, 0))
						xlngLoopZenShiireSotoZei   = CLng(xarrTempDataTbl(1, 0))
						xlngLoopZenShiireSyouhiZei = CLng(xarrTempDataTbl(2, 0))
				End Select

				'前回残高金額を算出する 
				xlngLoopZenZandaka = 0
				xlngLoopZenZandaka = CLng(xlngLoopZenShiire) + CLng(xlngLoopZenShiireSyouhiZei) - CLng(xlngLoopZenShiharai)
			End If
		End If

		'-------------------------------------------------------------------------
		' 	◆◆前回締日～対象日までの金額を集計し、税込仕入金額・残高金額を算出する◆◆
		'-------------------------------------------------------------------------
		'K_支払伝票HFのデータを集計
		xSql = ""
		xSql = xSql & "SELECT IsNull(SUM(伝票合計金額), 0)"
		xSql = xSql & "  FROM K_FC支払伝票HF"
		xSql = xSql & " WHERE 企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "   AND FC親企業CD = " & aplngLoopKigyoCd
		xSql = xSql & "   AND 仕入先CD = " & xlngLoopShiireCd
		xSql = xSql & "   AND 支払日 > '" & xstrLoopZenShimeDate & "'"
		xSql = xSql & "   AND 支払日 <= '" & apstrReqSelDate & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       企業CD"
		xSql = xSql & "     , 仕入先CD"
		'SQL実行
		Select Case cfMkArraySearchData(xSQL, xlngTempDataCnt, xarrTempDataTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afCreateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
				apintError = 99
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
				xlngLoopShiharai=0
			Case Else
				For xJdx = 0 To UBound(xarrTempDataTbl,2)
					xlngLoopShiharai = xlngLoopShiharai + CLng(xarrTempDataTbl(0, xJdx))
				Next
		End Select
		
		'S_仕入伝票HFのデータを集計
		xSql = ""
		xSql = xSql & "SELECT IsNull(SUM(A), 0) AS A"
		xSql = xSql & "     , IsNull(SUM(B), 0) AS B"
		xSql = xSql & "     , IsNull(SUM(C), 0) AS C"
		xSql = xSql & "  FROM (SELECT SUM(CASE 伝票区分 WHEN 1 THEN -店舗伝票合計金額 ELSE 店舗伝票合計金額 END) AS A"
		xSql = xSql & "             , SUM(CASE 伝票区分 WHEN 1 THEN -店舗伝票外税対象金額 ELSE 店舗伝票外税対象金額 END) AS B"
		xSql = xSql & "             , SUM(CASE 伝票区分 WHEN 1 THEN -店舗伝票外税消費税金額 ELSE 店舗伝票外税消費税金額 END) AS C"
		xSql = xSql & "          FROM S_仕入伝票HF"
		xSql = xSql & "         WHERE 企業CD = " & aplngLoopKigyoCd
		xSql = xSql & "           AND 仕入先CD = " & xlngLoopShiireCd
		xSql = xSql & "           AND 店舗CD IN(" & apstrLoopTenpoCdCSV & ")"
		xSql = xSql & "           AND 支払区分 = 0" 
		xSql = xSql & "           AND 精算仕入日 > '" & xstrLoopZenShimeDate & "'"
		xSql = xSql & "           AND 精算仕入日 <= '" & apstrReqSelDate & "'"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               企業CD"
		xSql = xSql & "             , 仕入先CD "
		xSql = xSql & "         UNION ALL"
		xSql = xSql & "        SELECT 0 AS A"
		xSql = xSql & "             , 0 AS B"
		xSql = xSql & "             , SUM(店舗伝票外税消費税金額) AS C"
		xSql = xSql & "          FROM S_FC仕入調整伝票F"
		xSql = xSql & "         WHERE FCｵｰﾅｰ企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "           AND 企業CD  =" & aplngLoopKigyoCd
		xSql = xSql & "           AND 仕入先CD = " & xlngLoopShiireCd
		xSql = xSql & "           AND 精算仕入日 > '" & xstrLoopZenShimeDate & "'"
		xSql = xSql & "           AND 精算仕入日 <= '" & apstrReqSelDate & "'"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               企業CD"
		xSql = xSql & "             , 仕入先CD"
		xSql = xSql & "       ) AS SUMDT"
		'SQL実行
		Select Case cfMkArraySearchData(xSQL, xlngTempDataCnt, xarrTempDataTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afCreateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
				apintError = 99
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
				xlngLoopShiire          = 0
				xlngLoopShiireSotoZei   = 0
				xlngLoopShiireSyouhiZei = 0
			Case Else
				xlngLoopShiire          = CLng(xarrTempDataTbl(0, 0))
				xlngLoopShiireSotoZei   = CLng(xarrTempDataTbl(1, 0))
				xlngLoopShiireSyouhiZei = CLng(xarrTempDataTbl(2, 0))
		End Select

		'残高金額を求める
		xlngLoopZandaka = xlngLoopZenZandaka + (xlngLoopShiire + xlngLoopShiireSyouhiZei) - xlngLoopShiharai
		
		'-----------------------------
		' WK_買掛残高照会にデータ追加
		'-----------------------------
		xSql = ""
		xSql = xSql & "INSERT INTO SVK_買掛残高照会"
		xSql = xSql & "     ( SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 対象日"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 仕入先CD"
		xSql = xSql & "     , 支払先名"
		xSql = xSql & "     , 前回残高金額"
		xSql = xSql & "     , 支払金額"
		xSql = xSql & "     , 仕入金額"
		xSql = xSql & "     , 外税対象金額"
		xSql = xSql & "     , 消費税金額"
		xSql = xSql & "     , 税込仕入金額"
		xSql = xSql & "     , 残高金額"
		xSql = xSql & ") VALUES ("
		xSql = xSql & "       '" & apstrSessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , '" & Left(apstrReqSelDate, 4) & "年" & Mid(apstrReqSelDate, 6, 2) & "月" & Right(apstrReqSelDate, 2) & "日'"
		xSql = xSql & "     ,  " & aplngLoopKigyoCd
		xSql = xSql & "     ,  " & xlngLoopShiireCd
		xSql = xSql & "     , '" & xstrLoopShiireNm & "'"
		xSql = xSql & "     ,  " & xlngLoopZenZandaka
		xSql = xSql & "     ,  " & xlngLoopShiharai
		xSql = xSql & "     ,  " & xlngLoopShiire
		xSql = xSql & "     ,  " & xlngLoopShiireSotoZei
		xSql = xSql & "     ,  " & xlngLoopShiireSyouhiZei
		xSql = xSql & "     ,  " & (xlngLoopShiire + xlngLoopShiireSyouhiZei)
		xSql = xSql & "     ,  " & xlngLoopZandaka
		xSql = xSql & ")"
		'SQL実行
		objConn.execute(xSQL)
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afCreateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
			apintError = 99
			Exit Function
		End If
	Next
	'▲▲▲▲▲▲ 仕入先LOOP ▲▲▲▲▲▲
	
	'正常終了
	afCreateWorkData = True
End Function
%>


<%
Function afUpdateWorkData()
'************************************************************************
'*  関数名      : Function afUpdateWorkData()
'*  版数        : 001
'*  機能概要    : SVK_買掛残高照会の更新
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2010/05/28 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xlngTempDataCnt
	Dim xarrTempDataTbl()
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	
On Error Resume Next
	
	afUpdateWorkData = False
	
	'---------------------------------------------------
	' 帳票表示設定を取得
	'---------------------------------------------------
	xstrItemKigyoCD_L = aplngLogonKigyoCd
	xstrItemKigyoNM_L = "(SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & aplngLogonKigyoCd & ")"
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 表示ﾌﾗｸﾞL"
	xSql = xSql & "     , 表示名称区分L"
	xSql = xSql & "  FROM (SELECT M_帳票表示設定.*"
	xSql = xSql & "          FROM M_帳票表示設定 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_帳票表示設定 WK_TBL WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_帳票表示設定.企業CD     = WK_TBL.企業CD"
	xSql = xSql & "                   AND (   WK_TBL.店舗CD = " & aplngLogonTenpoCd
	xSql = xSql & "                        OR WK_TBL.店舗CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_帳票表示設定.店舗CD = MAX(WK_TBL.店舗CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_帳票表示設定"
	xSql = xSql & " WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "   AND (   店舗CD = 0"
	xSql = xSql & "        OR 店舗CD = " & aplngLogonTenpoCd
	xSql = xSql & "       )"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xlngTempDataCnt, xarrTempDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
			'初期値のまま
		Case SQL_SUCCESS
			If (CInt(Trim(xarrTempDataTbl(0, 0))) = 0) Then
				'自企業非表示
				rstrItemKigyoL_CD = "0"
				rstrItemKigyoL_NM = "NULL"
			Else
				'自企業表示
				If Trim(xarrTempDataTbl(1, 0)) = "0" Then
					xstrItemKigyoNM_L = Replace(xstrItemKigyoNM_L, "略称", "名称")
				End If
			End If
	End Select
	
	
	'---------------------------------------------------
	' 帳票表示名称を更新
	'---------------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVK_買掛残高照会"
	xSql = xSql & "   SET 企業CDL   = " & xstrItemKigyoCD_L
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr200")
		apintError = 99
		Exit Function
	End If
	
	'正常終了
	afUpdateWorkData = True
	
End Function
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 002
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 田中
'*			  : 2010/05/28 Ver 002 SVF化 by 鈴木
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン

On Error Resume Next
	
	afOpenRpt = False
	
	'帳票データ抽出用SQL
	xSql = ""
	If apintReqMeisaiType = 0 Then
		xSql = xSql & "SELECT SVK_買掛残高照会.*"
		xSql = xSql & "     , SVK_買掛残高照会.企業CD AS FC企業CD"
		xSql = xSql & "     , M_企業.企業略称 AS FC企業名称"
		xSql = xSql & "  FROM SVK_買掛残高照会"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業"
		xSql = xSql & "    ON SVK_買掛残高照会.企業CD = M_企業.企業CD "
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       SVK_買掛残高照会.企業CD"
		xSql = xSql & "     , SVK_買掛残高照会.仕入先CD"
	Else
		xSql = xSql & "SELECT 企業CDL"
		xSql = xSql & "     , 企業名称L"
		xSql = xSql & "     , 仕入先CD"
		xSql = xSql & "     , 支払先名"
		xSql = xSql & "     , 対象日"
		xSql = xSql & "     , SUM(前回残高金額) AS 前回残高金額"
		xSql = xSql & "     , SUM(支払金額) AS 支払金額"
		xSql = xSql & "     , SUM(仕入金額) AS 仕入金額"
		xSql = xSql & "     , SUM(外税対象金額) AS 外税対象金額"
		xSql = xSql & "     , SUM(消費税金額) AS 消費税金額"
		xSql = xSql & "     , SUM(税込仕入金額) AS 税込仕入金額"
		xSql = xSql & "     , SUM(残高金額) AS 残高金額 "
		xSql = xSql & "  FROM SVK_買掛残高照会"
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       企業CDL"
		xSql = xSql & "     , 企業名称L"
		xSql = xSql & "     , 仕入先CD"
		xSql = xSql & "     , 支払先名"
		xSql = xSql & "     , 対象日"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       仕入先CD"
	End If
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			apintError = 99
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gkr200")
			Exit Function
		Case SQL_DATA_NONE
			apintError = 10
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	If apintReqMeisaiType = 0 Then
		xobjSvf.pLayoutFileName = "gkr200_1.xml"
	Else
		xobjSvf.pLayoutFileName = "gkr200_2.xml"
	End If
	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'***** 進捗バー 終了 *****
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If
	
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%	
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	
	afOpenRpt = True
End Function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim xMsg
	
	Select Case apintError
		Case 1
			xMsg = "店舗マスタに必要なデータがありませんでした"
		Case 2
			xMsg = "企業仕入先マスタに必要なデータがありませんでした"
		Case 10
			xMsg = "検索結果がありませんでした"
		Case 99
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
	
	'***** 進捗バー エラー終了 *****
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
%>
<body onload="ajPrevOn();">
<center>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<font color="red" size="4"><strong><% = xMsg%><strong></font>
	</td>
</tr>
</table>
</center>
</body>
</html>
<%
End Sub
%>
