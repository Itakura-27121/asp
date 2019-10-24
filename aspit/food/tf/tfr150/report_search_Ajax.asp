<!-- report_search_Ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tfr150/default_Common.asp"-->
<!--#INCLUDE FILE="../tfr150/default_Control.asp"-->
<!--#INCLUDE FILE="../tfr150/report_Control.asp"-->
<!--#INCLUDE FILE="../tfr150/report_View.asp"-->
<%
'************************************************************************
'*	ファイル名		: report_search_Ajax.asp
'*	機能概要		: 小口現金支出一覧表：検索処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
'■変数宣言
Dim apintMeisaiShutsuryoku		'明細出力(0:無/1:有)
Dim apintShutsuryokuNaiyou		'出力内容(1:店舗明細/2:総合計/3:店舗明細＋総合計)
Dim apintKikanJyoken			'日付指定(0:単日指定、1:範囲指定)
Dim apstrKikanName				'対象期間
Dim apstrMeisaiShutsuryokuName	'明細出力
Dim apstrKigyoName				'企業名
Dim apTenpoNameListCnt			'店舗名データ数
Dim apTenpoNameListTbl()		'店舗名データリスト
Dim apTenpoNameSelectVal		'店舗名データ選択値
Dim apMeisaiDataListCnt			'明細データ数
Dim apMeisaiDataListTbl()		'明細データリスト
Dim apblnButtonPrevVisible
Dim apblnButtonNextVisible

	Call asReportSearchAjaxMain()
	Call asOutputDebugModeLogMessage("End(report_search_Ajax.asp)")

Sub asReportSearchAjaxMain()
'************************************************************************
'*	関数名			: Sub asReportSearchAjaxMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
	
	Call asOutputDebugModeLogMessage("asReportSearchAjaxMain(report_search_Ajax.asp)")
	'データ取得処理
	If afSearchReportData() Then
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		
		'HTMLを作成
		Call asCreateReportHtml_Detail()
	Else
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		
		Call asMake_MessageHtml_Height(apstrMessage, "100px")
		Response.Write "<input type=""hidden"" id=""report_search_Ajax_Result"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""report_search_Ajax_Message"" value=""" & apstrMessage & """ />"
		Response.Write "<textarea id=""report_search_Ajax_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
	End If
	
End Sub

Function afSearchReportData()
'************************************************************************
'*	関数名			: Function afSearchReportData
'*	機能概要		: 画面のメインデータ取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xstrKikanFrom			'対象期間FROM
Dim xstrKikanTo				'対象期間TO
Dim xstrKigyo				'企業CD
Dim xstrTenpo				'店舗INDEX
Dim xstrKamoku				'科目CD
	
	afSearchReportData = False
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Exit Function
	End If
	
	'POSTされた値を取得
	apintKikanJyoken		 = cfTryCInt(Trim(CStr(Request("intKikanJyoken"))),1)
	xstrKikanFrom			 = Trim(CStr(Request("strKikanFrom")))
	xstrKikanTo				 = Trim(CStr(Request("strKikanTo")))
	xstrKigyo				 = Trim(CStr(Request("strKigyo")))
	xstrTenpo				 = Trim(CStr(Request("strTenpo")))
	xstrKamoku				 = Trim(CStr(Request("strKamoku")))
	apintMeisaiShutsuryoku	 = cfTryCInt(Trim(CStr(Request("intMeisaiShutsuryoku"))), 1)
	apintShutsuryokuNaiyou	 = cfTryCInt(Trim(CStr(Request("intShutsuryokuNaiyou"))), 3)
	'未選択チェック
	Call asCheckNoSelect(xstrTenpo)
	Call asCheckNoSelect(xstrKamoku)
	
	Call asOutputDebugModeLogMessage("afSearchReportData(report_search_Ajax.asp)" & vbCrLf & _
									":apintKikanJyoken=" & apintKikanJyoken & ",xstrKikanFrom=" & xstrKikanFrom & ",xstrKikanTo=" & xstrKikanTo & _
									",xstrKigyo=" & xstrKigyo & ",xstrTenpo=" & xstrTenpo & ",xstrKamoku=" & xstrKamoku & _
									",apintMeisaiShutsuryoku=" & apintMeisaiShutsuryoku & ",apintShutsuryokuNaiyou=" & apintShutsuryokuNaiyou)
	
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afSearchReportData(report_search_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	objConn.BeginTrans
	
	'表示用ワークの作成処理
	Call asOutputDebugModeLogMessage("ワーク作成：afSearchReportData(report_search_Ajax.asp)")
	If Not(afInsertWorkData(apstrSessionId, apstrCreateDate, apintKikanJyoken, xstrKikanFrom, xstrKikanTo, xstrKigyo, xstrTenpo, xstrKamoku, apintMeisaiShutsuryoku, apintShutsuryokuNaiyou)) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Function
	End If
	
	objConn.CommitTrans
	
	'検索情報の取得処理
	'・対象期間
	apstrKikanName = MID(xstrKikanFrom, 1, 4) & "年" & MID(xstrKikanFrom, 6, 2) & "月" & MID(xstrKikanFrom, 9, 2) & "日"
	apstrKikanName = apstrKikanName & "（" & WEEKDAYNAME(WEEKDAY(xstrKikanFrom),true) & "）"
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'スマートフォンの場合
		apstrKikanName = apstrKikanName & "<br>"
	End If
	If apintKikanJyoken = 1 Then
		apstrKikanName = apstrKikanName & "～" & MID(xstrKikanTo, 1, 4) & "年" & MID(xstrKikanTo, 6, 2) & "月" & MID(xstrKikanTo, 9, 2) & "日"
		apstrKikanName = apstrKikanName & "（" & WEEKDAYNAME(WEEKDAY(xstrKikanTo),true) & "）"
	End If
	'・明細出力
	Select Case apintMeisaiShutsuryoku
	Case 0
		apstrMeisaiShutsuryokuName = "無"
	Case 1
		apstrMeisaiShutsuryokuName = "有"
	End Select
	'・店舗
	apblnButtonPrevVisible = False
	apblnButtonNextVisible = False
	If Not(apblnIsTenpo) Then
		If apintShutsuryokuNaiyou = 2 Then
			ReDim Preserve apTenpoNameListTbl(1, 0)
			apTenpoNameListTbl(0, apTenpoNameListCnt) = 99999
			apTenpoNameListTbl(1, apTenpoNameListCnt) = "★総合計★"
			apTenpoNameListCnt = 1
			apTenpoNameSelectVal = 99999
		Else
			If Not(afGetWorkTenpoNameList(apstrSessionId, apstrCreateDate, apTenpoNameListTbl, apTenpoNameListCnt)) Then
				Exit Function
			End If
			apTenpoNameSelectVal = apTenpoNameListTbl(0, 0)
			If apintShutsuryokuNaiyou = 3 Then
				ReDim Preserve apTenpoNameListTbl(1, apTenpoNameListCnt)
				apTenpoNameListTbl(0, apTenpoNameListCnt) = 99999
				apTenpoNameListTbl(1, apTenpoNameListCnt) = "★総合計★"
				apTenpoNameListCnt = apTenpoNameListCnt + 1
			End If
			If apTenpoNameListCnt > 1 Then
				apblnButtonNextVisible = True
			End If
		End If
	End If
	
	'明細データ（１ページ目）の取得処理
	If Not(afGetMeisaiDataList(apstrSessionId, apstrCreateDate, apTenpoNameSelectVal, apintShutsuryokuNaiyou, apMeisaiDataListTbl, apMeisaiDataListCnt)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	'企業名情報の取得処理
	If apintFcMode = 1 Or apintFcMode = 2 Then
		If Not(afGetKigyoAbbr(CStr(apMeisaiDataListTbl(2, 0)), apstrKigyoName)) Then
			Exit Function
		End If
	End If
	
	Call cfCloseDatabase
	
	afSearchReportData = True
	
End Function
%>
