<!-- report_searchPage_Ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../tfr150/default_Common.asp"-->
<!--#INCLUDE FILE="../tfr150/default_Control.asp"-->
<!--#INCLUDE FILE="../tfr150/report_Control.asp"-->
<!--#INCLUDE FILE="../tfr150/report_View.asp"-->
<%
'************************************************************************
'*	ファイル名		: report_searchPage_Ajax.asp
'*	機能概要		: 小口現金支出一覧表：ページ遷移処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
'■変数宣言
Dim apintMeisaiShutsuryoku		'明細出力(0:無/1:有)
Dim apintShutsuryokuNaiyou		'出力内容(1:店舗明細/2:総合計/3:店舗明細＋総合計)
Dim apstrKigyoName				'企業名
Dim apTenpoNameSelectVal		'店舗名データ選択値
Dim apMeisaiDataListCnt			'明細データ数
Dim apMeisaiDataListTbl()		'明細データリスト
Dim apblnButtonPrevVisible
Dim apblnButtonNextVisible

	Call asReportSearchPageAjaxMain()
	Call asOutputDebugModeLogMessage("End(report_searchPage_Ajax.asp)")

Sub asReportSearchPageAjaxMain()
'************************************************************************
'*	関数名			: Sub asReportSearchPageAjaxMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
	
	Call asOutputDebugModeLogMessage("asReportSearchPageAjaxMain(report_searchPage_Ajax.asp)")
	'データ取得処理
	If afSearchPageData() Then
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		
		'HTMLを作成
		Call asCreateReportHtml_Meisai()
	Else
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		
		Call asMake_MessageHtml_Height(apstrMessage, "100px")
		Response.Write "<input type=""hidden"" id=""report_searchPage_Ajax_Result"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""report_searchPage_Ajax_Message"" value=""" & apstrMessage & """ />"
		Response.Write "<textarea id=""report_searchPage_Ajax_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
	End If
	
End Sub

Function afSearchPageData()
'************************************************************************
'*	関数名			: Function afSearchPageData
'*	機能概要		: 画面の明細データ取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xstrSessionId			'SESSIONID
Dim xstrCreateDate			'作成日時
Dim xstrKigyo				'企業CD
Dim xintDirection
Dim xTenpoNameListCnt
Dim xTenpoNameListTbl()
Dim xIdx
	
	afSearchPageData = False
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Exit Function
	End If
	
	'POSTされた値を取得
	xstrSessionId			 = CStr(Trim(CStr(Request("strSessionId"))))
	xstrCreateDate			 = CStr(Trim(CStr(Request("strCreateDate"))))
	apTenpoNameSelectVal	 = Trim(CStr(Request("strTenpo")))
	apintMeisaiShutsuryoku	 = cfTryCInt(Trim(CStr(Request("intMeisaiShutsuryoku"))), 1)
	apintShutsuryokuNaiyou	 = cfTryCInt(Trim(CStr(Request("intShutsuryokuNaiyou"))), 1)
	xintDirection			 = cfTryCInt(Trim(CStr(Request("intDirection"))), 0)
	
	Call asOutputDebugModeLogMessage("afSearchPageData(report_searchPage_Ajax.asp)" & vbCrLf & _
									":xstrSessionId=" & xstrSessionId & ",xstrCreateDate=" & xstrCreateDate & ",xstrTenpo=" & xstrTenpo & _
									",apintMeisaiShutsuryoku=" & apintMeisaiShutsuryoku & ",apintShutsuryokuNaiyou=" & apintShutsuryokuNaiyou & ",xintDirection=" & xintDirection)
	
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afSearchPageData(report_searchPage_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'検索方向に従って、検索情報の取得
	If Not(apblnIsTenpo) And apintShutsuryokuNaiyou <> 2 Then
		If Not(afGetWorkTenpoNameList(xstrSessionId, xstrCreateDate, xTenpoNameListTbl, xTenpoNameListCnt)) Then
			Exit Function
		End If
		If apintShutsuryokuNaiyou = 3 Then
			ReDim Preserve xTenpoNameListTbl(1, xTenpoNameListCnt)
			xTenpoNameListTbl(0, xTenpoNameListCnt) = 99999
			xTenpoNameListTbl(1, xTenpoNameListCnt) = "★総合計★"
			xTenpoNameListCnt = xTenpoNameListCnt + 1
		End If
		If xTenpoNameListCnt >= 1 Then
			For xIdx = 0 To UBound(xTenpoNameListTbl, 2)
				If CStr(xTenpoNameListTbl(0, xIdx)) = apTenpoNameSelectVal Then
					xIdx = xIdx + xintDirection
					If xIdx < 0 Then
						xIdx = 0
					End If
					If xIdx > UBound(xTenpoNameListTbl, 2) Then
						xIdx = UBound(xTenpoNameListTbl, 2)
					End If
					apTenpoNameSelectVal = CStr(xTenpoNameListTbl(0, xIdx))
					apblnButtonPrevVisible = (xIdx > 0)
					apblnButtonNextVisible = (xIdx < UBound(xTenpoNameListTbl, 2))
					Exit For
				End If
			Next
		End If
	End If
	
	'明細データの取得処理
	If Not(afGetMeisaiDataList(xstrSessionId, xstrCreateDate, apTenpoNameSelectVal, apintShutsuryokuNaiyou, apMeisaiDataListTbl, apMeisaiDataListCnt)) Then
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
	
	afSearchPageData = True
	
End Function
%>
