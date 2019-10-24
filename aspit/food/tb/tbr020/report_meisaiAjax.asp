<%@ Language=VBScript %>
<% Option Explicit %>
<!-- report_meisaiAjax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->		<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	    <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common/ckintai.asp"-->

<!--#INCLUDE FILE="../tbr020/default_Common.asp"-->
<!--#INCLUDE FILE="../tbr020/default_Control.asp"-->
<!--#INCLUDE FILE="../tbr020/report_Control.asp"-->
<%
'************************************************************************
'*	ファイル名		: report_meisaiAjax.asp
'*	機能概要		: 勤怠一覧表：明細表示Ajax処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.2.24 No.303 新勤怠管理  by 吉村
'*          　　    : Rev 12.11.15 iOS6,Android4対応 by 西野
'*  　　　　　      : Rev 14.11.17 HTTP500エラー対応(include見直し) by 江崎
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*                  : Rev 16.2.16  №15_083 勤怠一覧表帳票に表記追加対応 by 高木
'*                  : Rev 16.3.25  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim xintSearchJyoken		'検索条件(0:日別、1:従業員別(月度)、2:従業員別(範囲指定)、3:警告者(範囲指定))
Dim apintReportType			'帳票タイプ(1:日別、2:従業員別)
Dim apKintaiDataListCnt		'勤怠データ数
Dim apKintaiDataListTbl()	'勤怠データリスト
Dim apOuenInDataListCnt		'応援（入）データ数
Dim apOuenInDataListTbl()	'応援（入）データリスト
Dim apOuenOutDataListCnt	'応援（出）データ数
Dim apOuenOutDataListTbl()	'応援（出）データリスト
Dim apJyugyoinNameListCnt	'従業員名データ数
Dim apJyugyoinNameListTbl()	'従業員名データリスト
Dim apstrTenpo				'店舗INDEXのリスト
Dim apstrBusho				'部署CDのリスト
Dim apblnMeisaiDakokuHyoji	'明細打刻表示(0:しない、1:する)
Dim apstrJyugyoin			'社員CD
Dim apstrJyugyoinCdsvr		'社員CD(SVR処理用)
Dim apstrJyugyoinName		'従業員データ
Dim apstrKigyoName			'企業名ラベル
Dim apblnButtonPrevVisible
Dim apblnButtonNextVisible
Dim apblnIsMeisaiNotFound
Dim apstrNengappiNameDetail
Dim apstrFromGatsudo
Dim apJikanHyojiHouhou      '時間表示方法(HTML制御)
Dim apintJissekiZeroHyoji   '実績「0」表示　(検索条件)

	'帳票出力処理
	If asReportMeisaiMainLogic() Then
		'HTMLを作成
		Call asCreateHtmlMeisaiAjax()
	Else
		Call asCreateHtmlMeisaiAjax_Error()
	End If
	
Function asReportMeisaiMainLogic()
'************************************************************************
'*	関数名			: Function asReportMeisaiMainLogic
'*	機能概要		: 勤怠一覧表帳票出力処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xstrSessionId			'SESSIONID
Dim xstrCreateDate			'作成日時
Dim xblnOutTaniBusho		'出力単位・部署(0:False、1:True)
Dim xblnOutTaniKanriKbn		'出力単位・管理区分(0:False、1:True)
Dim xintDakokuSaiHyoji		'打刻差異表示(0:しない、1:する)
Dim xintDakokuNashiHyoji	'自動生成データ/打刻なしデータを含む(0:False、1:True)
Dim xintDirection
Dim xPageInfoListCnt
Dim xPageInfoListTbl()
Dim xKintaiKihonCnt			'勤怠基本データ数
Dim xKintaiKihonTbl()		'勤怠基本データ
Dim xShimeDay				'締日
Dim xGatsudoFlg				'月度ﾌﾗｸﾞ
Dim xTmpTenpoIdx
Dim xTmpJyugyoin
Dim xKeyIndex
Dim xTmpKikan
Dim xTemp
Dim xIdx
	
	asReportMeisaiMainLogic = False
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Exit Function
	End If
	
	'POSTされた値を取得
	xstrSessionId			 = CStr(Trim(CStr(Request("strSessionId"))))
	xstrCreateDate			 = CStr(Trim(CStr(Request("strCreateDate"))))
	xintSearchJyoken		 = CLng(Trim(CStr(Request("intSearchJyoken"))))
	apstrTenpo				 = CStr(Trim(CStr(Request("strTenpo"))))
	apstrBusho				 = CStr(Trim(CStr(Request("strBusho"))))
	xblnOutTaniBusho		 = (CLng(Trim(CStr(Request("intOutTaniBusho")))) = 1)
	xblnOutTaniKanriKbn		 = (CLng(Trim(CStr(Request("intOutTaniKanriKbn")))) = 1)
	xintDakokuSaiHyoji		 = CLng(Trim(CStr(Request("intDakokuSaiHyoji"))))
	xintDakokuNashiHyoji	 = CLng(Trim(CStr(Request("intDakokuNashiHyoji"))))
	apblnMeisaiDakokuHyoji	 = (CLng(Trim(CStr(Request("intMeisaiDakokuHyoji")))) = 1) And (xintSearchJyoken = 0)
	apstrJyugyoin			 = cfNullToDefault(CStr(Trim(CStr(Request("strJyugyoin")))), "")
    apintJissekiZeroHyoji    = cfNullToZero(CStr(Request("intJissekiZeroHyoji")))
	xintDirection			 = CLng(Trim(CStr(Request("intDirection"))))
	apintReportType			 = cfIIf(xintSearchJyoken = 0, 1, 2)
	apstrNengappiNameDetail  = ""
	apstrJyugyoinCdsvr = cfIIf(apintFcMode = 3, apstrJyugyoin, "")
	apstrJyugyoinName = cfIIf(apstrJyugyoinCdsvr = "", "", "（" & apstrJyugyoinCdsvr & "）")
	apstrKigyoName = ""
	Call asOutputDebugModeLogMessage("asReportMeisaiMainLogic(report_meisaiAjax.asp)" & vbCrLf & _
									":apintReportType=" & apintReportType & vbCrLf & _
									",xstrSessionId=" & xstrSessionId & vbCrLf & _
									",xstrCreateDate=" & xstrCreateDate & vbCrLf & _
									",xintSearchJyoken=" & xintSearchJyoken & vbCrLf & _
									",apstrTenpo=" & apstrTenpo & vbCrLf & _
									",apstrBusho=" & apstrBusho & vbCrLf & _
									",xblnOutTaniBusho=" & xblnOutTaniBusho & vbCrLf & _
									",xblnOutTaniKanriKbn=" & xblnOutTaniKanriKbn & vbCrLf & _
									",xintDakokuSaiHyoji=" & xintDakokuSaiHyoji & vbCrLf & _
									",xintDakokuNashiHyoji=" & xintDakokuNashiHyoji & vbCrLf & _
									",apblnMeisaiDakokuHyoji=" & apblnMeisaiDakokuHyoji & vbCrLf & _
									",apstrJyugyoin=" & apstrJyugyoin & vbCrLf & _
									",xintDirection=" & xintDirection)
	
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asReportMeisaiMainLogic(report_meisaiAjax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'ページ情報取得→検索用店舗・従業員の取得とボタン制御
	If Not(afGetPageInfoList(xstrSessionId, xstrCreateDate, apintReportType, xPageInfoListTbl, xPageInfoListCnt)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	xKeyIndex = -1
	For xIdx = 0 To UBound(xPageInfoListTbl, 2)
		xTmpTenpoIdx = CStr(xPageInfoListTbl(0,xIdx))
		xTmpJyugyoin = CStr(xPageInfoListTbl(1,xIdx))
		If (apblnIsTenpo Or apstrTenpo = "" Or xTmpTenpoIdx = apstrTenpo) Then
			If apintReportType = 1 Then
				xKeyIndex = xIdx + xintDirection
				Exit For
			Else
				If (apintReportType = 1 Or apstrJyugyoin = "" Or xTmpJyugyoin = apstrJyugyoin) Then
					xKeyIndex = xIdx + xintDirection
					Exit For
				Else
					'一致する従業員が居ない可能性あり・初回なら暫定セット
					If xKeyIndex = -1 Then
						xKeyIndex = xIdx + xintDirection
					End If
				End If
			End If
		ElseIf cfTryCLng(xTmpTenpoIdx, 9999) < cfTryCLng(apstrTenpo, 0) Then
			apblnButtonPrevVisible = True
		ElseIf cfTryCLng(xTmpTenpoIdx, 0) > cfTryCLng(apstrTenpo, 9999) Then
			apblnButtonNextVisible = True
			Select Case xintDirection
			Case 1
				xKeyIndex = xIdx
			Case -1
				xKeyIndex = xIdx - 1
			End Select
			Exit For
		End If
	Next
	If xKeyIndex < 0 And xintDirection <> 0 Then
		xKeyIndex = UBound(xPageInfoListTbl, 2)
	End If
	If xKeyIndex < 0 Or xKeyIndex > UBound(xPageInfoListTbl, 2) Then
		'データ無しエラー
		apstrMessage = MSG_INF007
		Call cfCloseDatabase
		Exit Function
	Else
		apstrTenpo			 = CLng(xPageInfoListTbl(0,xKeyIndex))
		If apintReportType = 2 Then
			apstrJyugyoin	 = CStr(xPageInfoListTbl(1,xKeyIndex))
		End If
		apblnButtonPrevVisible = (xKeyIndex <> 0)
		apblnButtonNextVisible = (xKeyIndex <> UBound(xPageInfoListTbl, 2))
	End If
	
	If apintReportType = 1 Then
		'勤怠明細データリスト取得
		If Not(afGetMeisaiDataList_Day(xstrSessionId, xstrCreateDate, xintDakokuSaiHyoji, xintDakokuNashiHyoji, xblnOutTaniBusho, xblnOutTaniKanriKbn, _
			apstrTenpo, apstrBusho, 0, apKintaiDataListTbl, apKintaiDataListCnt)) Then
			Call cfCloseDatabase
			Exit Function
		End If
		
		'応援（入）明細データリスト取得
		If Not(afGetMeisaiDataList_Day(xstrSessionId, xstrCreateDate, xintDakokuSaiHyoji, xintDakokuNashiHyoji, xblnOutTaniBusho, xblnOutTaniKanriKbn, _
			apstrTenpo, apstrBusho, 1, apOuenInDataListTbl, apOuenInDataListCnt)) Then
			Call cfCloseDatabase
			Exit Function
		End If
		
		'応援（出）明細データリスト取得
		If Not(afGetMeisaiDataList_Day(xstrSessionId, xstrCreateDate, xintDakokuSaiHyoji, xintDakokuNashiHyoji, xblnOutTaniBusho, xblnOutTaniKanriKbn, _
			apstrTenpo, apstrBusho, 2, apOuenOutDataListTbl, apOuenOutDataListCnt)) Then
			Call cfCloseDatabase
			Exit Function
		End If
	Else
		'勤怠明細データリスト取得
		If Not(afGetMeisaiDataList_Jyugyoin(xstrSessionId, xstrCreateDate, xintDakokuSaiHyoji, xintDakokuNashiHyoji, (xintSearchJyoken = 1), _
			apstrTenpo, apstrBusho, apstrJyugyoin, (xintSearchJyoken = 3), apKintaiDataListTbl, apKintaiDataListCnt)) Then
			Call cfCloseDatabase
			Exit Function
		End If
		apOuenInDataListCnt = 0
		apOuenOutDataListCnt = 0
		'従業員リストの取得
		If Not(afGetJyugyoinNameList(xstrSessionId, xstrCreateDate, apstrTenpo, apstrBusho, apJyugyoinNameListTbl, apJyugyoinNameListCnt)) Then
			Call cfCloseDatabase
			Exit Function
		End If
	End If
	'月度取得
	If xintSearchJyoken = 2 Or xintSearchJyoken = 3 Then
		'勤怠基本マスタ取得(月度/締め日を取得する(勤怠入力の画面遷移で使用))
        'ｼﾞｰﾛｸﾞｲﾝ→店舗が準拠しているかどうかで見る企業が変わる   /  ｼﾞｰ以外のﾛｸﾞｲﾝ→全てﾛｸﾞｲﾝ企業の勤怠基本を参照
        '(コードを追ってるときに分かりづらかったので、既存コードから説明を立てました。)
		If Not(afGetKintaiKihon(apstrLogonKigyoCd, 0, xKintaiKihonTbl, xKintaiKihonCnt)) Then
			Call cfCloseDatabase
			Exit Function
		End If
		If CLng(apKintaiDataListTbl(21, 0)) = 0 Then
			xShimeDay	= Right("00" & xKintaiKihonTbl(0,0),2)	'締日
			xGatsudoFlg	= CLng(xKintaiKihonTbl(1,0))			'月度ﾌﾗｸﾞ
		Else
			xShimeDay	= Right("00" & xKintaiKihonTbl(2,0),2)	'締日
			xGatsudoFlg	= CLng(xKintaiKihonTbl(3,0))			'月度ﾌﾗｸﾞ
		End If
		Call csGetGetudo(apKintaiDataListTbl(12, 0), xShimeDay ,xGatsudoFlg, apstrFromGatsudo)
	End If
	'従業員名取得
	If apstrJyugyoinCdsvr <> "" Then
		If Not(afGetJyugyoinNameByTenpo(apstrTenpo, apstrJyugyoinCdsvr, xTemp)) Then
			Call cfCloseDatabase
			Exit Function
		End If
		apstrJyugyoinName = "（" & apstrJyugyoinCdsvr & "）" & xTemp
	End If
	'データチェック
	If apKintaiDataListCnt = 0 And apOuenInDataListCnt = 0 And apOuenOutDataListCnt = 0 Then
		'データ無しエラー
		apblnIsMeisaiNotFound = True
		apstrMessage = MSG_INF007
		Call cfCloseDatabase
		Exit Function
	End If
	If xintSearchJyoken = 1 Then
		xTmpKikan = apKintaiDataListTbl(11, 0)
		apstrNengappiNameDetail = "　" & Mid(xTmpKikan, 1, 4) & "年" & Mid(xTmpKikan, 6, 2) & "月" & Mid(xTmpKikan, 9, 2) & "日～" _
										& Mid(xTmpKikan, 11, 4) & "年" & Mid(xTmpKikan, 16, 2) & "月" & Mid(xTmpKikan, 19, 2) & "日"
	End If

    '時間表示方法をM_勤怠基本より取得
    apJikanHyojiHouhou = 1
    If apKintaiDataListCnt > 0 Then
	    apJikanHyojiHouhou = CLng(apKintaiDataListTbl(92,0))
    ElseIf apOuenInDataListCnt > 0 Then
        apJikanHyojiHouhou = CLng(apOuenInDataListTbl(92,0))
    ElseIf apOuenOutDataListCnt > 0 Then
        apJikanHyojiHouhou = CLng(apOuenOutDataListTbl(92,0))
    End If
	
	Call cfCloseDatabase
	
	asReportMeisaiMainLogic = True
	
End Function

Sub asCreateHtmlMeisaiAjax()
'************************************************************************
'*	関数名			: Sub asCreateHtmlMeisaiAjax
'*	機能概要		: 結果HTMLの作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*          　　    : Rev 12.11.15 iOS6,Android4対応 by 西野
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*                  : Rev 16.2.16  №15_083 勤怠一覧表帳票に表記追加対応 by 高木
'************************************************************************
Dim xHeaderTitle()
Dim xHeadRowspan()
Dim xHeadColspan()
Dim xBushoName
Dim xIdxMeisai
Dim xIdx
	ReDim xHeaderTitle(13)
	ReDim xHeadRowspan(13)
	ReDim xHeadColspan(13)
	xHeaderTitle(0) = "休憩1"
	xHeaderTitle(1) = "休憩2"
	xHeaderTitle(2) = "休憩3"
	xHeaderTitle(3) = "実労働<br>時間"
	xHeaderTitle(4) = "単価1<br>時間"
	xHeaderTitle(5) = "単価2<br>時間"
	xHeaderTitle(6) = "単価3<br>時間"
	xHeaderTitle(7) = "単価4<br>時間"
	xHeaderTitle(8) = "早出<br>時間"
	xHeaderTitle(9) = "残業<br>時間"
	xHeaderTitle(10) = "休憩<br>時間"
	xHeaderTitle(11) = "ｶｳﾝﾄ"
	xHeaderTitle(12) = "<br>人件費"
	xHeaderTitle(13) = "<br>交通費"
	For xIdx = 0 To 13
		Select Case xIdx
		Case 0,1,2
			xHeadRowspan(xIdx) = "1"
			xHeadColspan(xIdx) = "2"
		Case 11
			xHeadRowspan(xIdx) = "1"
			xHeadColspan(xIdx) = "3"
		Case Else
			xHeadRowspan(xIdx) = "2"
			xHeadColspan(xIdx) = "1"
		End Select
	Next
%>
	<div id="divKintaiMeisai" class="clearfix nodisp" style="margin-top: 5px">
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
			<span class="right">人件費には「交通費・カウント金額」は含まれていません</span>
			<tr>
				<%'全項目表示ボタン %>
				<td class="cell_header cell_right" colspan="<% = cfIIf(apintReportType = 1, 6, 5) %>">
					<img src="<% = G_CON_IMG_BTN_ALL_DISPLAY %>" id="imgDisplayAll" alt="全項目表示" class="img_button" />
				</td>
				<%	For xIdx = 0 To UBound(xHeaderTitle) %>
				<td class="cell_header cell_nopadding cell_KintaiClosable<% = xIdx %>" rowspan="<% = xHeadRowspan(xIdx) %>" colspan="<% = xHeadColspan(xIdx) %>" nowrap>
					<div style="width:100%;height:100%;">
						<div class="right"><img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" alt="閉じる" class="img_button imgKintaiClose<% = xIdx %>" /></div>
						<table width="100%"><tr><td style="color: white; text-align: center;" nowrap><% = xHeaderTitle(xIdx) %></td></tr></table>
					</div>
				</td>
				<%	Next %>
				<%	If CLng(Trim(CStr(Request("intSearchJyoken")))) = 3 Then %>
				<td class="cell_header cell_nopadding" rowspan="2" nowrap>
					<div style="width:100%;height:100%;">
						<table width="100%"><tr><td style="color: white; text-align: center;" nowrap><br>警告<br>有無</td></tr></table>
					</div>
				<%	End If %>
			</tr>
			<tr>
				<%	If apintReportType = 1 Then %>
				<td class="cell_header cell_center" nowrap>従業員<br>コード</td>
				<td class="cell_header cell_center" nowrap>氏名</td>
				<td class="cell_header cell_center" nowrap>区<br>分</td>
				<%	Else %>
				<td class="cell_header cell_center" nowrap>日付</td>
				<td class="cell_header cell_center" nowrap>曜日</td>
				<%	End If %>
				<td class="cell_header cell_center" nowrap>勤務<br>区分</td>
				<td class="cell_header cell_center" nowrap>出勤</td>
				<td class="cell_header cell_center" nowrap>退勤</td>
				<td class="cell_header cell_center cell_KintaiClosable0" nowrap>開始</td><%'休憩1%>
				<td class="cell_header cell_center cell_KintaiClosable0" nowrap>終了</td>
				<td class="cell_header cell_center cell_KintaiClosable1" nowrap>開始</td><%'休憩2%>
				<td class="cell_header cell_center cell_KintaiClosable1" nowrap>終了</td>
				<td class="cell_header cell_center cell_KintaiClosable2" nowrap>開始</td><%'休憩3%>
				<td class="cell_header cell_center cell_KintaiClosable2" nowrap>終了</td>
				<td class="cell_header cell_center cell_KintaiClosable11" nowrap>1</td><%'ｶｳﾝﾄ1%>
				<td class="cell_header cell_center cell_KintaiClosable11" nowrap>2</td><%'ｶｳﾝﾄ2%>
				<td class="cell_header cell_center cell_KintaiClosable11" nowrap>3</td><%'ｶｳﾝﾄ3%>
			</tr>
		<%
		If apKintaiDataListCnt > 0 Then
			If apintReportType = 2 Then
				xBushoName = apKintaiDataListTbl(58, UBound(apKintaiDataListTbl, 2))
			End If
			apstrKigyoName = apKintaiDataListTbl(5, UBound(apKintaiDataListTbl, 2))
			If Not(ISNULL(apstrKigyoName)) Then
				If InStr(apstrKigyoName, "  : ") > 1 Then
					apstrKigyoName = Mid(apstrKigyoName, InStr(apstrKigyoName, "  : ") + 4)
					If InStr(apstrKigyoName, " ") > 1 Then
						apstrKigyoName = Mid(apstrKigyoName, InStr(apstrKigyoName, " ") + 1)
					End If
				End If
			End If
			For xIdxMeisai = 0 To UBound(apKintaiDataListTbl, 2)
		%>
			<tr>
				<%	If apintReportType = 1 Then %>
				<td class="cell_field cell_right" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'従業員コード%>
					<% = apKintaiDataListTbl(7, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_left" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'氏名%>
					<% = apKintaiDataListTbl(8, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'区分%>
					<% = apKintaiDataListTbl(22, xIdxMeisai) %>
				</td>
				<%	Else %>
				<td class="cell_field cell_right" nowrap>
					<%'日付%>
					<span class="<% = apKintaiDataListTbl(97, xIdxMeisai) %>"><% = CLng(Right(apKintaiDataListTbl(12, xIdxMeisai),2)) %></span>
				</td>
				<td class="cell_field cell_center" nowrap>
					<%'曜日%>
					<span class="<% = apKintaiDataListTbl(97, xIdxMeisai) %>"><% = apKintaiDataListTbl(14, xIdxMeisai) %></span>
				</td>
				<%	End If %>
				<td class="cell_field cell_center" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'勤務区分%>
					<% = apKintaiDataListTbl(24, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center" nowrap>
					<%'出勤%>
					<% = apKintaiDataListTbl(25, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center" nowrap>
					<%'退勤%>
					<% = apKintaiDataListTbl(26, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center cell_KintaiClosable0" nowrap>
					<%'休憩1開始%>
					<% = apKintaiDataListTbl(27, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center cell_KintaiClosable0" nowrap>
					<%'休憩1終了%>
					<% = apKintaiDataListTbl(28, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center cell_KintaiClosable1" nowrap>
					<%'休憩2開始%>
					<% = apKintaiDataListTbl(29, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center cell_KintaiClosable1" nowrap>
					<%'休憩2終了%>
					<% = apKintaiDataListTbl(30, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center cell_KintaiClosable2" nowrap>
					<%'休憩3開始%>
					<% = apKintaiDataListTbl(31, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center cell_KintaiClosable2" nowrap>
					<%'休憩3終了%>
					<% = apKintaiDataListTbl(32, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_right cell_KintaiClosable3" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'実労働時間%>
                    <% = afFormatTimeItem(CDbl(apKintaiDataListTbl(33, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_KintaiClosable4" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'単価1時間%>
                    <% = afFormatTimeItem(CDbl(apKintaiDataListTbl(34, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_KintaiClosable5" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'単価2時間%>
                    <% = afFormatTimeItem(CDbl(apKintaiDataListTbl(35, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_KintaiClosable6" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'単価3時間%>
                    <% = afFormatTimeItem(CDbl(apKintaiDataListTbl(36, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_KintaiClosable7" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'単価4時間%>
                    <% = afFormatTimeItem(CDbl(apKintaiDataListTbl(37, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_KintaiClosable8" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'早出時間%>
                    <% = afFormatTimeItem(CDbl(apKintaiDataListTbl(40, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_KintaiClosable9" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'残業時間%>
                    <% = afFormatTimeItem(CDbl(apKintaiDataListTbl(39, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_KintaiClosable10" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'休憩時間%>
                    <% = afFormatTimeItem(CDbl(apKintaiDataListTbl(38, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_KintaiClosable11" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'ｶｳﾝﾄ1%>
                    <% If apintJissekiZeroHyoji = 1 OR cfNullToZero(apKintaiDataListTbl(42, xIdxMeisai)) <> 0 Then %>
					    <% = FormatNumber(cfNullToZero(apKintaiDataListTbl(42, xIdxMeisai)), 0, -1, 0, -1) %>
                    <% End If %>
				</td>
				<td class="cell_field cell_right cell_KintaiClosable11" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'ｶｳﾝﾄ2%>
                    <% If apintJissekiZeroHyoji = 1 OR cfNullToZero(apKintaiDataListTbl(43, xIdxMeisai)) <> 0 Then %>
					    <% = FormatNumber(cfNullToZero(apKintaiDataListTbl(43, xIdxMeisai)), 0, -1, 0, -1) %>
                    <% End If %>
				</td>
				<td class="cell_field cell_right cell_KintaiClosable11" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'ｶｳﾝﾄ3%>
                    <% If apintJissekiZeroHyoji = 1 OR cfNullToZero(apKintaiDataListTbl(44, xIdxMeisai)) <> 0 Then %>
					    <% = FormatNumber(cfNullToZero(apKintaiDataListTbl(44, xIdxMeisai)), 0, -1, 0, -1) %>
                    <% End If %>
				</td>
				<td class="cell_field cell_right cell_KintaiClosable12" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'人件費%>
					<% = afFormatJinkenhi(apKintaiDataListTbl(41, xIdxMeisai), apKintaiDataListTbl(73, xIdxMeisai), apKintaiDataListTbl(84, xIdxMeisai)) %>
				</td>
				<td class="cell_field cell_right cell_KintaiClosable13" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'交通費%>
                    <% If apintJissekiZeroHyoji = 1 OR cfNullToZero(apKintaiDataListTbl(72, xIdxMeisai)) <> 0 Then %>
					    <% = FormatNumber(cfNullToZero(apKintaiDataListTbl(72, xIdxMeisai)), 0, -1, 0, -1) %>
                    <% End If %>
				</td>
				<%	If CLng(Trim(CStr(Request("intSearchJyoken")))) = 3 Then %>
				<td class="cell_field cell_right" <% = cfIIf(apblnMeisaiDakokuHyoji, "rowspan=""2""", "") %> nowrap>
					<%'警告有無%>
					<% = apKintaiDataListTbl(90, xIdxMeisai) %>
				</td>
				<%	End If %>
			</tr>
			<%	If apblnMeisaiDakokuHyoji Then %>
			<tr>
				<td class="cell_ouen cell_center" nowrap>
					<%'打刻データ・出勤時間%>
					<% = apKintaiDataListTbl(74, xIdxMeisai) %>
				</td>
				<td class="cell_ouen cell_center" nowrap>
					<%'打刻データ・退勤時間%>
					<% = apKintaiDataListTbl(75, xIdxMeisai) %>
				</td>
				<td class="cell_ouen cell_center cell_KintaiClosable0" nowrap>
					<%'打刻データ・休憩1開始時間%>
					<% = apKintaiDataListTbl(76, xIdxMeisai) %>
				</td>
				<td class="cell_ouen cell_center cell_KintaiClosable0" nowrap>
					<%'打刻データ・休憩1終了時間%>
					<% = apKintaiDataListTbl(77, xIdxMeisai) %>
				</td>
				<td class="cell_ouen cell_center cell_KintaiClosable1" nowrap>
					<%'打刻データ・休憩2開始時間%>
					<% = apKintaiDataListTbl(78, xIdxMeisai) %>
				</td>
				<td class="cell_ouen cell_center cell_KintaiClosable1" nowrap>
					<%'打刻データ・休憩2終了時間%>
					<% = apKintaiDataListTbl(79, xIdxMeisai) %>
				</td>
				<td class="cell_ouen cell_center cell_KintaiClosable2" nowrap>
					<%'打刻データ・休憩3開始時間%>
					<% = apKintaiDataListTbl(80, xIdxMeisai) %>
				</td>
				<td class="cell_ouen cell_center cell_KintaiClosable2" nowrap>
					<%'打刻データ・休憩3終了時間%>
					<% = apKintaiDataListTbl(81, xIdxMeisai) %>
				</td>
			</tr>
			<%	End If %>
		<%
			Next
		End If
		%>
		</tbody>
		</table>
	</div>
<%
	ReDim xHeaderTitle(10)
	xHeaderTitle(0) = "応援元店舗"
	xHeaderTitle(1) = "応援<br>開始"
	xHeaderTitle(2) = "応援<br>終了"
	xHeaderTitle(3) = "応援<br>時間"
	xHeaderTitle(4) = "単価1<br>時間"
	xHeaderTitle(5) = "単価2<br>時間"
	xHeaderTitle(6) = "単価3<br>時間"
	xHeaderTitle(7) = "単価4<br>時間"
	xHeaderTitle(8) = "残業<br>時間"
	xHeaderTitle(9) = "応援<br>人件費"
	xHeaderTitle(10) = "応援<br>交通費"
	If apOuenInDataListCnt > 0 Then
%>
	<div id="divOuenInMeisai" class="clearfix nodisp" style="margin-top: 5px">
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
			<tr>
				<td class="cell_ouen cell_ouen_header" colspan="6" style="border-right: 0px">
					応援情報（入）
				</td>
				<%	For xIdx = 0 To UBound(xHeaderTitle) %>
				<td class="cell_ouen cell_ouen_header cell_OuenInClosable<% = xIdx %>" style="border-left: 0px;border-right:0px;">&nbsp;</td>
				<%	Next %>
			</tr>
			<tr>
				<td class="cell_header cell_center" nowrap>従業員<br>コード</td>
				<td class="cell_header cell_center" nowrap>氏名</td>
				<td class="cell_header cell_center" nowrap>区<br>分</td>
				<td class="cell_header cell_center" nowrap>勤務<br>区分</td>
				<td class="cell_header cell_center" nowrap>出勤</td>
				<td class="cell_header cell_center" nowrap>退勤</td>
				<%	For xIdx = 0 To UBound(xHeaderTitle) %>
				<td class="cell_header cell_nopadding cell_OuenInClosable<% = xIdx %>" nowrap>
					<div style="width:100%;height:100%;">
						<div class="right"><img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" alt="閉じる" class="img_button imgOuenInClose<% = xIdx %>" /></div>
						<table width="100%"><tr><td style="color: white; text-align: center;" nowrap><% = xHeaderTitle(xIdx) %></td></tr></table>
					</div>
				</td>
				<%	Next %>
			</tr>
		<%	For xIdxMeisai = 0 To UBound(apOuenInDataListTbl, 2) %>
			<tr>
				<td class="cell_field cell_right" nowrap>
					<%'従業員コード%>
					<% = apOuenInDataListTbl(7, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_left" nowrap>
					<%'氏名%>
					<% = apOuenInDataListTbl(8, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center" nowrap>
					<%'区分%>
					<% = apOuenInDataListTbl(22, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center" nowrap>
					<%'勤務区分%>
					<% = apOuenInDataListTbl(24, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center" nowrap>
					<%'出勤%>
					<% = apOuenInDataListTbl(25, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center" nowrap>
					<%'退勤%>
					<% = apOuenInDataListTbl(26, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_left cell_OuenInClosable0" nowrap>
					<%'応援先店舗%>
					<% = apOuenInDataListTbl(19, xIdxMeisai) %><% = apOuenInDataListTbl(20, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center cell_OuenInClosable1" nowrap>
					<%'応援開始%>
					<% = apOuenInDataListTbl(48, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center cell_OuenInClosable2" nowrap>
					<%'応援終了%>
					<% = apOuenInDataListTbl(49, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_right cell_OuenInClosable3" nowrap>
					<%'応援時間%>
                    <% = afFormatTimeItem(CDbl(apOuenInDataListTbl(50, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_OuenInClosable4" nowrap>
					<%'単価1時間%>
                    <% = afFormatTimeItem(CDbl(apOuenInDataListTbl(51, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_OuenInClosable5" nowrap>
					<%'単価2時間%>
                    <% = afFormatTimeItem(CDbl(apOuenInDataListTbl(52, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_OuenInClosable6" nowrap>
					<%'単価3時間%>
                    <% = afFormatTimeItem(CDbl(apOuenInDataListTbl(53, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_OuenInClosable7" nowrap>
					<%'単価4時間%>
                    <% = afFormatTimeItem(CDbl(apOuenInDataListTbl(54, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_OuenInClosable8" nowrap>
					<%'残業時間%>
                    <% = afFormatTimeItem(CDbl(apOuenInDataListTbl(55, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_OuenInClosable9" nowrap>
					<%'応援人件費%>
					<% = afFormatJinkenhi(apOuenInDataListTbl(56, xIdxMeisai), apOuenInDataListTbl(73, xIdxMeisai), apOuenInDataListTbl(84, xIdxMeisai)) %>
				</td>
				<td class="cell_field cell_right cell_OuenInClosable10" nowrap>
					<%'応援交通費%>
                    <% If apintJissekiZeroHyoji = 1 OR cfNullToZero(apOuenInDataListTbl(82, xIdxMeisai)) <> 0 Then %>
					    <% = FormatNumber(cfNullToZero(apOuenInDataListTbl(82, xIdxMeisai)), 0, -1, 0, -1) %>
                    <% End If %>
				</td>
			</tr>
		<%	Next %>
		</tbody>
		</table>
	</div>
<%
	End If
	If apOuenOutDataListCnt > 0 Then
%>
	<div id="divOuenOutMeisai" class="clearfix nodisp" style="margin-top: 5px">
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
			<tr>
				<td class="cell_ouen cell_ouen_header" colspan="6" style="border-right: 0px">
					応援情報（出）
				</td>
				<%	For xIdx = 0 To UBound(xHeaderTitle) %>
				<td class="cell_ouen cell_ouen_header cell_OuenOutClosable<% = xIdx %>" style="border-left: 0px;border-right:0px;">&nbsp;</td>
				<%	Next %>
			</tr>
			<tr>
				<td class="cell_header cell_center" nowrap>従業員<br>コード</td>
				<td class="cell_header cell_center" nowrap>氏名</td>
				<td class="cell_header cell_center" nowrap>区<br>分</td>
				<td class="cell_header cell_center" nowrap>勤務<br>区分</td>
				<td class="cell_header cell_center" nowrap>出勤</td>
				<td class="cell_header cell_center" nowrap>退勤</td>
	<%
		xHeaderTitle(0) = "応援先店舗"
	%>
				<%	For xIdx = 0 To UBound(xHeaderTitle) %>
				<td class="cell_header cell_nopadding cell_OuenOutClosable<% = xIdx %>" nowrap>
					<div style="width:100%;height:100%;">
						<div class="right"><img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" alt="閉じる" class="img_button imgOuenOutClose<% = xIdx %>" /></div>
						<table width="100%"><tr><td style="color: white; text-align: center;" nowrap><% = xHeaderTitle(xIdx) %></td></tr></table>
					</div>
				</td>
				<%	Next %>
			</tr>
		<%	For xIdxMeisai = 0 To UBound(apOuenOutDataListTbl, 2) %>
			<tr>
				<td class="cell_field cell_right" nowrap>
					<%'従業員コード%>
					<% = apOuenOutDataListTbl(7, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_left" nowrap>
					<%'氏名%>
					<% = apOuenOutDataListTbl(8, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center" nowrap>
					<%'区分%>
					<% = apOuenOutDataListTbl(22, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center" nowrap>
					<%'勤務区分%>
					<% = apOuenOutDataListTbl(24, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center" nowrap>
					<%'出勤%>
					<% = apOuenOutDataListTbl(25, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center" nowrap>
					<%'退勤%>
					<% = apOuenOutDataListTbl(26, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_left cell_OuenOutClosable0" nowrap>
					<%'応援元店舗%>
					<% = apOuenOutDataListTbl(19, xIdxMeisai) %><% = apOuenOutDataListTbl(20, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center cell_OuenOutClosable1" nowrap>
					<%'応援開始%>
					<% = apOuenOutDataListTbl(48, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_center cell_OuenOutClosable2" nowrap>
					<%'応援終了%>
					<% = apOuenOutDataListTbl(49, xIdxMeisai) %>
				</td>
				<td class="cell_field cell_right cell_OuenOutClosable3" nowrap>
					<%'応援時間%>
                    <% = afFormatTimeItem(CDbl(apOuenOutDataListTbl(50, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_OuenOutClosable4" nowrap>
					<%'単価1時間%>
                    <% = afFormatTimeItem(CDbl(apOuenOutDataListTbl(51, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_OuenOutClosable5" nowrap>
					<%'単価2時間%>
                    <% = afFormatTimeItem(CDbl(apOuenOutDataListTbl(52, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_OuenOutClosable6" nowrap>
					<%'単価3時間%>
                    <% = afFormatTimeItem(CDbl(apOuenOutDataListTbl(53, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_OuenOutClosable7" nowrap>
					<%'単価4時間%>
                    <% = afFormatTimeItem(CDbl(apOuenOutDataListTbl(54, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_OuenOutClosable8" nowrap>
					<%'残業時間%>
                    <% = afFormatTimeItem(CDbl(apOuenOutDataListTbl(55, xIdxMeisai))) %>
				</td>
				<td class="cell_field cell_right cell_OuenOutClosable9" nowrap>
					<%'応援人件費%>
					<% = afFormatJinkenhi(apOuenOutDataListTbl(56, xIdxMeisai), apOuenOutDataListTbl(73, xIdxMeisai), apOuenOutDataListTbl(84, xIdxMeisai)) %>
				</td>
				<td class="cell_field cell_right cell_OuenOutClosable10" nowrap>
					<%'応援交通費%>
                    <% If apintJissekiZeroHyoji = 1 OR cfNullToZero(apOuenOutDataListTbl(82, xIdxMeisai)) <> 0 Then %>
					    <% = FormatNumber(cfNullToZero(apOuenOutDataListTbl(82, xIdxMeisai)), 0, -1, 0, -1) %>
                    <% End If %>
				</td>
			</tr>
		<%	Next %>
		</tbody>
		</table>
	</div>
<%
	End If
	If apintReportType = 2 Then
%>
<select id="selHidJyugyoinName" class="nodisp">
	<% Call csMakeTblList(apJyugyoinNameListTbl, apJyugyoinNameListCnt, 0, 1, apstrJyugyoin) %>
</select>
<%
	End If
%>
<script language="javascript">
<!--
	$("#idNengappiNameDetail").html("<% = apstrNengappiNameDetail %>");
<%
	If apKintaiDataListCnt > 0 Then
			Call asOutputDebugModeLogMessage("asCreateHtmlMeisaiAjax(report_meisaiAjax.asp):apKintaiDataListTbl(2, 0)=" & apKintaiDataListTbl(2, 0))
			Call asOutputDebugModeLogMessage("asCreateHtmlMeisaiAjax(report_meisaiAjax.asp):apKintaiDataListTbl(16, 0)=" & apKintaiDataListTbl(16, 0))
		If apintFcMode = 1 Or apintFcMode = 2 Then
%>
	frmMovePage_KintaiNyuryoku.hidKigyoCd.value = <% = apKintaiDataListTbl(2, 0) %>;
	frmMovePage_Keikokusha.hidKigyoCd.value = <% = apKintaiDataListTbl(2, 0) %>;
<%
		End If
%>
	frmMovePage_KintaiNyuryoku.hidSelTenpo.value = <% = apKintaiDataListTbl(16, 0) %>;
	
<%
		If xintSearchJyoken > 0 Then
%>
		frmMovePage_KintaiNyuryoku.hidShainCd.value = "<% = apKintaiDataListTbl(6, 0) %>";
<%
		End If
%>
	$("#idLinkArea").show();
<%
	Else
%>
	$("#idLinkArea").hide();
<%
	End If
%>
	$("#selTenpoName").val("<% = apstrTenpo %>");
	<%	If apstrKigyoName <> "" Then %>
		$("#lblKigyoName").html("<% = apstrKigyoName %>");
	<%	End If %>
	<%	If apstrJyugyoinName <> "" Then %>
		$("#lblJyugyoinName").html("<% = apstrJyugyoinName %>");
	<%	End If %>
	<%	If apintReportType = 2 Then %>
	$("#lblBushoName").html("<% = xBushoName %>");
	if (cfIsSelectBox("selJyugyoinName")) {
		$("#selJyugyoinName").html($("#selHidJyugyoinName").html());
	}
	<%	End If %>
	<%	If CLng(Trim(CStr(Request("intSearchJyoken")))) = 2 Or CLng(Trim(CStr(Request("intSearchJyoken")))) = 3 Then %>
	frmMovePage_KintaiNyuryoku.hidFromY.value = "<% = LEFT(apstrFromGatsudo, 4) %>";
	frmMovePage_KintaiNyuryoku.hidFromM.value = "<% = RIGHT(apstrFromGatsudo, 2) %>";
	<%	End If %>
	$("#imgSubPrevData").css("visibility", "<% = cfIIf(apblnButtonPrevVisible, "visible", "hidden") %>");
	$("#imgSubNextData").css("visibility", "<% = cfIIf(apblnButtonNextVisible, "visible", "hidden") %>");
	$("#divControlArea").css("visibility", "visible");
//-->
</script>
<%
End Sub

Function afFormatJinkenhi(ByVal vJinkenHi, ByVal vShowFlg, ByVal vHasuu)
'************************************************************************
'*	関数名			: Function afFormatJinkenhi
'*	機能概要		: 人件費書式設定
'*	引数			: ByVal vJinkenHi   :人件費(IN)
'*					: ByVal vShowFlg    :人件費表示ﾌﾗｸﾞ(IN)
'*					: ByVal vHasuu      :金額計算端数(IN)
'*	戻り値			: 人件費書式文字列
'*	備考			:
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xValue
	If CStr(vShowFlg) = "0" OR (apintJissekiZeroHyoji=0 AND vJinkenHi=0 ) Then
		afFormatJinkenhi = ""
	Else
		xValue = cfRoundNumber(CLng(vHasuu), cfNullToZero(vJinkenHi))
		afFormatJinkenhi = FormatNumber(xValue, 0, -1, 0, -1)
	End If
End Function


Function afFormatTimeItem(ByVal vstrTime)
'************************************************************************
'*	関数名			: Function afFormatTimeItem
'*	機能概要		: 時間に関する書式設定
'*	引数			: ByVal vstrTime   : 時間文字列
'*	戻り値			: 時間書式文字列
'*	備考			:
'*  更新履歴        : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 新規作成 by 藤本
'************************************************************************
    afFormatTimeItem = ""
    If apintJissekiZeroHyoji = 1 OR cfNullToZero(vstrTime) <> 0 Then
        If apJikanHyojiHouhou = P_CON_JIKAN_HYOJI_60 Then
			afFormatTimeItem = cfConvertDecimalToSexagesimal(cfNullToZero(vstrTime))
        Else
			afFormatTimeItem = FormatNumber(cfNullToZero(vstrTime), 2, -1, 0, -1)
        End If
    End If
End Function


Sub asCreateHtmlMeisaiAjax_Error()
'************************************************************************
'*	関数名			: Sub asCreateHtmlMeisaiAjax_Error
'*	機能概要		: エラーメッセージ表示HTMLの作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
	Call asMake_MessageHtml_Height(apstrMessage, "100px")
%>
<input type="hidden" id="hidIsMeisaiNotFound" value="<% = cfIIf(apblnIsMeisaiNotFound, "1", "0") %>" />
<script language="javascript">
<!--
	frmMovePage_KintaiNyuryoku.hidSelTenpo.value = 0;
	$("#selTenpoName").val("<% = apstrTenpo %>");
	$("#lblKigyoName").html("");
	<%	If apstrJyugyoinName <> "" Then %>
		$("#lblJyugyoinName").html("<% = apstrJyugyoinName %>");
	<%	End If %>
	<%	If apintReportType = 2 Then %>
	$("#lblBushoName").html("");
	if (cfIsSelectBox("selJyugyoinName")) {
		$("#selJyugyoinName").html($("#selHidJyugyoinName").html());
	}
	frmMovePage_KintaiNyuryoku.hidShainCd.value = 0;
	<%	End If %>
	<%	If CLng(Trim(CStr(Request("intSearchJyoken")))) = 2 Or CLng(Trim(CStr(Request("intSearchJyoken")))) = 3 Then %>
	frmMovePage_KintaiNyuryoku.hidFromY.value = "<% = LEFT(apstrFromGatsudo, 4) %>";
	frmMovePage_KintaiNyuryoku.hidFromM.value = "<% = RIGHT(apstrFromGatsudo, 2) %>";
	<%	End If %>
	$("#imgSubPrevData").css("visibility", "<% = cfIIf(apblnButtonPrevVisible, "visible", "hidden") %>");
	$("#imgSubNextData").css("visibility", "<% = cfIIf(apblnButtonNextVisible, "visible", "hidden") %>");
//-->
</script>
<%
End Sub
%>
