<!-- meisai_common_vbs -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : meisai_common_vbs.asp
'*  機能概要    : 明細画面の共通関数
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加 by tamura
'*              : Rev 14.7.2   前回実行時刻の取得を追加、exe実行パス取得処理追加、売上予算の警告表示に条件を追加 by 吉村
'*              : Rev 14.9.24  No.14_030 アメイズ発注量制限対応 by 吉村
'************************************************************************
If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
	'ﾀﾌﾞﾚｯﾄ
	%>
	<!--#INCLUDE FILE="meisai_ipad_view.asp"-->
	<%	
End If
If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'ｽﾏｰﾄﾌｫﾝ
	%>
	<!--#INCLUDE FILE="meisai_iphone_view.asp"-->
	<%	
End If
	'PC
If cfEqDeviceType(G_CON_DEVICE_PC) Then
	%>
	<!--#INCLUDE FILE="meisai_view.asp"-->
	<%	
end if
%>
<%
'************************************************************************
'*	ファイル名	: meisai_common_vbs.asp
'*	版数		: 001
'*	機能概要	: 発注量計算の明細画面を作成
'*	備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'*	           	: Rev 14.2.14   棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加 by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = TH_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_thf390 %>">
<title><%=P_CON_TITLE%></title>
</head>
<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>
<%
	'■ 変数宣言
	Dim apintPhase			'【処理フェーズ】
	'0   :予測結果表示ボタン押下遷移
	'1   :発注数量計算ボタン押下遷移
	'2   :ページ移動時処理押下処理
	'3   :更新押下時処理
	'100 :EXE処理終了:正常終了(100)	
	'998:Exeデータ無し
	'999:ExeDBｴﾗｰ(else)
	'else:エラー
	Dim agstrChkTime		'更新チェック時間
	Dim apstrSysDate		'システム日付(ワーク作成日付 明細初期表示時に取得)
	Dim agstrKirikaeTime	
	Dim apstrReferenceFrom
	Dim apstrReferenceTo
	Dim apstrCalculationFrom
	Dim apstrCalculationTo
	Dim aplngSelPage	
	
	Dim aplngRecNum
	Dim aplngRecCnt
	Dim apintPageHoukou
	Dim apstrHyojiTbl()
	Dim apstrHyojiResult
	Dim apstrLastUpdateDate
	
	Dim apintActionPhase	'0:予測結果表示、1:発注予測実行
	
	Dim apErrCnt
	Dim apHacchuYosokuJikkouFlg		'0:予測結果表示 1:発注予測実行(コメント表示用)
	
	Dim apHacchuTourokuTblFlg	'発注データ作成先TBL 0:H_発注F 1:H_発注予定F
	
	Dim apintMeisaiSearchKbn						'明細検索区(0:全件、1:発注数不正、2:棚卸未実施)
	Dim apintTankaTaniHyojiFlag						'単価単位表示フラグ (0:非表示、1:表示)
	Dim apintUriageJissekiDataNoneDayExsistFlag		'参照期間内に(実際の)A_日別売上Fがない日の存在有無(0:全売上日有、1:データがない売上日が存在)
	Dim apstrSansyoUriageYosanFromDate				'参照期間実際の参照From日付
	Dim apstrSansyoUriageYosanToDate				'参照期間実際の参照To日付
	Dim apintUriageYosanDataNoneDayExsistFlag		'予測期間内に(実際の)A_日別売上予算Fがない日の存在有無(0:全売上日有、1:データがない売上日が存在)
	Dim apstrYosokuUriageYosanFromDate				'予測期間実際の参照From日付
	Dim apstrYosokuUriageYosanToDate				'予測期間実際の参照To日付
	
	'■ 定数宣言
	'以下定数は、WH_発注入力更新のSELECT順に合わせる
	'【共通 (WH_発注量計算一時データ)】
	Const G_CON_KIGYOCD   = 0			'企業CD
	Const G_CON_TENPOCD  = 1			'店舗CD
	Const G_CON_BUMONCD     = 2			'部門CD
	Const G_CON_SHIIRECD    = 3			'仕入先CD
	Const G_CON_SHIIRENM    = 4			'仕入先名称
	Const G_CON_HAISOCD        = 5		'配送パターンCD
	Const G_CON_HAISONM        = 6		'配送パターン名称
	Const G_CON_KIGYOSYOKUZAICD     = 7	'企業食材CD
	Const G_CON_KIGYOSYOKUZAINM   = 8	'企業食材名称
	Const G_CON_H_TANI   = 9			'単位名称
	Const G_CON_H_IRISU   = 10			'発注入数
	Const G_CON_TENPOBAIKA   = 11		'店舗売価
	Const G_CON_YOSOKUHYOTEISU   = 12	'予測期間発注予定数
	Const G_CON_HSU   = 13				'訂正後発注数
	Const G_CON_KIKAKUNM = 14			'規格
	Const G_CON_H_KEISAMHOUHOU = 15		'発注支援計算方法
	Const G_CON_NOUHINKAISU = 16			'納品回数
	Const G_CON_KOUSEIHI = 17			'構成比
	Const G_CON_EIGYOSYOCD = 18			'営業所CD
	Const G_CON_NOUHINBI = 19			'納品日
	Const G_CON_KAMOKCD = 20			'科目CD
	Const G_CON_TORIATUKAIKAISI = 21			'取扱開始日
	Const G_CON_SINTORIATUKAIKAISI = 22			'新取扱開始日
	Const G_CON_TORIATUKAISYURYOBI = 23			'取扱終了日
	Const G_CON_SINTORIATUKAISYURYOBI = 24		'新取扱終了日
	Const G_CON_HACCHUFID = 25					'H_発注F or H_発注予定F のID 
	
	'【afGetTempWK WH_発注量計算一時 データ取得】
	'１～１５ 共通 
	Const G_CON_TEMPWK_KINGAKU   			= 16			'金額
	Const G_CON_TEMPWK_ZENTANASU 			= 17			'前回棚卸数
	Const G_CON_TEMPWK_ZENTANAMIJISSI 		= 18			'前回棚卸未実施フラグ
	Const G_CON_TEMPWK_KONTANASU 			= 19			'今回棚卸数
	Const G_CON_TEMPWK_KONTANAMIJISSI 		= 20			'今回棚卸未実施フラグ
	Const G_CON_TEMPWK_SANSYOKIKANSIIRESU   = 21			'参照期間仕入数
	Const G_CON_TEMPWK_SANSYOKIKANMIKENPINSU= 22			'参照期間未検品数
	Const G_CON_TEMPWK_YOSOKUKIKANNYUKASU 	= 23			'予測期間入荷数
	Const G_CON_TEMPWK_TANAOROSIMIJISSIFLG 	= 24			'棚卸未実施対象フラグ
	Const G_CON_TEMPWK_HACHUSUHUSEIFLG	 	= 25			'発注数不正フラグ
	Const G_CON_TEMPWK_AMOUNT_LIMIT	 		= 26			'週間発注制限数
	
	Const P_CON_IMG_HACHUSUERROR            = "images/exclamation_pink.png"
	Const P_CON_IMG_TANAOROSIMIJISSI        = "images/exclamation_deepblue.png"
	
	
%>
<%
Sub asRequestSet
'************************************************************************
'*	ファイル名	: Sub asRequestSet
'*	版数		: 001
'*	機能概要	: リクエスト値のセット
'*	備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'*	           	: Rev 14.2.14   棚卸未実施、未検品/使用数マイナスチェック機能追加 by tamura
'************************************************************************
	
	'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
	
		Dim objBASP
	
		Set objBASP = Server.CreateObject("BASP21")
		'システム日付
		agstrChkTime = objBASP.Base64(Trim(CStr(Request("hidChkTime"))), 5)
		apstrSysDate = objBASP.Base64(Trim(CStr(Request("hidDateTime"))), 5)
		If agstrChkTime = "" Then
			apstrSysDate = cfSetDatetime()
			agstrChkTime = apstrSysDate
		End If
		
		Set objBASP = Nothing
	else
		'システム日付
		agstrChkTime = Trim(CStr(request("hidChkTime")))
		apstrSysDate = Trim(CStr(request("hidDateTime")))
		If agstrChkTime = "" Then
			apstrSysDate = cfSetDatetime()
			agstrChkTime = apstrSysDate
		End If
	end if		
		
	apstrSessionId = Session.SessionID
	'フェーズフラグ取得
	
	apintPhase = CInt(Trim(CStr(Request("hidPhase"))))
	apintActionPhase = cfRequestToCInt("hidActionPhase", apintPhase)

	apstrID = Trim(Cstr(Request("hidID")))	
	aplngKigyoCd = CStr(Session("wk_ComCD"))
	aplngTenpoCd = Trim(Cint(Request("selTenpo")))
	if Trim(Request("selBumon")) <> "NOSELECT" then
		aplngBumonCd = Trim(Cint(right(Request("selBumon"),4)))
	else
		aplngBumonCd = 0
	end if
	
	if request("syokiSelBumon") <> "" then
		apintSyokiSelBumon = request("syokiSelBumon")
	else
		apintSyokiSelBumon = request("selBumon")
	end if
	
	apintYearReferenceFrom = Trim(Cint(Request("selYearReferenceFrom")))
	apintMonthReferenceFrom = Trim(Cint(Request("selMonthReferenceFrom")))
	apintDayReferenceFrom = Trim(Cint(Request("selDayReferenceFrom")))
	
	apintYearReferenceTo = Trim(Cint(Request("selYearReferenceTo")))
	apintMonthReferenceTo = Trim(Cint(Request("selMonthReferenceTo")))
	apintDayReferenceTo = Trim(Cint(Request("selDayReferenceTo")))
	
	apintYearCalculationFrom = Trim(Cint(Request("selYearCalculationFrom")))
	apintMonthCalculationFrom = Trim(Cint(Request("selMonthCalculationFrom")))
	apintDayCalculationFrom = Trim(Cint(Request("selDayCalculationFrom")))
	
	apintYearCalculationTo = Trim(Cint(Request("selYearCalculationTo")))
	apintMonthCalculationTo = Trim(Cint(Request("selMonthCalculationTo")))
	apintDayCalculationTo = Trim(Cint(Request("selDayCalculationTo")))
	
	if Trim(Request("selBunrui")) <> "NOSELECT" then
		apintSelBunrui = Trim(Cstr(right(Request("selBunrui"),4)))
	else
		apintSelBunrui = 0
	end if
	
	if request("syokiSelBunrui") <> "" then
		apintSyokiSelBunrui = request("syokiSelBunrui")
	else
		apintSyokiSelBunrui = request("selBunrui")
	end if
	
	if Trim(Request("selShiire")) <> "" and Trim(Request("selShiire")) <> "NOSELECT" then
		apintSelShiire = Trim(right(Request("selShiire"),8))
	else
		apintSelShiire = 0
	end if
	
	if request("syokiSelShiire") <> "" then
		apintSyokiSelShire = request("syokiSelShiire")
	else
		apintSyokiSelShire = request("selShiire")
	end if
	
	apintHyojiKensu = Cint(Request("selKensu"))
	aplngRecNum      = Request("hidRecNum")		'ページのレコードナンバー
	aplngSelPage     = Request("hidSelPage")
	If aplngSelPage  = "" Then
		aplngSelPage = 1
	End If
	apintPageHoukou = Request("hidPageHoukou")
	if apintPageHoukou = "" then
		apintPageHoukou =0
	end if
	
	apstrReferenceFrom = right("0000" & apintYearReferenceFrom,4) & "/" & right("00" & apintMonthReferenceFrom,2) & "/" & right("00" & apintDayReferenceFrom,2)
	apstrReferenceTo = right("0000" & apintYearReferenceTo,4) & "/" & right("00" & apintMonthReferenceTo,2) & "/" & right("00" & apintDayReferenceTo,2)
	apstrCalculationFrom = right("0000" & apintYearCalculationFrom,4) & "/" & right("00" & apintMonthCalculationFrom,2) & "/" & right("00" & apintDayCalculationFrom,2)
	apstrCalculationTo = right("0000" & apintYearCalculationTo,4) & "/" & right("00" & apintMonthCalculationTo,2) & "/" & right("00" & apintDayCalculationTo,2)
	
	select case apintPhase
		case 0
			apHacchuYosokuJikkouFlg = 0
		case 1
			apHacchuYosokuJikkouFlg = 1
		case else
			apHacchuYosokuJikkouFlg = request("hidHacchuYosokuJikkouFlg")
	end select
	
	if request("hidDispNoHeaderFlg") = "" then
		apintDispNoHeaderFlg = 0
	else
		apintDispNoHeaderFlg = request("hidDispNoHeaderFlg")
	end if
	
	if request("hidMeisaiSearchKbn") <> "" then
		apintMeisaiSearchKbn = request("hidMeisaiSearchKbn")
	else
		apintMeisaiSearchKbn = P_CON_MEISAI_SEARCH_KBN_ALL
	end if
	
	apintTankaTaniHyojiFlag = request("hidCheckTankaTani")
	
	'売上データ存在チェック
	apintUriageJissekiDataNoneDayExsistFlag	= request("hidUriageJissekiDataNoneDayExsistFlag")
	apstrSansyoUriageYosanFromDate			= request("hidSansyoUriageYosanFromDate")
	apstrSansyoUriageYosanToDate			= request("hidSansyoUriageYosanToDate")
	apintUriageYosanDataNoneDayExsistFlag	= request("hidUriageYosanDataNoneDayExsistFlag")
	apstrYosokuUriageYosanFromDate			= request("hidYosokuUriageYosanFromDate")
	apstrYosokuUriageYosanToDate			= request("hidYosokuUriageYosanToDate")

end sub
%>

<%
Sub asMakeMeisaiHTML
'************************************************************************
'*	関数名		: Sub asMakeMeisaiHTML
'*	版数		: 005
'*	機能概要	: 明細表示
'*	引数		: なし
'*  備考		:
'*	更新履歴	: Rev 12.10.22  新規作成 by tamura
'************************************************************************
	'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		call asMakeMeisaiHTML_iPad
		exit sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		call asMakeMeisaiHTML_iPhone
		exit sub
	End If
	'PC
	call asMakeMeisaiHTML_PC

end sub
%>
<%
Function afInsHacchuKeisanShiteiJyokenF()
'************************************************************************
'*	関数名		: Function afInsHacchuKeisanShiteiJyokenF() 
'*	機能概要	: H_発注量計算指定条件F データ登録
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xReferenceFromDate
	Dim xReferenceToDate
	Dim xReferenceFrom
	Dim xReferenceTo
	
	afInsHacchuKeisanShiteiJyokenF = False
	
On Error Resume Next
		

	'参照期間は、画面指定日付に +1する
	xReferenceFromDate = DateAdd("d", 1, apstrReferenceFrom)
	xReferenceFrom = right("0000" & Year(xReferenceFromDate),4) & "/" & right("00" & Month(xReferenceFromDate),2) &  "/" & right("00" & Day(xReferenceFromDate),2)
	
	'xReferenceToDate = DateAdd("d", 1, apstrReferenceTo)
	'xReferenceTo = right("0000" & Year(xReferenceToDate),4) & "/" & right("00" & Month(xReferenceToDate),2) &  "/" & right("00" & Day(xReferenceToDate),2)
	
	'同条件が存在しているかチェック
	'指定条件検索 (ID取得)
	If Not afGetHacchuKeisanShiteiJyokenF() Then
		Exit function
	End If
	
	'トランザクション開始
	objconn.BeginTrans
	
	if apstrID = "" then
	
		xSql = ""
		xSql = xSql & " INSERT INTO H_発注量計算指定条件F "
		xSql = xSql & " (企業CD "
		xSql = xSql & " ,店舗CD "
		xSql = xSql & " ,部門CD "
		xSql = xSql & " ,参照期間FROM "
		xSql = xSql & " ,参照期間TO "
		xSql = xSql & " ,予測期間FROM "
		xSql = xSql & " ,予測期間TO "
		xSql = xSql & " ,ﾕｰｻﾞID "
		xSql = xSql & " ,更新日付) "
		xSql = xSql & " VALUES "
		xSql = xSql & " ( " & Session("wk_ComCd")
		xSql = xSql & "  ," & aplngTenpoCd
		xSql = xSql & "  ," & aplngBumonCd
		xSql = xSql & "  ,'" & xReferenceFrom & "'"
		xSql = xSql & "  ,'" & apstrReferenceTo & "'"
		xSql = xSql & "  ,'" & apstrCalculationFrom & "'"
		xSql = xSql & "  ,'" & apstrCalculationTo & "'"
		xSql = xSql & "  ,'" & CStr(Session("LogonID")) & "'"
		xSql = xSql & "  ,'" & apstrSysDate & "'"
		xSql = xSql & " ) "
	
		'Call csOutputLogTxt(err.number, "afInsHacchuKeisanShiteiJyokenF(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Debug",SESSION("PROCID"))
				
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintError = 99
			Call csOutputLogTxt(err.number, "afInsHacchuKeisanShiteiJyokenF(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			Call cfCloseDatabase
			Exit Function
		End If

		'最新のIDを変数に格納
		xSql = ""
		xSql = xSql & ";SELECT SCOPE_IDENTITY() AS SCOPE" 
		Select Case cfGetSearchData(xSql, apstrID, False)
			Case SQL_NG
				objConn.RollbackTrans
				apintError = 99
				Call csOutputLogTxt(err.number, "afInsHacchuKeisanShiteiJyokenF(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
				Call cfCloseDatabase
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
				apintError = 99
				Call cfCloseDatabase
				Exit Function
		End Select

	else
		'ユーザ、更新日付の更新を行う。
		xSql = ""
		xSql = xSql & " UPDATE H_発注量計算指定条件F "
		xSql = xSql & " SET ﾕｰｻﾞID = '" & CStr(Session("LogonID")) & "'"
		xSql = xSql & " , 更新日付 = '" & apstrSysDate & "'"
		xSql = xSql & " WHERE H_発注量計算指定条件F.ID = " & apstrID
	
		'Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Debug",SESSION("PROCID"))
				
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintError = 99
			Call csOutputLogTxt(err.number, "afInsHacchuKeisanShiteiJyokenF(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			Call cfCloseDatabase
			Exit Function
		end if
	end if
	'コミット
	objConn.CommitTrans
		
	'正常終了
	afInsHacchuKeisanShiteiJyokenF = True
	
End Function


Function afInsTempWK()
'************************************************************************
'*	関数名		: Function afInsTempWK() 
'*	機能概要	: 一時ワーク作成
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.10.22 新規作成 by tamura
'*	           	: Rev 12.12.18 バグ修正（業態・部門が複数存在時ｴﾗｰとなるバグ） by tamura
'*	           	: Rev 14.2.14  棚卸未実施、発注数不正チェック機能追加 by tamura
'*              : Rev 14.9.24  No.14_030 アメイズ発注量制限対応 by 吉村
'************************************************************************
	Dim xSql	
	Dim xIdx
	Dim xIndex
	Dim xlngRecCnt
	Dim xTempTbl()
	Dim xTemp
	
	Dim xRecCnt
	
	afInsTempWK = False
	
On Error Resume Next
		
	'WH_発注量計算一時ワークを削除する
	xSql = "DELETE FROM WH_発注量計算一時 "
	xSql = xSql & "WHERE (SESSIONID = '" & Session.SessionID & "') AND (作成日時 = '" & apstrSysDate & "') "
	objConn.execute(xSql)
	if err <> 0 then
		apintError = 99
		Call csOutputLogTxt(err.number, "afInsTempWK(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
		Call cfCloseDatabase
		exit function
	end if
	
	'日数計算
	xTemp = DateDiff("d", apstrCalculationFrom, apstrCalculationTo) + 1
	
	xSql = ""
	xSql = xSql & " INSERT INTO WH_発注量計算一時 "
	xSql = xSql & "            (SESSIONID "
	xSql = xSql & "            ,作成日時 "
	xSql = xSql & "            ,条件ID "
	xSql = xSql & "            ,企業CD "
	xSql = xSql & "            ,店舗CD "
	xSql = xSql & "            ,部門CD "
	xSql = xSql & "            ,仕入先CD "
	xSql = xSql & "            ,配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "            ,企業食材CD "
	xSql = xSql & "            ,業者食材CD "
	xSql = xSql & "            ,発注入数 "
	xSql = xSql & "            ,店舗売価 "
	xSql = xSql & "            ,発注支援計算方法 "
	xSql = xSql & "            ,参照期間FROM棚卸金額 "
	xSql = xSql & "            ,参照期間FROM棚卸数 "
	xSql = xSql & "            ,参照期間TO棚卸金額 "
	xSql = xSql & "            ,参照期間TO棚卸数 "
	xSql = xSql & "            ,参照期間店舗仕入金額 "
	xSql = xSql & "            ,予測期間発注予定金額 "
	xSql = xSql & "            ,予測期間発注予定数 "
	xSql = xSql & "            ,訂正後発注数 "
	xSql = xSql & "            ,納品回数 "
	xSql = xSql & "            ,参照期間仕入数 "
	xSql = xSql & "            ,参照期間未検品数 "
	xSql = xSql & "            ,参照期間FROM棚卸未実施フラグ "
	xSql = xSql & "            ,参照期間TO棚卸未実施フラグ "
	xSql = xSql & "            ,予測期間入荷予定数 "
	xSql = xSql & "            ,週間発注制限数 "
	xSql = xSql & "            ,ﾕｰｻﾞID "
	xSql = xSql & "            ,更新日付) "
	
	xSql = xSql & " SELECT "
	xSql = xSql & "        '" & Session.SessionID & "'"
	xSql = xSql & "       ,'" & apstrSysDate & "'"
	xSql = xSql & "       ,H_発注量計算食材F.条件ID "
	xSql = xSql & "       ,H_発注量計算食材F.企業CD "
	xSql = xSql & "       ,H_発注量計算食材F.店舗CD "
	xSql = xSql & "       ,H_発注量計算食材F.部門CD "
	xSql = xSql & "       ,H_発注量計算食材F.仕入先CD "
	xSql = xSql & "       ,M_業者企業食材.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "       ,H_発注量計算食材F.企業食材CD "
	xSql = xSql & "       ,H_発注量計算食材F.業者食材CD "
	xSql = xSql & "       ,H_発注量計算食材F.発注入数 "
	xSql = xSql & "       ,H_発注量計算食材F.店舗売価 "
	xSql = xSql & "       ,H_発注量計算食材F.発注支援計算方法 "
	xSql = xSql & "       ,H_発注量計算食材F.参照期間FROM棚卸金額 "
	xSql = xSql & "       ,H_発注量計算食材F.参照期間FROM棚卸数 "
	xSql = xSql & "       ,H_発注量計算食材F.参照期間TO棚卸金額 "
	xSql = xSql & "       ,H_発注量計算食材F.参照期間TO棚卸数 "
	xSql = xSql & "       ,H_発注量計算食材F.参照期間店舗仕入金額 "
	xSql = xSql & "       ,H_発注量計算食材F.予測期間発注予定金額 "
	xSql = xSql & "       ,H_発注量計算食材F.予測期間発注予定数 "
	xSql = xSql & "       ,H_発注量計算食材F.訂正後発注数 "
	xSql = xSql & "       ,H_発注量計算食材F.納品回数 "
	xSql = xSql & "       ,H_発注量計算食材F.参照期間仕入数 "
	xSql = xSql & "       ,H_発注量計算食材F.参照期間未検品数 "
	xSql = xSql & "       ,H_発注量計算食材F.参照期間FROM棚卸未実施フラグ "
	xSql = xSql & "       ,H_発注量計算食材F.参照期間TO棚卸未実施フラグ "
	xSql = xSql & "       ,H_発注量計算食材F.予測期間入荷予定数 "
	xSql = xSql & "       ,ISNULL(CEILING(([M_食材別発注制限設定].[週間発注制限数] * " & xTemp & ") / 7), 0) "
	xSql = xSql & "  ,'" & CStr(Session("LogonID")) & "'"
	xSql = xSql & "  ,'" & apstrSysDate & "'"
	xSql = xSql & " FROM H_発注量計算食材F "
	xSql = xSql & " LEFT JOIN M_店舗別食材終了日設定 "
	xSql = xSql & " ON H_発注量計算食材F.企業CD=M_店舗別食材終了日設定.企業CD "
	xSql = xSql & " AND H_発注量計算食材F.店舗CD=M_店舗別食材終了日設定.店舗CD "
	xSql = xSql & " AND H_発注量計算食材F.企業食材CD=M_店舗別食材終了日設定.企業食材CD "
	'「M_食材別発注制限設定.週間発注制限数」の加味（※日数/7も加味(端数切上)・※※今回は "店舗単位の設定ありき" とする）
	xSql = xSql & " LEFT JOIN [M_食材別発注制限設定]"
	xSql = xSql & " ON [M_食材別発注制限設定].[企業CD] = H_発注量計算食材F.企業CD"
	xSql = xSql & " AND [M_食材別発注制限設定].[業態CD] = 0"
	xSql = xSql & " AND [M_食材別発注制限設定].[店舗CD] = H_発注量計算食材F.店舗CD"
	xSql = xSql & " AND [M_食材別発注制限設定].[企業食材CD] = H_発注量計算食材F.企業食材CD"
	xSql = xSql & " LEFT JOIN H_発注量計算指定条件F "
	xSql = xSql & " ON H_発注量計算食材F.条件ID=H_発注量計算指定条件F.ID "
	
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & "      SELECT  "
	xSql = xSql & "      VM_企業店舗食材WK.企業CD "
	xSql = xSql & "      , VM_企業店舗食材WK.店舗CD "
	xSql = xSql & "      , VM_企業店舗食材WK.企業食材CD "
	xSql = xSql & "      , VM_企業店舗食材WK.新仕入先開始日 "
	xSql = xSql & "      , M_業者企業食材.業者CD AS 仕入先CD "
	xSql = xSql & "      , M_業者企業食材.業者食材CD "
	xSql = xSql & "      , M_業者企業食材.取扱開始日 AS 取扱開始日 "
	xSql = xSql & "      ,CASE WHEN VM_企業店舗食材WK.取扱終了日_発注仕入 > CASE WHEN M_業者企業食材.取扱終了日 > M_業者企業食材.取引終了日 "
	xSql = xSql & "                                                               THEN M_業者企業食材.取引終了日 "
	xSql = xSql & "                                                               ELSE M_業者企業食材.取扱終了日 END  "
	xSql = xSql & "             THEN CASE WHEN M_業者企業食材.取扱終了日 > M_業者企業食材.取引終了日 "
	xSql = xSql & "                       THEN M_業者企業食材.取引終了日 "
	xSql = xSql & "                       ELSE M_業者企業食材.取扱終了日 END "
	xSql = xSql & "             ELSE VM_企業店舗食材WK.取扱終了日_発注仕入 "
	xSql = xSql & "         END AS 取扱終了日 "
	xSql = xSql & "      , 新M_業者企業食材.取扱開始日 AS 新取扱開始日 "
	xSql = xSql & "      , CASE WHEN VM_企業店舗食材WK.取扱終了日_発注仕入 > CASE WHEN 新M_業者企業食材.取扱終了日 > 新M_業者企業食材.取引終了日 "
	xSql = xSql & "                                                               THEN 新M_業者企業食材.取引終了日 "
	xSql = xSql & "                                                               ELSE 新M_業者企業食材.取扱終了日 END  "
	xSql = xSql & "             THEN CASE WHEN 新M_業者企業食材.取扱終了日 > 新M_業者企業食材.取引終了日 "
	xSql = xSql & "                       THEN 新M_業者企業食材.取引終了日 "
	xSql = xSql & "                       ELSE 新M_業者企業食材.取扱終了日 END "
	xSql = xSql & "             ELSE VM_企業店舗食材WK.取扱終了日_発注仕入 "
	xSql = xSql & "         END AS 新取扱終了日 "
	
	xSql = xSql & " 	FROM "
	xSql = xSql & " (SELECT M_店舗.企業CD "
	xSql = xSql & "              , M_店舗.店舗CD "
	xSql = xSql & "              , M_店舗.業態CD "
	xSql = xSql & "              , M_店舗.FC区分 "
	xSql = xSql & "              , M_企業食材.企業食材CD "
	xSql = xSql & "              , IsNull(M_食材店舗単価.新仕入先開始日, IsNull(M_食材地区単価.新仕入先開始日, M_企業食材.新仕入先開始日)) AS 新仕入先開始日 "
	xSql = xSql & "              , IsNull(M_食材店舗単価.旧食材ID, IsNull(M_食材地区単価.旧食材ID, M_企業食材.旧食材ID)) AS 旧食材ID "
	xSql = xSql & "              , IsNull(M_食材店舗単価.新食材ID, IsNull(M_食材地区単価.新食材ID, M_企業食材.新食材ID)) AS 新食材ID "
	xSql = xSql & "              , M_企業食材.大分類CD "
	xSql = xSql & "              , M_企業食材.中分類CD "
	xSql = xSql & "              , M_企業食材.配送区分 "
	xSql = xSql & "              , IsNull(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') 取扱終了日_発注仕入 "
	xSql = xSql & "           FROM M_企業 "
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_店舗 "
	xSql = xSql & "             ON M_企業.企業CD = M_店舗.企業CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_配送店舗設定 "
	xSql = xSql & "             ON M_企業.企業CD = M_配送店舗設定.企業CD "
	xSql = xSql & "            AND M_店舗.店舗CD = M_配送店舗設定.店舗CD "
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_企業食材 "
	xSql = xSql & "             ON M_企業.企業CD = M_企業食材.企業CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_食材地区単価 "
	xSql = xSql & "             ON M_企業.企業CD = M_食材地区単価.企業CD "
	xSql = xSql & "            AND M_店舗.地区CD = M_食材地区単価.地区CD "
	xSql = xSql & "            AND M_企業食材.企業食材CD = M_食材地区単価.企業食材CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_食材店舗単価 "
	xSql = xSql & "             ON M_企業.企業CD=M_食材店舗単価.企業CD "
	xSql = xSql & "            AND M_店舗.店舗CD=M_食材店舗単価.店舗CD "
	xSql = xSql & "            AND M_企業食材.企業食材CD=M_食材店舗単価.企業食材CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_店舗別食材終了日設定 "
	xSql = xSql & "             ON M_企業.企業CD = M_店舗別食材終了日設定.企業CD "
	xSql = xSql & "            AND M_店舗.店舗CD = M_店舗別食材終了日設定.店舗CD "
	xSql = xSql & "            AND M_企業食材.企業食材CD = M_店舗別食材終了日設定.企業食材CD "
	xSql = xSql & "        ) AS VM_企業店舗食材WK       "
	xSql = xSql & " LEFT JOIN  "
	xSql = xSql & "        (SELECT M_業者企業食材.* "
	xSql = xSql & "              , M_店舗仕入先選択.店舗CD "
	xSql = xSql & "              , M_店舗仕入先選択.自動検品区分 "
	xSql = xSql & "              , IsNull(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 取引終了日 "
	xSql = xSql & "           FROM M_業者企業食材 "
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_店舗仕入先選択 "
	xSql = xSql & "             ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD "
	xSql = xSql & "            AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
	xSql = xSql & "        ) M_業者企業食材 "
	xSql = xSql & "     ON VM_企業店舗食材WK.企業CD = M_業者企業食材.企業CD "
	xSql = xSql & "    AND VM_企業店舗食材WK.旧食材ID  = M_業者企業食材.食材ID "
	xSql = xSql & "    AND VM_企業店舗食材WK.店舗CD = M_業者企業食材.店舗CD "
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "        (SELECT M_業者企業食材.* "
	xSql = xSql & "              , M_店舗仕入先選択.店舗CD "
	xSql = xSql & "              , M_店舗仕入先選択.自動検品区分 "
	xSql = xSql & "              , IsNull(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 取引終了日 "
	xSql = xSql & "           FROM M_業者企業食材 "
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_店舗仕入先選択 "
	xSql = xSql & "             ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD  "
	xSql = xSql & "            AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
	xSql = xSql & "        ) 新M_業者企業食材 "
	xSql = xSql & "     ON VM_企業店舗食材WK.企業CD = 新M_業者企業食材.企業CD "
	xSql = xSql & "    AND VM_企業店舗食材WK.新食材ID = 新M_業者企業食材.食材ID "
	xSql = xSql & "    AND VM_企業店舗食材WK.店舗CD = 新M_業者企業食材.店舗CD "
	xSql = xSql & "    AND IsNull(VM_企業店舗食材WK.新食材ID, 0) <> 0 "
	xSql = xSql & "   ) VM_店舗使用食材WK      "
	xSql = xSql & " ON H_発注量計算食材F.企業CD = VM_店舗使用食材WK.企業CD "
	xSql = xSql & " AND H_発注量計算食材F.店舗CD = VM_店舗使用食材WK.店舗CD "
	xSql = xSql & " AND H_発注量計算食材F.企業食材CD = VM_店舗使用食材WK.企業食材CD "
	xSql = xSql & " AND ((VM_店舗使用食材WK.取扱開始日 <= H_発注量計算指定条件F.予測期間TO "
	xSql = xSql & "			AND VM_店舗使用食材WK.取扱終了日 >= H_発注量計算指定条件F.予測期間FROM "
	xSql = xSql & "      ) "
	xSql = xSql & "     OR  "
	xSql = xSql & "		(ISNULL(VM_店舗使用食材WK.新取扱開始日,'9999/99/99') <= H_発注量計算指定条件F.予測期間TO "
	xSql = xSql & "			AND VM_店舗使用食材WK.新取扱終了日 >= H_発注量計算指定条件F.予測期間FROM "
	xSql = xSql & "      ) "
	xSql = xSql & "    ) "
'	'配送パターン毎で構成比0のもの 売上予算がないデータを除くためのTBL
'	xSql = xSql & " LEFT JOIN  "
'	xSql = xSql & " (SELECT 条件ID,企業CD,店舗CD,部門CD,仕入先CD,配送ﾊﾟﾀｰﾝCD  "
'	xSql = xSql & " FROM H_発注量計算売上実績予算F  "
'	xSql = xSql & " WHERE 条件ID =" & apstrID	
'	xSql = xSql & " AND 企業CD = " & aplngKigyoCd 
'	xSql = xSql & " AND 店舗CD = " & aplngTenpoCd
'	xSql = xSql & " AND 部門CD = " & aplngBumonCd
'	if apintSelShiire <> 0 then
'		xSql = xSql & " AND 仕入先CD = " & apintSelShiire
'	end if
'	xSql = xSql & " AND 売上予算金額 > 0  "
'	xSql = xSql & " ) AS H_発注量計算売上実績予算F "
'	xSql = xSql & " ON H_発注量計算食材F.条件ID = H_発注量計算売上実績予算F.条件ID "
'	xSql = xSql & " AND H_発注量計算食材F.企業CD = H_発注量計算売上実績予算F.企業CD "
'	xSql = xSql & " AND H_発注量計算食材F.店舗CD = H_発注量計算売上実績予算F.店舗CD "
'	xSql = xSql & " AND H_発注量計算食材F.部門CD = H_発注量計算売上実績予算F.部門CD "
'	xSql = xSql & " AND H_発注量計算食材F.仕入先CD = H_発注量計算売上実績予算F.仕入先CD "
'	xSql = xSql & " AND H_発注量計算食材F.配送ﾊﾟﾀｰﾝCD = H_発注量計算売上実績予算F.配送ﾊﾟﾀｰﾝCD "
	
	xSql = xSql & "  INNER JOIN ( "
	xSql = xSql & "  SELECT 企業CD,企業食材CD "
	xSql = xSql & "    FROM M_食材管理設定 "
	xSql = xSql & "   GROUP BY 企業CD,企業食材CD )M_食材管理設定 "
	xSql = xSql & " ON M_食材管理設定.企業CD = H_発注量計算食材F.企業CD "
	xSql = xSql & " AND M_食材管理設定.企業食材CD = H_発注量計算食材F.企業食材CD "
	'企業設定 "
	xSql = xSql & "   LEFT JOIN ( "
	xSql = xSql & "  SELECT * "
	xSql = xSql & "    FROM M_食材管理設定 "
	xSql = xSql & "   WHERE 企業cd = " & aplngKigyoCd 
	xSql = xSql & "     AND 業態cd = 0 "
	xSql = xSql & "     AND 店舗cd = 0 "
	xSql = xSql & "     AND 部門cd = 0 ) M_食材管理設定_企業 "
	xSql = xSql & "     ON M_食材管理設定.企業CD = M_食材管理設定_企業.企業CD "
	xSql = xSql & "    AND M_食材管理設定.企業食材CD = M_食材管理設定_企業.企業食材CD "
	'業態設定 "
	xSql = xSql & "   LEFT JOIN ( "
	xSql = xSql & " 	SELECT M_食材管理設定.*     "
	xSql = xSql & " 	 FROM M_食材管理設定     "
	xSql = xSql & " 	 LEFT JOIN M_店舗 "
	xSql = xSql & " 	 ON M_食材管理設定.企業CD = M_店舗.企業CD "
	xSql = xSql & " 	 AND M_食材管理設定.業態CD = M_店舗.業態CD "
	xSql = xSql & " 	 WHERE M_食材管理設定.企業cd = " & aplngKigyoCd 
	xSql = xSql & " 	  AND M_店舗.店舗CD = " & aplngTenpoCd
	xSql = xSql & " 	  AND M_食材管理設定.店舗cd = 0  "
	xSql = xSql & " 	  AND M_食材管理設定.部門cd = 0  "
	xSql = xSql & "    ) M_食材管理設定_業態 "
	xSql = xSql & "     ON M_食材管理設定.企業CD = M_食材管理設定_業態.企業CD "
	xSql = xSql & "    AND M_食材管理設定.企業食材CD = M_食材管理設定_業態.企業食材CD "
	'店舗設定 "
	xSql = xSql & "   LEFT JOIN ( "
	xSql = xSql & "  SELECT * "
	xSql = xSql & "    FROM M_食材管理設定 "
	xSql = xSql & "   WHERE 企業cd = " & aplngKigyoCd 
	xSql = xSql & "     AND 業態cd = 0 "
	xSql = xSql & "     AND 店舗cd = " & aplngTenpoCd
	xSql = xSql & "     AND 部門cd = 0 ) M_食材管理設定_店舗 "
	xSql = xSql & "     ON M_食材管理設定.企業CD = M_食材管理設定_店舗.企業CD "
	xSql = xSql & "    AND M_食材管理設定.企業食材CD = M_食材管理設定_店舗.企業食材CD "
	'部門設定 "
	xSql = xSql & "   LEFT JOIN ( "
	xSql = xSql & "  SELECT * "
	xSql = xSql & "    FROM M_食材管理設定 "
	xSql = xSql & "   WHERE 企業cd = " & aplngKigyoCd 
	xSql = xSql & "     AND 業態cd = 0 "
	xSql = xSql & "     AND 店舗cd <> 0 "
	if aplngBumonCd <> 0 then
		xSql = xSql & "     AND 部門cd = " & aplngBumonCd
	end if
	xSql = xSql & "     AND 部門cd <> 0) M_食材管理設定_部門 "
	xSql = xSql & "     ON M_食材管理設定.企業CD = M_食材管理設定_部門.企業CD "
	xSql = xSql & "    AND M_食材管理設定.企業食材CD = M_食材管理設定_部門.企業食材CD "
	'配送ﾊﾟﾀｰﾝ
	xSql = xSql & " LEFT JOIN M_業者企業食材 "
	xSql = xSql & " ON H_発注量計算食材F.企業CD=M_業者企業食材.企業CD "
	xSql = xSql & " AND H_発注量計算食材F.仕入先CD = M_業者企業食材.業者CD "
	xSql = xSql & " AND H_発注量計算食材F.企業食材CD=M_業者企業食材.企業食材CD "
	xSql = xSql & " AND H_発注量計算食材F.業者食材CD=M_業者企業食材.業者食材CD "

	If apintSelBunrui <> "0" Then
		'発注分類CDが検索条件に存在する時
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 食材CD"
		xSql = xSql & "             , 優先順位"
		If left(apintSyokiSelBunrui,1) = "G" Then
			'業態発注分類CDが検索条件		
			xSql = xSql & "          FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               M_店舗"
			xSql = xSql & "            ON M_店舗.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD"
			xSql = xSql & "           AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD" 
			xSql = xSql & "         WHERE M_店舗.企業CD = " & aplngKigyoCd 
			xSql = xSql & "           AND M_店舗.店舗CD = " & aplngTenpoCd
			xSql = xSql & "           AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & apintSelBunrui
		Else
			'発注分類CDが検索条件
			xSql = xSql & "          FROM M_ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
			xSql = xSql & "           AND 店舗CD = " & aplngTenpoCd
			xSql = xSql & "           AND 発注分類CD = " & apintSelBunrui
		End If
		xSql = xSql & "       ) AS WK_ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "    ON H_発注量計算食材F.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	End If
	
	xSql = xSql & " WHERE "
	xSql = xSql & " H_発注量計算食材F.条件ID = " & apstrID	
	xSql = xSql & " AND VM_店舗使用食材WK.企業CD IS NOT NULL "
	xSql = xSql & " AND H_発注量計算食材F.店舗CD =" & aplngTenpoCd
	xSql = xSql & " AND H_発注量計算食材F.部門CD =" & aplngBumonCd
	if apintSelShiire <> 0 then
		xSql = xSql & " AND H_発注量計算食材F.仕入先CD = " & apintSelShiire
	end if
'	xSql = xSql & " AND H_発注量計算売上実績予算F.条件ID IS NOT NULL "
	'発注支援計算方法が 0 のものは省く
	xSql = xSql & "      AND (CASE WHEN M_食材管理設定_部門.企業CD IS NOT NULL THEN M_食材管理設定_部門.発注支援計算方法 "
	xSql = xSql & "             ELSE CASE WHEN M_食材管理設定_店舗.企業CD IS NOT NULL THEN M_食材管理設定_店舗.発注支援計算方法 "
	xSql = xSql & "                       ELSE CASE WHEN M_食材管理設定_業態.企業CD IS NOT NULL THEN M_食材管理設定_業態.発注支援計算方法 "
	xSql = xSql & "                                 ELSE M_食材管理設定_企業.発注支援計算方法 "
	xSql = xSql & "                            END "
	xSql = xSql & "                  END  "
	xSql = xSql & "                  END)  <> 0 "
	
			
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsTempWK(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
		Call cfCloseDatabase
		Exit Function
	End If
		
	
	'「週間発注制限数」の加味
	xSql = ""
	xSql = xSql & "UPDATE [WH_発注量計算一時] SET"
	xSql = xSql & " [訂正後発注数] = CASE"
	xSql = xSql & " WHEN [週間発注制限数] > 0 AND [週間発注制限数] < [訂正後発注数]"
	xSql = xSql & " THEN [週間発注制限数]"
	xSql = xSql & " ELSE [訂正後発注数]"
	xSql = xSql & " END"
	xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
	xSql = xSql & " AND [作成日時] = '" & apstrSysDate & "'"
	xSql = xSql & " AND [条件ID] = " & apstrID	
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afInsTempWK(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
		Call cfCloseDatabase
		Exit Function
	End If
	
	'正常終了
	afInsTempWK = True
	
End Function

Function afIsExistsMikenpin()
'************************************************************************
'*  関数名		: Function afIsExistsMikenpin()
'*  機能概要	: 未検品データの存在チェック
'*  引数		: xintMode	          : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd    : ログオン企業CD
'*				: xstrLogonTenpoIndex : 選択店舗Index(0:全店舗)
'*				: xstrLogonUserId     : ログオンユーザID
'*      　　　	: xintTenpoKbn        : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrKitenDay        : 基点日
'*      　　　	: xDbConnectFlag      : DB接続フラグ
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	afIsExistsMikenpin = False
	
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & " FROM WH_発注量計算一時"	
	xSql = xSql & " WHERE "
	xSql = xSql & " WH_発注量計算一時.条件ID = " & apstrID
	xSql = xSql & " AND WH_発注量計算一時.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & " AND WH_発注量計算一時.作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " AND WH_発注量計算一時.参照期間未検品数 > 0 "
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afIsExistsMikenpin(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			apintError = 99
			Exit Function
		Case SQL_SUCCESS
			apintError = 13
			Exit Function
	End Select
	
	afIsExistsMikenpin = True
	
End Function

Function afGetTempWK()
'************************************************************************
'*  関数名      : Function afGetTempWK() 
'*  機能概要    : WH_発注量計算一時 データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 12.12.18 バグ修正（業態・部門が複数存在時ｴﾗｰとなるバグ） by tamura
'*              : Rev 14.7.2   前回実行時刻の取得を追加 by 吉村
'*              : Rev 14.9.2   発注支援計算方法＝５(定量（固定）)の追加に対応 by 吉村
'*              : Rev 14.9.24  No.14_030 アメイズ発注量制限対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xReferenceFromDate
	Dim xReferenceFrom
	
	afGetTempWK = False
	
On Error Resume Next
	
	xSql = ""
	xSql = xSql & " SELECT  "
	xSql = xSql & "  WH_発注量計算一時.企業CD "					'0
	xSql = xSql & " ,WH_発注量計算一時.店舗CD "					'1
	xSql = xSql & " ,WH_発注量計算一時.部門CD "					'2
	xSql = xSql & " ,WH_発注量計算一時.仕入先CD "				'3
	xSql = xSql & " ,M_企業仕入先.仕入先略称 "					'4
	xSql = xSql & " ,WH_発注量計算一時.配送パターンCD "			'5
	xSql = xSql & " ,M_仕入先配送パターン.配送ﾊﾟﾀｰﾝ名称 "		'6
	xSql = xSql & " ,WH_発注量計算一時.企業食材CD "				'7
	xSql = xSql & " ,M_企業食材.企業食材名称 "					'8
	xSql = xSql & " ,M_単位.単位名称 "							'9
	xSql = xSql & " ,WH_発注量計算一時.発注入数 "				'10
	xSql = xSql & " ,WH_発注量計算一時.店舗売価 "				'11
	xSql = xSql & " ,WH_発注量計算一時.予測期間発注予定数 "		'12
	xSql = xSql & " ,WH_発注量計算一時.訂正後発注数 "			'13
	xSql = xSql & " ,M_業者企業食材.規格 "						'14
	xSql = xSql & " ,WH_発注量計算一時.発注支援計算方法 "		'15
	xSql = xSql & " ,ROUND(WH_発注量計算一時.発注入数 * WH_発注量計算一時.店舗売価 * WH_発注量計算一時.訂正後発注数,0) AS 金額"		'16
	xSql = xSql & " ,WH_発注量計算一時.参照期間FROM棚卸数 "				'17
	xSql = xSql & " ,WH_発注量計算一時.参照期間FROM棚卸未実施フラグ "	'18
	xSql = xSql & " ,WH_発注量計算一時.参照期間TO棚卸数 "				'19
	xSql = xSql & " ,WH_発注量計算一時.参照期間TO棚卸未実施フラグ "		'20
	xSql = xSql & " ,WH_発注量計算一時.参照期間仕入数 "					'21
	xSql = xSql & " ,WH_発注量計算一時.参照期間未検品数 "				'22
	xSql = xSql & " ,WH_発注量計算一時.予測期間入荷予定数 "				'23
	
	xSql = xSql & " ,CASE"
	xSql = xSql & "  WHEN (参照期間TO棚卸未実施フラグ = 1"
	xSql = xSql & "       OR "
	xSql = xSql & "        (参照期間FROM棚卸未実施フラグ = 1 AND WH_発注量計算一時.発注支援計算方法 <> 1 AND WH_発注量計算一時.発注支援計算方法 <> 5)" '定量の場合は、FROMは条件に加味しない
	xSql = xSql & "       )"
	xSql = xSql & "  THEN 1 ELSE 0 END "								'24:棚卸未実施対象フラグ
	
	xSql = xSql & " ,CASE"
	xSql = xSql & "  WHEN (WH_発注量計算一時.発注支援計算方法 = 2"
	xSql = xSql & "        AND "
	xSql = xSql & "        ((WH_発注量計算一時.参照期間FROM棚卸数 + WH_発注量計算一時.参照期間仕入数 - WH_発注量計算一時.参照期間TO棚卸数) < 0"
	xSql = xSql & "          OR"
	xSql = xSql & "          WH_発注量計算一時.参照期間未検品数 > 0"
	xSql = xSql & "        )"
	xSql = xSql & "       ) THEN 1 ELSE 0 END "							'25:発注数不正フラグ（未検品/使用数ﾏｲﾅｽ）
	xSql = xSql & " ,WH_発注量計算一時.週間発注制限数 "					'26
	If apintSelBunrui <> "0" Then
		xSql = xSql & " ,WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
	end if
	'元テーブル "
	xSql = xSql & "   FROM WH_発注量計算一時 "
	
	xSql = xSql & " INNER JOIN M_企業食材 "
	xSql = xSql & " ON WH_発注量計算一時.企業CD = M_企業食材.企業CD "
	xSql = xSql & " AND WH_発注量計算一時.企業食材CD = M_企業食材.企業食材CD "
	xSql = xSql & " LEFT JOIN M_業者企業食材 "
	xSql = xSql & " ON WH_発注量計算一時.企業CD = M_業者企業食材.企業CD "
	xSql = xSql & " AND WH_発注量計算一時.仕入先CD = M_業者企業食材.業者CD "
	xSql = xSql & " AND WH_発注量計算一時.企業食材CD = M_業者企業食材.企業食材CD "
	xSql = xSql & " AND WH_発注量計算一時.業者食材CD = M_業者企業食材.業者食材CD "
	xSql = xSql & " LEFT JOIN M_単位 "
	xSql = xSql & " ON M_業者企業食材.発注単位 = M_単位.単位CD "
	xSql = xSql & " LEFT JOIN M_企業仕入先 "
	xSql = xSql & " ON WH_発注量計算一時.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & " AND WH_発注量計算一時.仕入先CD = M_企業仕入先.仕入先CD "
	xSql = xSql & " LEFT JOIN M_仕入先配送パターン "
	xSql = xSql & " ON WH_発注量計算一時.企業CD = M_仕入先配送パターン.企業CD "
	xSql = xSql & " AND WH_発注量計算一時.仕入先CD = M_仕入先配送パターン.仕入先CD "
	xSql = xSql & " AND WH_発注量計算一時.配送パターンCD = M_仕入先配送パターン.配送パターンCD "	
'	xSql = xSql & " LEFT JOIN M_店舗別食材終了日設定 "
'	xSql = xSql & " ON WH_発注量計算一時.企業CD=M_店舗別食材終了日設定.企業CD "
'	xSql = xSql & " AND WH_発注量計算一時.店舗CD=M_店舗別食材終了日設定.店舗CD "
'	xSql = xSql & " AND M_企業食材.企業食材CD=M_店舗別食材終了日設定.企業食材CD "

	If apintSelBunrui <> "0" Then
		'発注分類CDが検索条件に存在する時
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 食材CD"
		xSql = xSql & "             , 優先順位"
		If left(apintSyokiSelBunrui,1) = "G" Then
			'業態発注分類CDが検索条件		
			xSql = xSql & "          FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               M_店舗"
			xSql = xSql & "            ON M_店舗.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD"
			xSql = xSql & "           AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD" 
			xSql = xSql & "         WHERE M_店舗.企業CD = " & aplngKigyoCd 
			xSql = xSql & "           AND M_店舗.店舗CD = " & aplngTenpoCd
			xSql = xSql & "           AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & apintSelBunrui
		Else
			'発注分類CDが検索条件
			xSql = xSql & "          FROM M_ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
			xSql = xSql & "           AND 店舗CD = " & aplngTenpoCd
			xSql = xSql & "           AND 発注分類CD = " & apintSelBunrui
		End If
		xSql = xSql & "       ) AS WK_ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "    ON WH_発注量計算一時.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	End If
	
	xSql = xSql & " WHERE "
	xSql = xSql & " WH_発注量計算一時.条件ID = " & apstrID
	xSql = xSql & " AND WH_発注量計算一時.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & " AND WH_発注量計算一時.作成日時 = '" & apstrSysDate & "'"
	'if apintPhase = 0 then
		'予測結果表示ボタン押下時のみ
		if apintSelShiire <> 0 then
			xSql = xSql & " AND WH_発注量計算一時.仕入先CD = " & apintSelShiire
		end if	
	'発注支援計算方法が 0 のものは省く
	xSql = xSql & "      AND WH_発注量計算一時.発注支援計算方法 <> 0 "
	
	select case cint(apintMeisaiSearchKbn)
		case P_CON_MEISAI_SEARCH_KBN_MIKENPIN_SIYOSUMAINASU
		'未検品/使用数ﾏｲﾅｽ
			xSql = xSql & " AND (WH_発注量計算一時.発注支援計算方法 = 2 AND ((WH_発注量計算一時.参照期間FROM棚卸数 + WH_発注量計算一時.参照期間仕入数 - WH_発注量計算一時.参照期間TO棚卸数) < 0"
			xSql = xSql & "             OR WH_発注量計算一時.参照期間未検品数 > 0) " 
			xSql = xSql & "     ) "
		case P_CON_MEISAI_SEARCH_KBN_TANAOROSIMI
		'棚卸未実施
			xSql = xSql & "      AND (参照期間TO棚卸未実施フラグ = 1"
			xSql = xSql & "     OR (参照期間FROM棚卸未実施フラグ = 1 AND WH_発注量計算一時.発注支援計算方法 <> 1 AND WH_発注量計算一時.発注支援計算方法 <> 5)" '定量の場合は、FROMは条件に加味しない
			xSql = xSql & "          ) "
		case P_CON_MEISAI_SEARCH_KBN_HACHUTEISEI
			xSql = xSql & " AND WH_発注量計算一時.予測期間発注予定数 <> WH_発注量計算一時.訂正後発注数 "
	end select
	
'↓ ORDER BY ↓
	xSql = xSql & " ORDER BY"
	If apintSelBunrui <> "0" Then
		xSql = xSql & "       WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
	Else
		xSql = xSql & "       WH_発注量計算一時.仕入先CD"
		xSql = xSql & "     , WH_発注量計算一時.配送パターンCD"
	End If
	xSql = xSql & "     , M_企業食材.大分類CD"
	xSql = xSql & "     , M_企業食材.中分類CD"
	xSql = xSql & "     , M_企業食材.企業食材CD"
	'Call csOutputLogTxt(err.number, "afGetTempWK(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Debug",agProcId)
	
	'SQL実行
	apstrHyojiResult = cfMkSearchTbl(xSql,apintPageHoukou, apintHyojiKensu, aplngRecNum, aplngRecCnt, apstrHyojiTbl, false)
	Select Case apstrHyojiResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Select Case apintPhase
				Case 2 'ページ移動時処理押下処理
					'正常終了
					afGetTempWK = True
				Case else
					Call cfCloseDatabase
					if cstr(apHacchuYosokuJikkouFlg)="1" then
						apintError = 91
					else
						apintError = 90
					end if
			End Select
			
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTempWK(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			apintError = 99
			Call cfCloseDatabase
			Exit Function
	End Select
	
	If apintActionPhase = 0 Then
		'参照期間は、画面指定日付に +1する
		xReferenceFromDate = DateAdd("d", 1, apstrReferenceFrom)
		xReferenceFrom = right("0000" & Year(xReferenceFromDate),4) & "/" & right("00" & Month(xReferenceFromDate),2) &  "/" & right("00" & Day(xReferenceFromDate),2)
		'前回実行時刻の取得
		xSql = "SELECT TOP 1"
		xSql = xSql & " LEFT([更新日付], 16) AS 前回更新日付"
		xSql = xSql & " FROM [H_発注量計算指定条件F] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = " & Session("wk_ComCd")
		xSql = xSql & " AND [店舗CD] = " & aplngTenpoCd
		xSql = xSql & " AND [部門CD] = " & aplngBumonCd
		xSql = xSql & " AND [参照期間FROM] = '" & xReferenceFrom & "'"
		xSql = xSql & " AND [参照期間TO] = '" & apstrReferenceTo & "'"
		xSql = xSql & " AND [予測期間FROM] = '" & apstrCalculationFrom & "'"
		xSql = xSql & " AND [予測期間TO] = '" & apstrCalculationTo & "'"
		xSql = xSql & " ORDER BY [更新日付] DESC"
		
		Select Case cfGetSearchData(xSql, apstrLastUpdateDate, False)
		Case SQL_NG,SQL_DATA_NONE
			'エラーもデータ無しも無視
			apstrLastUpdateDate = ""
		Case Else
			'SQL_SUCCESS
		End Select
	Else
		apstrLastUpdateDate = ""
	End If
	
	'正常終了
	afGetTempWK = True
	
End Function


Function afGetHacchuKeisanShiteiJyokenF()
'************************************************************************
'*	関数名		: Function afGetHacchuKeisanShiteiJyokenF() 
'*	機能概要	: H_発注量計算指定条件F データ取得
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xReferenceFromDate
	Dim xReferenceToDate
	Dim xReferenceFrom
	Dim xReferenceTo
		
	afGetHacchuKeisanShiteiJyokenF = False
	
On Error Resume Next
		
	'参照期間は、画面指定日付に +1する
	xReferenceFromDate = DateAdd("d", 1, apstrReferenceFrom)
	xReferenceFrom = right("0000" & Year(xReferenceFromDate),4) & "/" & right("00" & Month(xReferenceFromDate),2) &  "/" & right("00" & Day(xReferenceFromDate),2)
	
	'xReferenceToDate = DateAdd("d", 1, apstrReferenceTo)
	'xReferenceTo = right("0000" & Year(xReferenceToDate),4) & "/" & right("00" & Month(xReferenceToDate),2) &  "/" & right("00" & Day(xReferenceToDate),2)
				
	xSql = ""
	xSql = xSql & " SELECT  "
	xSql = xSql & "  H_発注量計算指定条件F.ID "
	xSql = xSql & " FROM H_発注量計算指定条件F "
	
	xSql = xSql & " WHERE "
	xSql = xSql & " H_発注量計算指定条件F.企業CD = " & aplngKigyoCd
	xSql = xSql & " AND H_発注量計算指定条件F.店舗CD = " & aplngTenpoCd
	xSql = xSql & " AND H_発注量計算指定条件F.部門CD = " & aplngBumonCd
	xSql = xSql & " AND H_発注量計算指定条件F.参照期間FROM = '" & xReferenceFrom & "'"
	xSql = xSql & " AND H_発注量計算指定条件F.参照期間TO = '" & apstrReferenceTo & "'"
	xSql = xSql & " AND H_発注量計算指定条件F.予測期間FROM = '" & apstrCalculationFrom & "'"
	xSql = xSql & " AND H_発注量計算指定条件F.予測期間TO = '" & apstrCalculationTo & "'"
	
	'Call csOutputLogTxt(err.number, "afGetHacchuKeisanShiteiJyokenF(crw.asp):" & err.Description & "【SQL】" & xSql, "Debug",SESSION("PROCID"))
			
	'SQL実行
	Select Case cfGetSearchData(xSql,apstrID,false)
		Case SQL_DATA_NONE,SQL_DATA_DEL
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHacchuKeisanShiteiJyokenF(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			apintError = 99
			Call cfCloseDatabase
			Exit Function
	End Select
	
	'正常終了
	afGetHacchuKeisanShiteiJyokenF = True
	
End Function
Function afUpdTempWK()
'************************************************************************
'*	関数名		: Function afUpdTempWK() 
'*	機能概要	: WH_発注量計算一時 データ更新
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xTemp
	Dim xSql
	Dim xIdx
	Dim xKensu		'更新データ数
	Dim xSuryo		'発注量
	Dim xFoodCd		'食材CD
	
	
	afUpdTempWK = False
	
On Error Resume Next
		
	'他ユーザ更新チェック
	xSql = ""
	xSql = xSql & "SELECT WH_発注量計算一時.作成日時"
	xSql = xSql & "  FROM WH_発注量計算一時"
	xSql = xSql & " WHERE WH_発注量計算一時.作成日時 > '" & apstrSysDate & "'"
	xSql = xSql & " AND WH_発注量計算一時.条件ID = " & apstrID
	xSql = xSql & " AND WH_発注量計算一時.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & " AND WH_発注量計算一時.作成日時 = '" & apstrSysDate & "'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdTempWK(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			apintError = 99
			Call cfCloseDatabase
			Exit Function
		Case SQL_SUCCESS
			'他ユーザからの更新有り,更新は不可
			apintError = 4
			Call cfCloseDatabase
			Exit Function
	End Select
	

	'更新データ数取得
	xKensu = Request("hidKensu")
	If xKensu = "" Then
		afUpdTempWK = True
		Exit Function
	End If
	
	'トランザクション開始
	objconn.BeginTrans
	
	'If cfEqDeviceType(G_CON_DEVICE_PC) Then
		Dim aryFoodCd
		aryFoodCd = split(request("hidAllSyokuzaiCds"),",")
		Dim arySuryo
		arySuryo = split(request("hidAllHattyuryos"),",")	
	'end if

	For xIdx = 0 To CInt(xKensu) - 1
		
		'If cfEqDeviceType(G_CON_DEVICE_PC) Then
			'食材CD
			xFoodCd = aryFoodCd(xIdx)
			'発注量
			xSuryo = arySuryo(xIdx)
			If xSuryo = "" Or Isnull(xSuryo) Then
				xSuryo = 0
			End If
		'else
		'	'食材CD
		'	xFoodCd = Request("hidSyokuzaiCd" & xIdx)
		'	'発注量
		'	xSuryo = Request("txtHacchuryo" & xIdx)
		'	If xSuryo = "" Or Isnull(xSuryo) Then
		'		xSuryo = 0
		'	End If
		'end if
	
		xSql = ""
		xSql = xSql & " UPDATE WH_発注量計算一時 "
		xSql = xSql & " SET 訂正後発注数 = " & xSuryo
		xSql = xSql & " WHERE WH_発注量計算一時.条件ID = " & apstrID
		xSql = xSql & " AND WH_発注量計算一時.SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & " AND WH_発注量計算一時.作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & " AND 企業CD    = " & aplngKigyoCd
		'xSql = xSql & " AND 店舗CD    = " & aplngTenpoCd
		'xSql = xSql & " AND 部門CD    = " & aplngBumonCd
		xSql = xSql & " AND WH_発注量計算一時.企業食材CD = '" & xFoodCd & "'"
	
		'Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Debug",SESSION("PROCID"))
				
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintError = 99
			Call csOutputLogTxt(err.number, "afUpdTempWK(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			Call cfCloseDatabase
			Exit Function
		End If

	next

	'コミット
	objConn.CommitTrans
	
	'正常終了
	afUpdTempWK = True
	
End Function

Function afGetHacchuKihonSetteiM()
'************************************************************************
'*	関数名		: Function afGetHacchuKihonSetteiM() 
'*	機能概要	: M_発注基本設定データ取得
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xCnt
	
	afGetHacchuKihonSetteiM = False
	
On Error Resume Next
			
	xSql = xSql & " SELECT   "
	xSql = xSql & " (CASE WHEN M_発注基本設定_店舗.企業CD IS NOT NULL THEN M_発注基本設定_店舗.発注データ作成先TBL  "
	xSql = xSql & "  ELSE M_発注基本設定_企業.発注データ作成先TBL END ) 発注データ作成先TBL  "
	xSql = xSql & " FROM   "
	xSql = xSql & " M_発注基本設定 "
	xSql = xSql & " LEFT JOIN  "
	xSql = xSql & " (SELECT 企業CD,発注データ作成先TBL  "
	xSql = xSql & " FROM M_発注基本設定  "
	xSql = xSql & " WHERE 企業CD = " & CLng(aplngKigyoCd)
	xSql = xSql & " AND 店舗CD =0  "
	xSql = xSql & " ) M_発注基本設定_企業  "
	xSql = xSql & " ON M_発注基本設定.企業CD = M_発注基本設定_企業.企業CD "
	xSql = xSql & " LEFT JOIN   "
	xSql = xSql & " (SELECT 企業CD,店舗CD,発注データ作成先TBL  "
	xSql = xSql & " FROM M_発注基本設定  "
	xSql = xSql & " WHERE 企業CD = " & CLng(aplngKigyoCd)
	xSql = xSql & " AND 店舗CD = " & CLng(aplngTenpoCd)
	xSql = xSql & " ) M_発注基本設定_店舗  "
	xSql = xSql & " ON M_発注基本設定.企業CD = M_発注基本設定_店舗.企業CD  "
	xSql = xSql & "   "
	xSql = xSql & " WHERE M_発注基本設定.企業CD = " & CLng(aplngKigyoCd)
	
	'検索データの取得
	Select Case cfGetSearchData(xSql,apHacchuTourokuTblFlg,false)
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 11
			Call cfCloseDatabase
			Exit Function
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afInsHacchuKeisanShiteiJyokenF(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			apintError = 99
			Call cfCloseDatabase
			Exit Function
		Case SQL_SUCCESS
	End Select
		
	'正常終了
	afGetHacchuKihonSetteiM = True
	
End Function


Function afUpdHacchuryoKeisanSyokuzaiF()
'************************************************************************
'*	関数名		: Function afUpdHacchuryoKeisanSyokuzaiF() 
'*	機能概要	: H_発注量計算食材F データ更新
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xTemp
	Dim xSql
	Dim xIdx
	Dim xKensu		'更新データ数
	Dim xSuryo		'発注量
	Dim xFoodCd		'食材CD
	
	
	afUpdHacchuryoKeisanSyokuzaiF = False
	
On Error Resume Next
		
	'他ユーザ更新チェック
	xSql = ""
	xSql = xSql & "SELECT H_発注量計算食材F.更新日付"
	xSql = xSql & "  FROM H_発注量計算食材F"
	If apintSelBunrui <> "0" Then
		'発注分類CDが検索条件に存在する時
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 食材CD"
		xSql = xSql & "             , 優先順位"
		If left(apintSyokiSelBunrui,1) = "G" Then
			'業態発注分類CDが検索条件		
			xSql = xSql & "          FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               M_店舗"
			xSql = xSql & "            ON M_店舗.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD"
			xSql = xSql & "           AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD" 
			xSql = xSql & "         WHERE M_店舗.企業CD = " & aplngKigyoCd 
			xSql = xSql & "           AND M_店舗.店舗CD = " & aplngTenpoCd
			xSql = xSql & "           AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & apintSelBunrui
		Else
			'発注分類CDが検索条件
			xSql = xSql & "          FROM M_ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
			xSql = xSql & "           AND 店舗CD = " & aplngTenpoCd
			xSql = xSql & "           AND 発注分類CD = " & apintSelBunrui
		End If
		xSql = xSql & "       ) AS WK_ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "    ON H_発注量計算食材F.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	End If
	
	xSql = xSql & " WHERE H_発注量計算食材F.更新日付 > '" & apstrSysDate & "'"
	xSql = xSql & " AND H_発注量計算食材F.条件ID = " & apstrID
	if apintSelShiire <> 0 then
		xSql = xSql & " AND H_発注量計算食材F.仕入先CD = " & apintSelShiire
	end if
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdHacchuryoKeisanSyokuzaiF(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			apintError = 99
			Call cfCloseDatabase
			Exit Function
		Case SQL_SUCCESS
			'他ユーザからの更新有り,更新は不可
			apintError = 4
			Call cfCloseDatabase
			Exit Function
	End Select
	
	xSql = ""
	xSql = xSql & " UPDATE H_発注量計算食材F "
	xSql = xSql & " SET H_発注量計算食材F.訂正後発注数 = WH_発注量計算一時.訂正後発注数 "
	xSql = xSql & " , H_発注量計算食材F.配送ﾊﾟﾀｰﾝCD = WH_発注量計算一時.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & " , H_発注量計算食材F.更新日付 = '" & apstrSysDate & "'"
	xSql = xSql & " , H_発注量計算食材F.ﾕｰｻﾞID = '" & CStr(Session("LogonID")) & "'"
	xSql = xSql & " FROM H_発注量計算食材F "
	xSql = xSql & " INNER JOIN WH_発注量計算一時 "
	xSql = xSql & " ON H_発注量計算食材F.条件ID = WH_発注量計算一時.条件ID "
	xSql = xSql & " AND H_発注量計算食材F.仕入先CD = WH_発注量計算一時.仕入先CD "
	'xSql = xSql & " AND H_発注量計算食材F.配送ﾊﾟﾀｰﾝCD = WH_発注量計算一時.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & " AND H_発注量計算食材F.企業食材CD = WH_発注量計算一時.企業食材CD "
	xSql = xSql & " WHERE WH_発注量計算一時.条件ID = " & apstrID
	xSql = xSql & " AND WH_発注量計算一時.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & " AND WH_発注量計算一時.作成日時 = '" & apstrSysDate & "'"
	
	'Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Debug",SESSION("PROCID"))
				
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afUpdHacchuryoKeisanSyokuzaiF(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
		Call cfCloseDatabase
		Exit Function
	end if
	
	'正常終了
	afUpdHacchuryoKeisanSyokuzaiF = True
	
End Function

Function afInsWK()
'************************************************************************
'*	関数名		: Function afInsWK() 
'*	機能概要	: WH_発注量計算更新 データ登録
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql	
	Dim xIdx
	Dim xIndex
	Dim xlngRecCnt
	Dim xTempTbl()
	Dim xTemp
	
	Dim xRecCnt
	
	afInsWK = False
	
On Error Resume Next
		
	'WH_発注量計算更新ワークを削除する
	xSql = "DELETE FROM WH_発注量計算更新 "
	xSql = xSql & "WHERE (SESSIONID = '" & Session.SessionID & "') AND (作成日時 = '" & apstrSysDate & "') "
	objConn.execute(xSql)
	if err <> 0 then
		apintError = 99
		Call csOutputLogTxt(err.number, "afInsWK(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
		Call cfCloseDatabase
		exit function
	end if

	'M_ｺﾝﾄﾛｰﾙから発注日切替時間取得
	xSql = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_DATA_NONE,SQL_NG
			Call csOutputLogTxt(err.number, "afInsWK(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			apintError = 99
			Call cfCloseDatabase
			Exit Function
		Case SQL_SUCCESS
			agstrKirikaeTime = CStr(xTemp)
	End Select


	'WH_発注量計算一時データ取得処理
	xSql = ""
	xSql = xSql & " SELECT  "
	xSql = xSql & "  WH_発注量計算一時.企業CD "
	xSql = xSql & " ,WH_発注量計算一時.店舗CD "
	xSql = xSql & " ,WH_発注量計算一時.部門CD "
	xSql = xSql & " ,WH_発注量計算一時.仕入先CD "
	xSql = xSql & " ,'' AS 仕入先名称 "
	xSql = xSql & " ,WH_発注量計算一時.配送パターンCD "
	xSql = xSql & " ,'' AS 配送ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & " ,WH_発注量計算一時.企業食材CD "
	xSql = xSql & " ,M_企業食材.企業食材名称 "
	xSql = xSql & " ,'' AS 単位名称 "
	xSql = xSql & " ,WH_発注量計算一時.発注入数 "
	xSql = xSql & " ,WH_発注量計算一時.店舗売価 "
	xSql = xSql & " ,WH_発注量計算一時.予測期間発注予定数 "
	xSql = xSql & " ,WH_発注量計算一時.訂正後発注数 "
	xSql = xSql & " ,'' AS 規格 "
	xSql = xSql & " ,WH_発注量計算一時.発注支援計算方法 "
	xSql = xSql & " ,WH_発注量計算一時.納品回数 "
	xSql = xSql & " ,H_発注量計算構成比F.構成比 "
	xSql = xSql & " ,IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD "
	xSql = xSql & " ,H_発注量計算構成比F.納品日 "
	xSql = xSql & " ,M_大分類.科目CD "
	xSql = xSql & " ,VM_店舗使用食材WK.取扱開始日 "
	xSql = xSql & " ,CASE WHEN VM_店舗使用食材WK.新仕入先開始日 > VM_店舗使用食材WK.新取扱開始日 THEN VM_店舗使用食材WK.新仕入先開始日 ELSE VM_店舗使用食材WK.新取扱開始日 END AS 新取扱開始日 "
	xSql = xSql & " ,VM_店舗使用食材WK.取扱終了日 "
	xSql = xSql & " ,VM_店舗使用食材WK.新取扱終了日 "
	if apHacchuTourokuTblFlg = "0" then
		xSql = xSql & " ,IsNull(CONVERT(VARCHAR,H_発注F.ID),'NEW') AS ID "
	else
		xSql = xSql & " ,IsNull(CONVERT(VARCHAR,H_発注予定F.ID),'NEW') AS ID "
	end if
	
	If apintSelBunrui <> "0" Then
		xSql = xSql & " ,WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
	end if
	xSql = xSql & " FROM WH_発注量計算一時 "
	
	xSql = xSql & " INNER JOIN M_企業食材 "
	xSql = xSql & " ON WH_発注量計算一時.企業CD = M_企業食材.企業CD "
	xSql = xSql & " AND WH_発注量計算一時.企業食材CD = M_企業食材.企業食材CD "
	xSql = xSql & " LEFT JOIN H_発注量計算構成比F "
	xSql = xSql & " ON WH_発注量計算一時.条件ID = H_発注量計算構成比F.条件ID "
	xSql = xSql & " AND WH_発注量計算一時.仕入先CD = H_発注量計算構成比F.仕入先CD   "
	xSql = xSql & " AND WH_発注量計算一時.配送パターンCD = H_発注量計算構成比F.配送パターンCD   "
	xSql = xSql & " LEFT JOIN M_仕入先営業所設定 "
	xSql = xSql & " ON WH_発注量計算一時.企業CD = M_仕入先営業所設定.企業CD "
	xSql = xSql & " AND WH_発注量計算一時.仕入先CD = M_仕入先営業所設定.仕入先CD "
	xSql = xSql & " AND WH_発注量計算一時.店舗CD = M_仕入先営業所設定.店舗CD "
	xSql = xSql & " LEFT JOIN M_大分類 "
	xSql = xSql & " ON M_企業食材.企業CD = M_大分類.企業CD "
	xSql = xSql & " AND M_企業食材.大分類CD = M_大分類.大分類CD "
	
'取扱日取得(始)
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "      SELECT  "
	xSql = xSql & "      VM_企業店舗食材WK.企業CD "
	xSql = xSql & "      , VM_企業店舗食材WK.店舗CD "
	xSql = xSql & "      , VM_企業店舗食材WK.企業食材CD "
	xSql = xSql & "      , VM_企業店舗食材WK.新仕入先開始日 "
	xSql = xSql & "      , M_業者企業食材.業者CD AS 仕入先CD "
	xSql = xSql & "      , M_業者企業食材.業者食材CD "
	xSql = xSql & "      , ISNULL(M_業者企業食材.取扱開始日,'0000/00/00') AS 取扱開始日 "
	xSql = xSql & "      ,CASE WHEN VM_企業店舗食材WK.取扱終了日_発注仕入 > CASE WHEN M_業者企業食材.取扱終了日 > M_業者企業食材.取引終了日 "
	xSql = xSql & "                                                               THEN M_業者企業食材.取引終了日 "
	xSql = xSql & "                                                               ELSE M_業者企業食材.取扱終了日 END  "
	xSql = xSql & "             THEN CASE WHEN M_業者企業食材.取扱終了日 > M_業者企業食材.取引終了日 "
	xSql = xSql & "                       THEN M_業者企業食材.取引終了日 "
	xSql = xSql & "                       ELSE M_業者企業食材.取扱終了日 END "
	xSql = xSql & "             ELSE VM_企業店舗食材WK.取扱終了日_発注仕入 "
	xSql = xSql & "         END AS 取扱終了日 "
	xSql = xSql & "      , ISNULL(新M_業者企業食材.取扱開始日,'0000/00/00') AS 新取扱開始日 "
	xSql = xSql & "      , CASE WHEN VM_企業店舗食材WK.取扱終了日_発注仕入 > CASE WHEN 新M_業者企業食材.取扱終了日 > 新M_業者企業食材.取引終了日 "
	xSql = xSql & "                                                               THEN 新M_業者企業食材.取引終了日 "
	xSql = xSql & "                                                               ELSE 新M_業者企業食材.取扱終了日 END  "
	xSql = xSql & "             THEN CASE WHEN 新M_業者企業食材.取扱終了日 > 新M_業者企業食材.取引終了日 "
	xSql = xSql & "                       THEN 新M_業者企業食材.取引終了日 "
	xSql = xSql & "                       ELSE 新M_業者企業食材.取扱終了日 END "
	xSql = xSql & "             ELSE VM_企業店舗食材WK.取扱終了日_発注仕入 "
	xSql = xSql & "         END AS 新取扱終了日 "	
	xSql = xSql & " 	FROM "
	xSql = xSql & " (SELECT M_店舗.企業CD "
	xSql = xSql & "              , M_店舗.店舗CD "
	xSql = xSql & "              , M_店舗.業態CD "
	xSql = xSql & "              , M_店舗.FC区分 "
	xSql = xSql & "              , M_企業食材.企業食材CD "
	xSql = xSql & "              , IsNull(M_食材店舗単価.新仕入先開始日, IsNull(M_食材地区単価.新仕入先開始日, M_企業食材.新仕入先開始日)) AS 新仕入先開始日 "
	xSql = xSql & "              , IsNull(M_食材店舗単価.旧食材ID, IsNull(M_食材地区単価.旧食材ID, M_企業食材.旧食材ID)) AS 旧食材ID "
	xSql = xSql & "              , IsNull(M_食材店舗単価.新食材ID, IsNull(M_食材地区単価.新食材ID, M_企業食材.新食材ID)) AS 新食材ID "
	xSql = xSql & "              , M_企業食材.大分類CD "
	xSql = xSql & "              , M_企業食材.中分類CD "
	xSql = xSql & "              , M_企業食材.配送区分 "
	xSql = xSql & "              , IsNull(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') 取扱終了日_発注仕入 "
	xSql = xSql & "           FROM M_企業 "
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_店舗 "
	xSql = xSql & "             ON M_企業.企業CD = M_店舗.企業CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_配送店舗設定 "
	xSql = xSql & "             ON M_企業.企業CD = M_配送店舗設定.企業CD "
	xSql = xSql & "            AND M_店舗.店舗CD = M_配送店舗設定.店舗CD "
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_企業食材 "
	xSql = xSql & "             ON M_企業.企業CD = M_企業食材.企業CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_食材地区単価 "
	xSql = xSql & "             ON M_企業.企業CD = M_食材地区単価.企業CD "
	xSql = xSql & "            AND M_店舗.地区CD = M_食材地区単価.地区CD "
	xSql = xSql & "            AND M_企業食材.企業食材CD = M_食材地区単価.企業食材CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_食材店舗単価 "
	xSql = xSql & "             ON M_企業.企業CD=M_食材店舗単価.企業CD "
	xSql = xSql & "            AND M_店舗.店舗CD=M_食材店舗単価.店舗CD "
	xSql = xSql & "            AND M_企業食材.企業食材CD=M_食材店舗単価.企業食材CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_店舗別食材終了日設定 "
	xSql = xSql & "             ON M_企業.企業CD = M_店舗別食材終了日設定.企業CD "
	xSql = xSql & "            AND M_店舗.店舗CD = M_店舗別食材終了日設定.店舗CD "
	xSql = xSql & "            AND M_企業食材.企業食材CD = M_店舗別食材終了日設定.企業食材CD "
	xSql = xSql & "        ) AS VM_企業店舗食材WK       "
	xSql = xSql & " LEFT JOIN  "
	xSql = xSql & "        (SELECT M_業者企業食材.* "
	xSql = xSql & "              , M_店舗仕入先選択.店舗CD "
	xSql = xSql & "              , M_店舗仕入先選択.自動検品区分 "
	xSql = xSql & "              , IsNull(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 取引終了日 "
	xSql = xSql & "           FROM M_業者企業食材 "
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_店舗仕入先選択 "
	xSql = xSql & "             ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD "
	xSql = xSql & "            AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
	xSql = xSql & "        ) M_業者企業食材 "
	xSql = xSql & "     ON VM_企業店舗食材WK.企業CD = M_業者企業食材.企業CD "
	xSql = xSql & "    AND VM_企業店舗食材WK.旧食材ID  = M_業者企業食材.食材ID "
	xSql = xSql & "    AND VM_企業店舗食材WK.店舗CD = M_業者企業食材.店舗CD "
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "        (SELECT M_業者企業食材.* "
	xSql = xSql & "              , M_店舗仕入先選択.店舗CD "
	xSql = xSql & "              , M_店舗仕入先選択.自動検品区分 "
	xSql = xSql & "              , IsNull(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 取引終了日 "
	xSql = xSql & "           FROM M_業者企業食材 "
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_店舗仕入先選択 "
	xSql = xSql & "             ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD  "
	xSql = xSql & "            AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
	xSql = xSql & "        ) 新M_業者企業食材 "
	xSql = xSql & "     ON VM_企業店舗食材WK.企業CD = 新M_業者企業食材.企業CD "
	xSql = xSql & "    AND VM_企業店舗食材WK.新食材ID = 新M_業者企業食材.食材ID "
	xSql = xSql & "    AND VM_企業店舗食材WK.店舗CD = 新M_業者企業食材.店舗CD "
	xSql = xSql & "    AND IsNull(VM_企業店舗食材WK.新食材ID, 0) <> 0 "
	xSql = xSql & "   ) VM_店舗使用食材WK      "
	xSql = xSql & " ON WH_発注量計算一時.企業CD = VM_店舗使用食材WK.企業CD "
	xSql = xSql & " AND WH_発注量計算一時.店舗CD = VM_店舗使用食材WK.店舗CD "
	xSql = xSql & " AND WH_発注量計算一時.企業食材CD = VM_店舗使用食材WK.企業食材CD "
'取扱日取得(終)

	if apHacchuTourokuTblFlg = "0" then
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,仕入先CD,納品日,企業食材CD,科目CD,ID FROM H_発注F WHERE H_発注F.発注締フラグ = 0) H_発注F"
		xSql = xSql & " ON H_発注F.企業CD = WH_発注量計算一時.企業CD "
		xSql = xSql & " AND H_発注F.店舗CD = WH_発注量計算一時.店舗CD "
		xSql = xSql & " AND H_発注F.部門CD = WH_発注量計算一時.部門CD "
		xSql = xSql & " AND H_発注F.仕入先CD = H_発注量計算構成比F.仕入先CD "
		xSql = xSql & " AND H_発注F.納品日 = H_発注量計算構成比F.納品日 "
		xSql = xSql & " AND H_発注F.企業食材CD = WH_発注量計算一時.企業食材CD "
		xSql = xSql & " AND ((H_発注F.科目CD = 0) OR (H_発注F.科目CD = M_大分類.科目CD)) "
	else
		xSql = xSql & " LEFT JOIN H_発注予定F"
		xSql = xSql & " ON H_発注予定F.企業CD = WH_発注量計算一時.企業CD "
		xSql = xSql & " AND H_発注予定F.店舗CD = WH_発注量計算一時.店舗CD "
		xSql = xSql & " AND H_発注予定F.部門CD = WH_発注量計算一時.部門CD "
		xSql = xSql & " AND H_発注予定F.納品日 = H_発注量計算構成比F.納品日 "
		xSql = xSql & " AND H_発注予定F.企業食材CD = WH_発注量計算一時.企業食材CD "
		xSql = xSql & " AND ((H_発注予定F.科目CD = 0) OR (H_発注予定F.科目CD = M_大分類.科目CD)) "
	end if

	If apintSelBunrui <> "0" Then
		'発注分類CDが検索条件に存在する時
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 食材CD"
		xSql = xSql & "             , 優先順位"
		If left(apintSyokiSelBunrui,1) = "G" Then
			'業態発注分類CDが検索条件		
			xSql = xSql & "          FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               M_店舗"
			xSql = xSql & "            ON M_店舗.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD"
			xSql = xSql & "           AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD" 
			xSql = xSql & "         WHERE M_店舗.企業CD = " & aplngKigyoCd 
			xSql = xSql & "           AND M_店舗.店舗CD = " & aplngTenpoCd
			xSql = xSql & "           AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & apintSelBunrui
		Else
			'発注分類CDが検索条件
			xSql = xSql & "          FROM M_ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
			xSql = xSql & "           AND 店舗CD = " & aplngTenpoCd
			xSql = xSql & "           AND 発注分類CD = " & apintSelBunrui
		End If
		xSql = xSql & "       ) AS WK_ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "    ON WH_発注量計算一時.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	End If
	
	xSql = xSql & " WHERE "
	xSql = xSql & " WH_発注量計算一時.条件ID = " & apstrID
	xSql = xSql & " AND WH_発注量計算一時.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & " AND WH_発注量計算一時.作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " AND VM_店舗使用食材WK.企業CD IS NOT NULL "
	if apintSelShiire <> 0 then
		xSql = xSql & " AND WH_発注量計算一時.仕入先CD = " & apintSelShiire
	end if
	
'↓ ORDER BY ↓
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       WH_発注量計算一時.仕入先CD"
	xSql = xSql & "     , WH_発注量計算一時.配送パターンCD"
	xSql = xSql & "     , M_企業食材.大分類CD"
	xSql = xSql & "     , M_企業食材.中分類CD"
	xSql = xSql & "     , M_企業食材.企業食材CD"
	xSql = xSql & "     , H_発注量計算構成比F.納品日"
	
	
	'Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Debug",SESSION("PROCID"))
			
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xlngRecCnt,xTempTbl,False)
	'Select Case apstrHyojiResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 90
			Call cfCloseDatabase
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsWK(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			apintError = 99
			Call cfCloseDatabase
			Exit Function
	End Select
		
	
	Dim xSyokuzaiCd
	Dim xNouhinbiCnt
	Dim xSumSuryo
	Dim xSuryo
	Dim xKingaku
	Dim xErrorChkFlg
	Dim xErrorSyokuzaiKingakuKetaFlg	'エラーがあった食材を true とし、それ以降のエラーで配列に入れない
	Dim xErrorSyokuzaiMinusFlg			'エラーがあった食材を true とし、それ以降のエラーで配列に入れない
	Dim xKonTourokuHacchuSu
	Dim xNextxIdx
	
	xSyokuzaiCd = ""
	
	'--------
	'食材の取扱チェック
	'数量のマイナスチェック
	'金額の桁数チェック
	'--------
	apErrCnt = 0
	xErrorChkFlg = false

	'食材ループ
	for xIdx = 0 to ubound(xTempTbl,2)
		if ((cstr(xTempTbl(G_CON_NOUHINBI,xIdx)) >= cstr(xTempTbl(G_CON_TORIATUKAIKAISI,xIdx)) and cstr(xTempTbl(G_CON_NOUHINBI,xIdx)) <= cstr(xTempTbl(G_CON_TORIATUKAISYURYOBI,xIdx))) or (cstr(xTempTbl(G_CON_NOUHINBI,xIdx)) >= cstr(xTempTbl(G_CON_SINTORIATUKAIKAISI,xIdx)) and cstr(xTempTbl(G_CON_NOUHINBI,xIdx)) <= cstr(xTempTbl(G_CON_SINTORIATUKAISYURYOBI,xIdx))))  then
		'「取扱開始日 <= 納品日 <= 取扱終了日 の場合処理を行う」
			'納品日>=取扱開始日 かつ 納品日<=取扱終了日
			'  または
			'納品日>=新取扱開始日 かつ 納品日<=新取扱終了日
			if cstr(xSyokuzaiCd) <> cstr(xTempTbl(G_CON_KIGYOSYOKUZAICD,xIdx)) then
			'食材CDブレイク時
				xNouhinbiCnt = 1
				xSumSuryo = 0
				xErrorSyokuzaiKingakuKetaFlg = false
				xErrorSyokuzaiMinusFlg = false
			else			
				xNouhinbiCnt = xNouhinbiCnt + 1
			end if
						
			if ccur(xTempTbl(G_CON_HSU,xIdx)) < 0 then
				'数量がマイナスチェック(通常はないが異常値としてあるかも)
				if xErrorSyokuzaiMinusFlg = false then
				redim preserve apstrErrorTbl(3,apErrCnt)
					apstrErrorTbl(0,apErrCnt) = 1	'エラーフラグ 1:マイナス 2:金額桁数オーバー
					apstrErrorTbl(1,apErrCnt) = cstr(xTempTbl(G_CON_KIGYOSYOKUZAICD,xIdx))			 	'食材CD
					apstrErrorTbl(2,apErrCnt) = cstr(xTempTbl(G_CON_KIGYOSYOKUZAINM,xIdx))				'食材名
					apstrErrorTbl(3,apErrCnt) = ccur(xTempTbl(G_CON_HSU,xIdx))							'数量
					apErrCnt=apErrCnt+1
					xErrorChkFlg = true
					xErrorSyokuzaiMinusFlg = true
				end if
			else
				if cint(xNouhinbiCnt) = cint(xTempTbl(16,xIdx)) then
				'最終納品日
					'発注数 - xSumSuryo
					if xTempTbl(G_CON_HSU,xIdx) <= xSumSuryo then
					'発注量超えた場合は 0 とする
						xSuryo = 0
						xKingaku = 0
					else
						xSuryo = xTempTbl(G_CON_HSU,xIdx) - xSumSuryo
						'金額 = 数量 * 店舗売価 * 発注入数
						xKingaku = CCur(xSuryo) * CCur(xTempTbl(G_CON_TENPOBAIKA,xIdx)) * CCur(xTempTbl(G_CON_H_IRISU,xIdx))					'金額桁数チェック
						'金額桁数チェック
						if xKingaku > 9999999 then
							'金額桁数オーバー
							if xErrorSyokuzaiKingakuKetaFlg = false then
								redim preserve apstrErrorTbl(3,apErrCnt)
								apstrErrorTbl(0,apErrCnt) = 2	'エラーフラグ 1:マイナス 2:金額桁数オーバー
								apstrErrorTbl(1,apErrCnt) = cstr(xTempTbl(G_CON_KIGYOSYOKUZAICD,xIdx))			 	'食材CD
								apstrErrorTbl(2,apErrCnt) = cstr(xTempTbl(G_CON_KIGYOSYOKUZAINM,xIdx))				'食材名
								apstrErrorTbl(3,apErrCnt) = xKingaku												'金額
								apErrCnt=apErrCnt+1
								xErrorChkFlg = true
								xErrorSyokuzaiKingakuKetaFlg = true
							end if
						end if

					end if
				else				
					'発注数 - xSumSuryo			
					if xTempTbl(G_CON_HSU,xIdx) <= xSumSuryo then
					'発注量超えた場合は 0 とする
						xSuryo = 0
						xKingaku = 0
					else					
						'今回登録発注数
						xKonTourokuHacchuSu = cfRoundNumberFormat(0,(CCur(xTempTbl(G_CON_HSU,xIdx)) * CCur(xTempTbl(17,xIdx))))
						'次のインデックス
						xNextxIdx = xIdx + 1
						'予測期間内の納品日より前に取扱終了日がきてしまう場合は、取扱最終納品日に残りの予測数をプラスする	
						if cstr(xTempTbl(G_CON_KIGYOSYOKUZAICD,(xNextxIdx))) = cstr(xTempTbl(G_CON_KIGYOSYOKUZAICD,xIdx)) then
						'次の食材CDも同じ食材CDの場合
							if ((cstr(xTempTbl(G_CON_NOUHINBI,xNextxIdx)) >= cstr(xTempTbl(G_CON_TORIATUKAIKAISI,xIdx)) and cstr(xTempTbl(G_CON_NOUHINBI,xNextxIdx)) <= cstr(xTempTbl(G_CON_TORIATUKAISYURYOBI,xIdx))) or (cstr(xTempTbl(G_CON_NOUHINBI,xNextxIdx)) >= cstr(xTempTbl(G_CON_SINTORIATUKAIKAISI,xIdx)) and cstr(xTempTbl(G_CON_NOUHINBI,xNextxIdx)) <= cstr(xTempTbl(G_CON_SINTORIATUKAISYURYOBI,xIdx))))  then
							'次の納品日が取扱範囲内の場合、通常処理
								if xTempTbl(G_CON_HSU,xIdx) <= (xSumSuryo + xKonTourokuHacchuSu) then
								'今回登録分を足して発注量超える場合は 訂正発注数 - 合計(xSumSuryo) とする
									xSuryo = xTempTbl(G_CON_HSU,xIdx) - xSumSuryo
								else
									'(発注数 * 構成比)切り上げ
									xSuryo = xKonTourokuHacchuSu
								end if
							else
							'次の納品日が 取扱終了日 または 新取扱終了日 を超える場合は、取扱最終納品日に残りの予測数をプラスする
								xSuryo = xTempTbl(G_CON_HSU,xIdx) - xSumSuryo
							end if
						else
							'(発注数 * 構成比)切り上げ
							xSuryo = xKonTourokuHacchuSu
						end if
						
						'金額 = 数量 * 店舗売価 * 発注入数
						xKingaku = CCur(xSuryo) * CCur(xTempTbl(G_CON_TENPOBAIKA,xIdx)) * CCur(xTempTbl(G_CON_H_IRISU,xIdx))
						if xKingaku > 9999999 then
							'金額桁数オーバー
							if xErrorSyokuzaiKingakuKetaFlg = false then
								redim preserve apstrErrorTbl(3,apErrCnt)
								apstrErrorTbl(0,apErrCnt) = 2	'エラーフラグ 1:マイナス 2:金額桁数オーバー
								apstrErrorTbl(1,apErrCnt) = cstr(xTempTbl(G_CON_KIGYOSYOKUZAICD,xIdx))			 	'食材CD
								apstrErrorTbl(2,apErrCnt) = cstr(xTempTbl(G_CON_KIGYOSYOKUZAINM,xIdx))				'食材名
								apstrErrorTbl(3,apErrCnt) = xKingaku												'金額
								apErrCnt=apErrCnt+1
								xErrorChkFlg = true
								xErrorSyokuzaiKingakuKetaFlg = true
							end if
						end if				
					end if
				end if	
			end if
		else
		'納品日 が(食材の)取扱可能でない場合は、発注数量 0 で登録	
			if cstr(xSyokuzaiCd) <> cstr(xTempTbl(G_CON_KIGYOSYOKUZAICD,xIdx)) then
			'食材CDブレイク時
				xNouhinbiCnt = 1
				xSumSuryo = 0
				xErrorSyokuzaiKingakuKetaFlg = false
				xErrorSyokuzaiMinusFlg = false
			else			
				xNouhinbiCnt = xNouhinbiCnt + 1
			end if
			xSuryo = 0
			xKingaku = 0
		end if
		
		if xErrorSyokuzaiMinusFlg = false and xErrorSyokuzaiKingakuKetaFlg = false then
			'WH_発注量計算更新にデータ挿入
			xSql = ""
			xSql = xSql & " INSERT INTO WH_発注量計算更新 "
			xSql = xSql & " (SESSIONID "
			xSql = xSql & " ,作成日時 "
			xSql = xSql & " ,条件ID "
			xSql = xSql & " ,企業CD "
			xSql = xSql & " ,店舗CD "
			xSql = xSql & " ,部門CD "
			xSql = xSql & " ,仕入先CD "
			xSql = xSql & " ,営業所CD "
			xSql = xSql & " ,発注日 "
			xSql = xSql & " ,納品日 "
			xSql = xSql & " ,科目CD "
			xSql = xSql & " ,企業食材CD "
			xSql = xSql & " ,発注数量 "
			xSql = xSql & " ,発注金額 "
			xSql = xSql & " ,配送パターンCD "
			xSql = xSql & " ,ID "
			xSql = xSql & " ,ﾕｰｻﾞID "
			xSql = xSql & " ,更新日付) "
			xSql = xSql & " VALUES "
			xSql = xSql & " ( '" & Session.SessionID & "'"
			xSql = xSql & "  ,'" & apstrSysDate & "'"
			xSql = xSql & "  ," & apstrID
			xSql = xSql & "  ," & Session("wk_ComCd")
			xSql = xSql & "  ," & aplngTenpoCd
			xSql = xSql & "  ," & xTempTbl(G_CON_BUMONCD,xIdx)
			xSql = xSql & "  ," & xTempTbl(G_CON_SHIIRECD,xIdx)
			xSql = xSql & "  ," & xTempTbl(18,xIdx)
			'発注日
			if apHacchuTourokuTblFlg = "0" then
				xSql = xSql & "  ,'" & left(apstrSysDate,10) & "'"
			else
				xSql = xSql & "  ,''"
			end if
			xSql = xSql & "  ,'" & xTempTbl(19,xIdx) & "'"
			xSql = xSql & "  ," & xTempTbl(20,xIdx)
			xSql = xSql & "  ,'" & xTempTbl(G_CON_KIGYOSYOKUZAICD,xIdx) & "'"
			xSql = xSql & "  ," & xSuryo
			xSql = xSql & "  ," & xKingaku
			xSql = xSql & "  ," & xTempTbl(G_CON_HAISOCD,xIdx)
			xSql = xSql & "  ,'" & xTempTbl(25,xIdx) & "'"
			xSql = xSql & "  ,'" & CStr(Session("LogonID")) & "'"
			xSql = xSql & "  ,'" & apstrSysDate & "'"
			xSql = xSql & " ) "
	
			'Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Debug",SESSION("PROCID"))
						
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintError = 99
				Call csOutputLogTxt(err.number, "afInsWK(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
				Call cfCloseDatabase
				Exit Function
			End If
			
		end if
			
		'数量積み上げ
		xSumSuryo = xSumSuryo + xSuryo
		'ブレイク用食材CDセット
		xSyokuzaiCd = xTempTbl(G_CON_KIGYOSYOKUZAICD,xIdx)
		
	next
	
	'チェックに引っかかった場合は、処理を終える
	if xErrorChkFlg = true then
		apintError = 12
		Call cfCloseDatabase
		Exit Function	
	end if
	
	'正常終了
	afInsWK = True
	
End Function

Function afInsHacchuData()
'************************************************************************
'*	関数名		: Function afInsHacchuData() 
'*	機能概要	: 発注データ登録
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xRecCnt
	
	Dim xIdx
	Dim xlngRecCnt
	Dim xUpdShiire()
	Dim xToDay
	Dim xRow
	Dim xTemp
	Dim xWkData()
	Dim xUpdIdx
	
	afInsHacchuData = False
	
On Error Resume Next
		
	'仕入先、配送パターン取得
	'H_発注量計算食材Fデータ取得処理
	xSql = ""
	xSql = xSql & " SELECT  "
	xSql = xSql & "  WH_発注量計算更新.納品日 "
	xSql = xSql & " ,WH_発注量計算更新.仕入先CD "
	xSql = xSql & " ,M_企業仕入先.仕入先略称 "
	xSql = xSql & " ,WH_発注量計算更新.配送パターンCD "
	xSql = xSql & " ,WH_発注量計算更新.営業所CD "
	xSql = xSql & " ,M_仕入先配送パターン.配送パターン名称 "
	
	xSql = xSql & " FROM WH_発注量計算更新 "
	xSql = xSql & " LEFT JOIN M_企業仕入先 "
	xSql = xSql & "  ON WH_発注量計算更新.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & "  AND WH_発注量計算更新.仕入先CD = M_企業仕入先.仕入先CD "
	xSql = xSql & " LEFT JOIN M_仕入先配送パターン "
	xSql = xSql & "  ON WH_発注量計算更新.企業CD = M_仕入先配送パターン.企業CD "
	xSql = xSql & "  AND WH_発注量計算更新.仕入先CD =M_仕入先配送パターン.仕入先CD "
	xSql = xSql & "  AND WH_発注量計算更新.配送パターンCD =M_仕入先配送パターン.配送パターンCD "
	xSql = xSql & " WHERE WH_発注量計算更新.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "  AND WH_発注量計算更新.作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "  AND WH_発注量計算更新.条件ID = " & apstrID
	
	xSql = xSql & " GROUP BY"
	xSql = xSql & "  WH_発注量計算更新.納品日 "
	xSql = xSql & " ,WH_発注量計算更新.仕入先CD "
	xSql = xSql & " ,M_企業仕入先.仕入先略称 "
	xSql = xSql & " ,WH_発注量計算更新.配送パターンCD "
	xSql = xSql & " ,WH_発注量計算更新.営業所CD "
	xSql = xSql & " ,M_仕入先配送パターン.配送パターン名称 "
	
'↓ ORDER BY ↓
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       WH_発注量計算更新.仕入先CD"
	xSql = xSql & "     , WH_発注量計算更新.配送パターンCD"
	xSql = xSql & "     , WH_発注量計算更新.納品日"
	
	
	'Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Debug",SESSION("PROCID"))
			
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xlngRecCnt,xUpdShiire,False)
	'Select Case apstrHyojiResult
		Case SQL_DATA_NONE,SQL_DATA_DEL,SQL_NG
			Call csOutputLogTxt(err.number, "afInsHacchuData(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			apintError = 99
			Exit Function
	End Select
			
	'他ﾕｰｻﾞからの更新ﾁｪｯｸ
	if apHacchuTourokuTblFlg = "0" then
		xSql = ""
		xSql = xSql & " SELECT TOP 1 締日時 FROM H_発注F "
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & " (SELECT  "
		xSql = xSql & " 'X'  "
		xSql = xSql & " FROM "
		xSql = xSql & " (SELECT * FROM  WH_発注量計算更新 "
		xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "  AND 作成日時 = '" & apstrSysDate & "' "
		xSql = xSql & " ) WH_発注量計算更新 "
		xSql = xSql & "   "
		xSql = xSql & " WHERE "
		xSql = xSql & " H_発注F.企業CD = WH_発注量計算更新.企業CD "
		xSql = xSql & " AND H_発注F.店舗CD = WH_発注量計算更新.店舗CD "
		xSql = xSql & " AND H_発注F.部門CD = WH_発注量計算更新.部門CD "
		xSql = xSql & " AND H_発注F.納品日 = WH_発注量計算更新.納品日 "
		xSql = xSql & " AND H_発注F.企業食材CD = WH_発注量計算更新.企業食材CD "
		xSql = xSql & " ) "
		xSql = xSql & " and 更新日付>'" & apstrSysDate & "' "
		select case cfGetSearchData(xSql,xTemp,false)
		case SQL_SUCCESS
			'他ユーザからの更新有り,更新は不可
			apintError = 4
			Call cfCloseDatabase
			exit function
		case SQL_NG
			apintError = 99
			Call csOutputLogTxt(err.number, "afInsHacchuData(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			Call cfCloseDatabase
			exit function
		end select
	else
		'発注予定F
		xSql = ""
		xSql = xSql & "SELECT H_発注予定F.更新日付"
		xSql = xSql & "  FROM H_発注予定F"
		xSql = xSql & "  INNER JOIN WH_発注量計算更新"
		xSql = xSql & "  ON CONVERT(varchar,H_発注予定F.ID) = WH_発注量計算更新.ID "
		xSql = xSql & " WHERE H_発注予定F.更新日付 > '" & apstrSysDate & "'"
		'SQL実行
		Select Case cfGetSearchData(xSql, xTemp, False)
			Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsHacchuData(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
				apintError = 99
				Call cfCloseDatabase
				Exit Function
			Case SQL_SUCCESS
				'他ユーザからの更新有り,更新は不可
				apintError = 4
				Call cfCloseDatabase
				Exit Function
		End Select
	end if
	
	'発注締めの現在の日にちを取得
	if cstr(agstrKirikaeTime) >= cstr(mid(agstrChkTime,12,5)) then
		xToDay = left(dateadd("d",-1,agstrChkTime),10)
	else
		'システム日付
		xToDay = left(agstrChkTime,10)
	end if
	
		
	Dim xUpdCount
	Dim xShimeFlg
	Dim xUpdDate
	Dim xChkTime
	Dim xChkTimeHattyubi
	Dim xCommitFlag
	
	'変数初期化
	apErrCnt=0
	xUpdCount = 0
	
	'仕入先(営業所、配送部門)単位での更新
	for xRow=0 to ubound(xUpdShiire,2)
		xUpdDate = FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss")	'更新日付
		xShimeFlg = false	'初期化
		
		'発注締時間(通常)の取得
		xTemp=""
		'通常ﾁｪｯｸ(当日納品区分=0)
		if not(cfGetShiireShime(aplngKigyoCd,aplngTenpoCd,xUpdShiire(1,xRow),xUpdShiire(4,xRow),xToDay,0,xUpdShiire(3,xRow),xTemp)) then exit function
		
		if xTemp<>"" then
			'締時間またぎﾁｪｯｸ
			if cstr(xTemp) < cstr(mid(agstrChkTime,12,5)) then
				xChkTime = Format(dateadd("d",1,agstrChkTime),"yyyy/mm/dd") & " " & xTemp
			else
				xChkTime = Format(agstrChkTime,"yyyy/mm/dd") & " " & xTemp
			end if
			if xChkTime > agstrChkTime and xChkTime <= xUpdDate then
				redim preserve apstrHyojiTbl(3,apErrCnt)
				apstrHyojiTbl(0,apErrCnt) = xUpdShiire(1,xRow) & "：" & xUpdShiire(2,xRow)	'仕入先名
				apstrHyojiTbl(1,apErrCnt) = xUpdShiire(0,xRow)	'納品日
				if clng(xUpdShiire(3,xRow)) = 0 then			'配送ﾊﾟﾀｰﾝCD
					apstrHyojiTbl(2,apErrCnt) = "基本配送"		'配送ﾊﾟﾀｰﾝ
				else
					apstrHyojiTbl(2,apErrCnt) = xUpdShiire(5,xRow)	'配送ﾊﾟﾀｰﾝ
				end if
				apstrHyojiTbl(3,apErrCnt) = right(xChkTime,5)	'締時間
				apErrCnt=apErrCnt+1
				xShimeFlg = true
			end if
		end if
		
		If xShimeFlg = False Then
		'締時間またぎﾁｪｯｸにひっかかった場合は処理は行わない
		
			'納品日より発注日を抽出し、
			'発注可能かチェック
			'締時間取得(日付込)　引数(企業,店舗,仕入先,営業所,納品日,当日納品区分,配送ﾊﾟﾀｰﾝCD) 戻値(発注日+締時間)
			if not(cfGetShiireHattyuDay(aplngKigyoCd,aplngTenpoCd,xUpdShiire(1,xRow),xUpdShiire(4,xRow),xUpdShiire(0,xRow),0,xUpdShiire(3,xRow),xChkTimeHattyubi)) then 
				apintError = 99
				exit function
			end if
		
			'締時間ﾁｪｯｸ
			if xUpdDate >= xChkTimeHattyubi then			
				redim preserve apstrHyojiTbl(3,apErrCnt)
				apstrHyojiTbl(0,apErrCnt) = xUpdShiire(1,xRow) & "：" & xUpdShiire(2,xRow)	'仕入先名
				apstrHyojiTbl(1,apErrCnt) = xUpdShiire(0,xRow)	'納品日
				if clng(xUpdShiire(3,xRow)) = 0 then			'配送ﾊﾟﾀｰﾝCD
					apstrHyojiTbl(2,apErrCnt) = "基本配送"		'配送ﾊﾟﾀｰﾝ
				else
					apstrHyojiTbl(2,apErrCnt) = xUpdShiire(5,xRow)	'配送ﾊﾟﾀｰﾝ
				end if
				apstrHyojiTbl(3,apErrCnt) = right(xChkTime,5)	'締時間
				apErrCnt=apErrCnt+1
				xShimeFlg = true
			end if
		end if
		
		
		If xShimeFlg = False Then
			'WKからﾃﾞｰﾀ取得
			xSql = ""
			xSql = xSql & " SELECT  "
			xSql = xSql & "  WH_発注量計算更新.企業CD "
			xSql = xSql & " ,WH_発注量計算更新.店舗CD "
			xSql = xSql & " ,WH_発注量計算更新.部門CD "
			xSql = xSql & " ,WH_発注量計算更新.仕入先CD "
			xSql = xSql & " ,WH_発注量計算更新.営業所CD "
			xSql = xSql & " ,WH_発注量計算更新.発注日 "
			xSql = xSql & " ,WH_発注量計算更新.納品日 "
			xSql = xSql & " ,WH_発注量計算更新.科目CD "
			xSql = xSql & " ,WH_発注量計算更新.企業食材CD "
			xSql = xSql & " ,WH_発注量計算更新.発注数量 "
			xSql = xSql & " ,WH_発注量計算更新.発注金額 "
			xSql = xSql & " ,WH_発注量計算更新.配送パターンCD "
			xSql = xSql & " ,WH_発注量計算更新.ID "
			
			xSql = xSql & " FROM WH_発注量計算更新 "
			xSql = xSql & " WHERE WH_発注量計算更新.SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "  AND WH_発注量計算更新.作成日時 = '" & apstrSysDate & "'"
			xSql = xSql & "  AND WH_発注量計算更新.条件ID = " & apstrID
			xSql = xSql & "  AND WH_発注量計算更新.納品日 = '" & xUpdShiire(0,xRow) & "'"
			xSql = xSql & "  AND WH_発注量計算更新.仕入先CD = " & xUpdShiire(1,xRow)
			xSql = xSql & "  AND WH_発注量計算更新.配送パターンCD = " & xUpdShiire(3,xRow)
			xSql = xSql & "  AND WH_発注量計算更新.営業所CD = " & xUpdShiire(4,xRow)
			
		'↓ ORDER BY ↓
			xSql = xSql & " ORDER BY"
			xSql = xSql & "     WH_発注量計算更新.企業食材CD"
			
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xTemp, xWkData, False)	
				Case SQL_SUCCESS
					'***** ﾄﾗﾝｻﾞｸｼｮﾝ開始 *****
					objConn.BeginTrans
					xCommitFlag = False
					For xUpdIdx = 0 To UBound(xWkData,2)
						if apHacchuTourokuTblFlg = "0" then
							'H_発注F登録
							if Not afInsHacchuF(xWkData,xUpdIdx,xUpdDate,xUpdCount,xCommitFlag) then
								exit function
							end if
						else
							'H_発注予定F登録
							If Not afInsHacchuYoteiF(xWkData,xUpdIdx,xUpdDate,xUpdCount,xCommitFlag) Then
								Exit Function
							End If
						end if
					next
												
					'***** ｺﾐｯﾄ *****
					objConn.CommitTrans
					'操作ログ出力(コミット)
					If xCommitFlag Then
						Call csPutUserActionLog(SESSION("PROCID"), "コミット")
					End If
					
				Case SQL_NG
					apintError = 99
					Call csOutputLogTxt(err.number, "afInsHacchuData(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
					Exit Function
					
			End Select
			
		End If
	Next
	
	'◆◆◆◆◆◆◆操作ログ出力(更新完了)◆◆◆◆◆◆◆
	Call asPutUserActionLog_Update_End(xUpdCount)

	'正常終了
	afInsHacchuData = True
	
End Function

Function afInsHacchuF(byval xWkData, byval xUpdIdx,byval xUpdDate, byref xUpdCount, byref xCommitFlag)
'************************************************************************
'*	関数名		: Function afInsHacchuF() 
'*	機能概要	: H_発注F データ登録
'*	引数		: xWkData ワークデータ xUpdIdx ワークデータのループインデックス
'*	    		: xUpdDate 更新日付
'*	    		: xUpdCount 更新カウント  xCommitFlag コミットフラグ
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xRecCnt
	
	afInsHacchuF = false
	
	on error resume next
							
	If xWkData(12,xUpdIdx) = "NEW" Then
		if xWkData(9,xUpdIdx) <> 0 then
		'発注数量 が 0の場合は データ作成しない
		'INSERT
			xSql = ""
			xSql = xSql & " INSERT INTO H_発注F "
			xSql = xSql & " (企業CD "
			xSql = xSql & " ,店舗CD "
			xSql = xSql & " ,部門CD "
			xSql = xSql & " ,仕入先CD "
			xSql = xSql & " ,営業所CD "
			xSql = xSql & " ,発注日 "
			xSql = xSql & " ,納品日 "
			xSql = xSql & " ,科目CD "	'0が入る
			xSql = xSql & " ,企業食材CD "
			xSql = xSql & " ,発注数量 "
			xSql = xSql & " ,発注金額 "
			xSql = xSql & " ,摘要CD "
			xSql = xSql & " ,摘要文言 "
			xSql = xSql & " ,ﾕｰｻﾞID "
			xSql = xSql & " ,更新日付) "
			xSql = xSql & " VALUES ( "
			xSql = xSql & xWkData(0,xUpdIdx)
			xSql = xSql & "," & xWkData(1,xUpdIdx)
			xSql = xSql & "," & xWkData(2,xUpdIdx)
			xSql = xSql & "," & xWkData(3,xUpdIdx)
			xSql = xSql & "," & xWkData(4,xUpdIdx)
			xSql = xSql & ",'" & xWkData(5,xUpdIdx) & "'"
			xSql = xSql & ",'" & xWkData(6,xUpdIdx) & "'"
			xSql = xSql & ",0" '科目CD
			xSql = xSql & ",'" & xWkData(8,xUpdIdx) & "'"
			xSql = xSql & "," & xWkData(9,xUpdIdx)
			xSql = xSql & "," & xWkData(10,xUpdIdx)
			xSql = xSql & ",0 "
			xSql = xSql & ",'' "
			xSql = xSql & ",'" & CStr(Session("LogonID")) & "'"
			xSql = xSql & ",'" & xUpdDate & "'"
			xSql = xSql & " )"
		end if
	else
	'UPDATE
		'H_発注Fに存在するデータの更新
		xSql = ""
		xSql = xSql & " UPDATE H_発注F "
		xSql = xSql & " SET H_発注F.発注数量 = " & xWkData(9,xUpdIdx)
		xSql = xSql & "    ,H_発注F.発注金額 = " & xWkData(10,xUpdIdx)
		xSql = xSql & "    ,H_発注F.ﾕｰｻﾞID = '" & CStr(Session("LogonID")) & "'"
		xSql = xSql & "    ,H_発注F.更新日付 = '" & xUpdDate & "'"
		xSql = xSql & " WHERE ID = " & xWkData(12,xUpdIdx)
	end if
	'SQL実行
	If xSql <> "" Then
		objConn.execute xSql
		'ｴﾗｰﾁｪｯｸ
		If err<>0 Then
			'***** ﾛｰﾙﾊﾞｯｸ *****
			objConn.RollbackTrans
			'操作ログ出力(ロールバック)
			Call csPutUserActionLog(SESSION("PROCID"), "ロールバック")
			apintError = 99
			Call csOutputLogTxt(err.number, "afInsHacchuData(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			Exit Function
		End If
		'◆◆◆◆◆◆◆操作ログ出力(更新実行)◆◆◆◆◆◆◆
		Call asPutUserActionLog_Update(xWkData(6,xUpdIdx), xWkData(8,xUpdIdx), xWkData(9,xUpdIdx), xWkData(10,xUpdIdx), (xWkData(12,xUpdIdx) = "NEW"))
		'更新件数カウントアップ
		xUpdCount = xUpdCount + 1
		xCommitFlag = True
	End If
	
	afInsHacchuF = true
	
end function


Function afInsHacchuYoteiF(byval xWkData, byval xUpdIdx,byval xUpdDate, byref xUpdCount, byref xCommitFlag)
'************************************************************************
'*	関数名		: Function afInsHacchuYoteiF() 
'*	機能概要	: H_発注予定F データ登録
'*	引数		: xWkData ワークデータ xUpdIdx ワークデータのループインデックス
'*	    		: xUpdDate 更新日付
'*	    		: xUpdCount 更新カウント  xCommitFlag コミットフラグ
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xRecCnt
	
	afInsHacchuYoteiF = false
							
	If xWkData(12,xUpdIdx) = "NEW" Then
		if xWkData(9,xUpdIdx) <> 0 then
		'発注数量 が 0の場合は データ作成しない
		'INSERT	
			xSql = ""
			xSql = xSql & " INSERT INTO H_発注予定F "
			xSql = xSql & " (企業CD "
			xSql = xSql & " ,店舗CD "
			xSql = xSql & " ,部門CD "
			xSql = xSql & " ,仕入先CD "
			xSql = xSql & " ,営業所CD "
			xSql = xSql & " ,発注日 "	'空が入る
			xSql = xSql & " ,納品日 "
			xSql = xSql & " ,科目CD "	'0が入る
			xSql = xSql & " ,企業食材CD "
			xSql = xSql & " ,発注予定数量 "
			xSql = xSql & " ,発注予定金額 "
			xSql = xSql & " ,配送ﾊﾟﾀｰﾝCD "
			xSql = xSql & " ,摘要CD "
			xSql = xSql & " ,摘要文言 "
			xSql = xSql & " ,ﾕｰｻﾞID "
			xSql = xSql & " ,更新日付) "
			xSql = xSql & " VALUES ( "
			xSql = xSql & xWkData(0,xUpdIdx)
			xSql = xSql & "," & xWkData(1,xUpdIdx)
			xSql = xSql & "," & xWkData(2,xUpdIdx)
			xSql = xSql & "," & xWkData(3,xUpdIdx)
			xSql = xSql & "," & xWkData(4,xUpdIdx)
			xSql = xSql & ",'" & xWkData(5,xUpdIdx) & "'"
			xSql = xSql & ",'" & xWkData(6,xUpdIdx) & "'"
			xSql = xSql & ",0" '科目CD
			xSql = xSql & ",'" & xWkData(8,xUpdIdx) & "'"
			xSql = xSql & "," & xWkData(9,xUpdIdx)
			xSql = xSql & "," & xWkData(10,xUpdIdx)
			xSql = xSql & "," & xWkData(11,xUpdIdx)
			xSql = xSql & ",0 "
			xSql = xSql & ",'' "
			xSql = xSql & ",'" & CStr(Session("LogonID")) & "'"
			xSql = xSql & ",'" & xUpdDate & "'"
			xSql = xSql & " )"
		end if
	else
	'UPDATE
		'H_発注Fに存在するデータの更新
		xSql = ""
		xSql = xSql & " UPDATE H_発注予定F "
		xSql = xSql & " SET H_発注予定F.発注予定数量 = " & xWkData(9,xUpdIdx)
		xSql = xSql & "    ,H_発注予定F.発注予定金額 = " & xWkData(10,xUpdIdx)
		xSql = xSql & "    ,H_発注予定F.ﾕｰｻﾞID = '" & CStr(Session("LogonID")) & "'"
		xSql = xSql & "    ,H_発注予定F.更新日付 = '" & xUpdDate & "'"
		xSql = xSql & " WHERE ID = " & xWkData(12,xUpdIdx)
	end if
	'SQL実行
	If xSql <> "" Then
		objConn.execute xSql
		'ｴﾗｰﾁｪｯｸ
		If err<>0 Then
			'***** ﾛｰﾙﾊﾞｯｸ *****
			objConn.RollbackTrans
			'操作ログ出力(ロールバック)
			Call csPutUserActionLog(SESSION("PROCID"), "ロールバック")
			Call csOutputLogTxt(err.number, "afInsHacchuData(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			apintError = 99
			Exit Function
		End If
		'◆◆◆◆◆◆◆操作ログ出力(更新実行)◆◆◆◆◆◆◆
		Call asPutUserActionLog_Update(xWkData(6,xUpdIdx), xWkData(8,xUpdIdx), xWkData(9,xUpdIdx), xWkData(10,xUpdIdx), (xWkData(12,xUpdIdx) = "NEW"))
		'更新件数カウントアップ
		xUpdCount = xUpdCount + 1
		xCommitFlag = True
	End If
	
	afInsHacchuYoteiF = true

End Function

%>
<%
Function afExecuteBatch()
'************************************************************************
'*	関数名			: Function afExecuteBatch
'*	機能概要		: バッチ処理を実行する
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴	    : Rev 12.10.22 新規作成 by tamura
'************************************************************************

	afExecuteBatch = false

	'ﾀﾌﾞﾚｯﾄ
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		if not(afExecuteBatch_ipadiphone()) then
			exit function
		end if
	End If
	'ｽﾏｰﾄﾌｫﾝ
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		if not(afExecuteBatch_ipadiphone()) then
			exit function
		end if
	End If
	'PC
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		if not(afExecuteBatch_pc()) then
			exit function
		end if
	end if
	
	afExecuteBatch = true

end function
%>

<%
Sub asTimeoutHTML()
'************************************************************************
'*  関数名　　: Sub asTimeoutHTML() 
'*  版数　　　: 001
'*  機能概要　: 仕入先に締時刻が過ぎているものがあった時のHTML文作成
'*  引数　　　: apintWhich 0=読み込み時のエラー, 1=更新時のエラー
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	'ﾀﾌﾞﾚｯﾄ
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		call asTimeoutHTML_iPad
	End If
	'ｽﾏｰﾄﾌｫﾝ
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		call asTimeoutHTML_iPhone
	End If
	'PC
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		call asTimeoutHTML_PC
	end if
	
end sub
%>
<%
Sub asErrorChkHTML()
'************************************************************************
'*  関数名　　: Sub asErrorChkHTML() 
'*  版数　　　: 001
'*  機能概要　: 金額桁数・数量にマイナスがあった時のHTML文作成
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	'ﾀﾌﾞﾚｯﾄ
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		call asErrorChkHTML_iPad
	End If
	'ｽﾏｰﾄﾌｫﾝ
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		call asErrorChkHTML_iPhone
	End If
	'PC
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		call asErrorChkHTML_PC
	end if
	
end sub
%>
<%
Function afExecuteBatch_pc()
'************************************************************************
'*	関数名			: Function afExecuteBatch_pc
'*	機能概要		: バッチ処理を実行する
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴	    : Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xExe
	Dim xstrCommand
	Dim xSessionId
	
On Error Resume Next
	
	afExecuteBatch_pc = False
	
	xSessionId = Session.SessionID
	
	'--------------------------------------------------
	' 処理状況ワークを作成
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO WT_処理状況2"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 処理率"
	xSql = xSql & "     , ﾌｧｲﾙ名"
	xSql = xSql & "     , 保存先ﾊﾟｽ"
	xSql = xSql & "     ) "
	xSql = xSql & "VALUES "
	xSql = xSql & "     ( '" & xSessionId & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     ) "
	'Call asOutputDebugModeSqlLogTxt("afExecuteBatch_pc(meisai_ipad.asp)", xSql)
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afExecuteBatch_pc(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
		apintError = 99
		Call cfCloseDatabase
		Exit Function
	End If
	
	call asCreateBatchJavascript
	
%>
<script type="text/javascript">
<!--
	agIntervalExec = setInterval("cfCheckBatchProcess()", 5000);
	cfCheckBatchProcess();

-->
</script>
<%	
	'正常終了
	afExecuteBatch_pc = True
	
End Function
%>
<%
Sub asCreateBatchJavascript()
'************************************************************************
'*  関数名      : Sub asCreateBatchJavascript()
'*  機能概要    : バッチ処理用JavaScript
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.7.2   exe実行パス取得処理追加 by 吉村
'************************************************************************
	
	'エラー発生時はJavascriptを読み込まない
	If apstrMessage <> "" Then Exit Sub
	
	Dim wshShell		'オブジェクト
	Dim xExe
	Dim xstrCommand
	Dim xStyle
	Dim xReturnAsp
	Dim xSelBunrui
	
	if left(apintSyokiSelBunrui,1) = "G" then
		xSelBunrui = "G" & right(apintSyokiSelBunrui,4)
	else
		xSelBunrui = right(apintSyokiSelBunrui,4)
	end if
	
	'thp390.exe に渡すパラメータ作成
	xstrCommand = ""
	xstrCommand = xstrCommand & apstrSessionId								'セッションID
	xstrCommand = xstrCommand & " """ & apstrSysDate						'作成日時
	xstrCommand = xstrCommand & """ " & apstrID								'ID
	xstrCommand = xstrCommand & " " & apintSelShiire						'仕入先CD
	xstrCommand = xstrCommand & " " & xSelBunrui						'発注分類CD

	'thp380.exe 起動コマンド
	xEXE="thp380.exe " & xstrCommand
		
	xStyle		= Replace(P_CON_CSS_thf390,"../../common/","")
	xReturnAsp	= "meisai_ctrl.asp"
	
	'exeの実行
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run afGetServerExePath() & "thp380.exe " & xstrCommand
	Set wshShell=Nothing
	
%>
<script type="text/javascript">
<!--

var agIntervalExec;
var agAjaxFlag = false;

// ダウンロード処理進行のチェック
function cfCheckBatchProcess() {
	// Ajax処理中の場合処理を行わない
	if (agAjaxFlag == true) {
		return;
	}
	agAjaxFlag = true;
	// Wait画像非表示
	$("#Ajax_divWait").hide();	
	// Ajax処理実施
	$.ajaxSetup({timeout:180000, type:"GET"});
	//$("#divBatch").hide();	
	$("#divBatch").load
		(  "../thf390/batch_doing.asp"
		 , {  int_SessionID  : EscapeSJIS('<%= apstrSessionId%>')
		    , str_creDate : EscapeSJIS('<%= apstrSysDate%>')
		    , str_exe : EscapeSJIS('<%= xEXE%>')
		    , str_style : EscapeSJIS('<%= xStyle%>')
		    , str_Return : EscapeSJIS('<%= xReturnAsp%>')
		    , hidID			: EscapeSJIS('<%= apstrID %>')
		    , hidChkTime			: EscapeSJIS('<%= agstrChkTime %>')
		    , selTenpo			: EscapeSJIS('<%= aplngTenpoCd %>')
		    , selBumon			: EscapeSJIS('<%= aplngBumonCd %>')
		    , selYearReferenceFrom			: EscapeSJIS('<%= apintYearReferenceFrom %>')
		    , selMonthReferenceFrom			: EscapeSJIS('<%= apintMonthReferenceFrom %>')
		    , selDayReferenceFrom			: EscapeSJIS('<%= apintDayReferenceFrom %>')
		    , selYearReferenceTo			: EscapeSJIS('<%= apintYearReferenceTo %>')
		    , selMonthReferenceTo			: EscapeSJIS('<%= apintMonthReferenceTo %>')
		    , selDayReferenceTo			: EscapeSJIS('<%= apintDayReferenceTo %>')
		    , selYearCalculationFrom			: EscapeSJIS('<%= apintYearCalculationFrom %>')
		    , selMonthCalculationFrom			: EscapeSJIS('<%= apintMonthCalculationFrom %>')
		    , selDayCalculationFrom			: EscapeSJIS('<%= apintDayCalculationFrom %>')
		    , selYearCalculationTo			: EscapeSJIS('<%= apintYearCalculationTo %>')
		    , selMonthCalculationTo			: EscapeSJIS('<%= apintMonthCalculationTo %>')
		    , selDayCalculationTo			: EscapeSJIS('<%= apintDayCalculationTo %>')
		    , selBunrui			: EscapeSJIS('<%= apintSelBunrui %>')
		    , selShiire			: EscapeSJIS('<%= apintSelShiire %>')
		    , selKensu			: EscapeSJIS('<%=apintHyojiKensu %>')
		    , selKensu			: EscapeSJIS('<%=apintHyojiKensu %>')
           }
         , function(text, status) {cfCheckBatchProcess_CallBack(text, status);}
        );
}
// ダウンロード処理進行のチェック(コールバック)
function cfCheckBatchProcess_CallBack(text, status) {
	
	asCallBack_CommentSet(text, status);
	
	if (status == "success") {
		//alert(status);
		//alert(text);
		if (text.indexOf("OKPHASE") > 0) {
			// 処理終了
			agIntervalExec = null;
			$("#divBatch").hide();
			afMeisaiHyoji(<%=P_CON_PHASE_MATH_EXE_SUCCESS%>);
			$("#divMeisai").show();
		} else if(text.indexOf("NONEPHASE") > 0) {
			agIntervalExec = null;
			$("#divBatch").hide();
			afMeisaiHyoji(<%=P_CON_PHASE_MATH_EXE_DATANONE%>);
			$("#divMeisai").show();
		} else if(text.indexOf("NGPHASE") > 0){
			agIntervalExec = null;
			$("#divBatch").hide();
			afMeisaiHyoji(<%=P_CON_PHASE_MATH_EXE_ERROR%>);
			$("#divMeisai").show();
		} else {
			// 処理中
			agAjaxFlag = false;
		}
	}
}

// 明細処理
function afMeisaiHyoji(vPhase) {
	// Wait画像表示
	$("#Ajax_divWait").show();	
	// Ajax処理実施
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divMeisai").load
		(  "../thf390/meisai_ctrl.asp"
		 , {  hidPhase			: vPhase
			, hidID			: EscapeSJIS('<%= apstrID %>')
		    , hidPageHoukou			: 0
			, hidRecNum	: 0
		    , hidChkTime			: EscapeSJIS('<%= agstrChkTime %>')
		    , hidDateTime			: EscapeSJIS('<%= apstrSysDate %>')
		    , selTenpo			: EscapeSJIS('<%= aplngTenpoCd %>')
		    , selBumon			: EscapeSJIS('<%= request("selBumon") %>')
		    , selYearReferenceFrom			: EscapeSJIS('<%= request("selYearReferenceFrom") %>')
		    , selMonthReferenceFrom			: EscapeSJIS('<%= request("selMonthReferenceFrom") %>')
		    , selDayReferenceFrom			: EscapeSJIS('<%= request("selDayReferenceFrom") %>')
		    , selYearReferenceTo			: EscapeSJIS('<%= request("selYearReferenceTo") %>')
		    , selMonthReferenceTo			: EscapeSJIS('<%= request("selMonthReferenceTo") %>')
		    , selDayReferenceTo			: EscapeSJIS('<%= request("selDayReferenceTo") %>')
		    , selYearCalculationFrom			: EscapeSJIS('<%= request("selYearCalculationFrom") %>')
		    , selMonthCalculationFrom			: EscapeSJIS('<%= request("selMonthCalculationFrom") %>')
		    , selDayCalculationFrom			: EscapeSJIS('<%= request("selDayCalculationFrom") %>')
		    , selYearCalculationTo			: EscapeSJIS('<%= request("selYearCalculationTo") %>')
		    , selMonthCalculationTo			: EscapeSJIS('<%= request("selMonthCalculationTo") %>')
		    , selDayCalculationTo			: EscapeSJIS('<%= request("selDayCalculationTo") %>')
		    , selBunrui			: EscapeSJIS('<%= request("selBunrui") %>')
		    , selShiire			: EscapeSJIS('<%= request("selShiire") %>')
		    , selKensu			: EscapeSJIS('<%=request("selKensu") %>')
		    , hidHacchuYosokuJikkouFlg			: EscapeSJIS('<%=apHacchuYosokuJikkouFlg %>')
		    , syokiSelBumon			: EscapeSJIS('<%=apintSyokiSelBumon %>')
		    , syokiSelBunrui			: EscapeSJIS('<%=apintSyokiSelBunrui %>')
		    , syokiSelShiire			: EscapeSJIS('<%=apintSyokiSelShire %>')
		    , hidCheckTankaTani			: $("#hidCheckTankaTani").val()
		    }
         , function(text, status) {afMeisaiHyoji_CallBack(text, status, vPhase);}
        );
}
// コールバック処理
function afMeisaiHyoji_CallBack(text, status, vPhase) {
	asCallBack_CommentSet(text, status);
	if (status == "success") {
		// 処理終了
	}
}
// -->
</script>
<%
End Sub
%>
<%
Function afExecuteBatch_ipadiphone()
'************************************************************************
'*	関数名			: Function afExecuteBatch_ipadiphone
'*	機能概要		: バッチ処理を実行する
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴	    : Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xWshShell
	Dim xExe
	Dim xstrCommand
	Dim xSessionId
	Dim xStyle
	
On Error Resume Next
	
	afExecuteBatch_ipadiphone = False
	
	xSessionId = Session.SessionID
	
	'--------------------------------------------------
	' 処理状況ワークを作成
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO WT_処理状況2"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 処理率"
	xSql = xSql & "     , ﾌｧｲﾙ名"
	xSql = xSql & "     , 保存先ﾊﾟｽ"
	xSql = xSql & "     ) "
	xSql = xSql & "VALUES "
	xSql = xSql & "     ( '" & xSessionId & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     ) "
	'Call asOutputDebugModeSqlLogTxt("afExecuteBatch_ipadiphone(meisai_ipad.asp)", xSql)
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then		
		Call csOutputLogTxt(err.number, "afInsHacchuData(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
		apintError = 99
		Call cfCloseDatabase
		Exit Function
	End If
		
	Dim xSelBunrui
	
	if left(apintSyokiSelBunrui,1) = "G" then
		xSelBunrui = "G" & right(apintSyokiSelBunrui,4)
	else
		xSelBunrui = right(apintSyokiSelBunrui,4)
	end if
		
	'thp390.exe に渡すパラメータ作成
	xstrCommand = ""
	xstrCommand = xstrCommand & xSessionId									'セッションID
	xstrCommand = xstrCommand & " """ & apstrSysDate						'作成日時
	xstrCommand = xstrCommand & """ " & apstrID								'ID
	xstrCommand = xstrCommand & " " & apintSelShiire						'仕入先CD
	xstrCommand = xstrCommand & " " & xSelBunrui							'発注分類CD

	
	'thp390.exe 起動コマンド
	xEXE="thp380.exe " & xstrCommand

Dim xHikisuu
Dim xReturnAsp
	
	xStyle		= ORDER_STYLESHEET
	'xReturnAsp	= "../th/thf390/meisai_ipad.asp"
	xReturnAsp	= "meisai_ctrl.asp"
	xHikisuu	= "hidID=" & apstrID
	xHikisuu	= xHikisuu & ",hidChkTime=" & agstrChkTime
	xHikisuu	= xHikisuu & ",selTenpo=" & aplngTenpoCd
	xHikisuu	= xHikisuu & ",selBumon=" & aplngBumonCd
	xHikisuu	= xHikisuu & ",selYearReferenceFrom=" & apintYearReferenceFrom
	xHikisuu	= xHikisuu & ",selMonthReferenceFrom=" & apintMonthReferenceFrom
	xHikisuu	= xHikisuu & ",selDayReferenceFrom=" & apintDayReferenceFrom
	xHikisuu	= xHikisuu & ",selYearReferenceTo=" & apintYearReferenceTo
	xHikisuu	= xHikisuu & ",selMonthReferenceTo=" & apintMonthReferenceTo
	xHikisuu	= xHikisuu & ",selDayReferenceTo=" & apintDayReferenceTo
	xHikisuu	= xHikisuu & ",selYearCalculationFrom=" & apintYearCalculationFrom
	xHikisuu	= xHikisuu & ",selMonthCalculationFrom=" & apintMonthCalculationFrom
	xHikisuu	= xHikisuu & ",selDayCalculationFrom=" & apintDayCalculationFrom
	xHikisuu	= xHikisuu & ",selYearCalculationTo=" & apintYearCalculationTo
	xHikisuu	= xHikisuu & ",selMonthCalculationTo=" & apintMonthCalculationTo
	xHikisuu	= xHikisuu & ",selDayCalculationTo=" & apintDayCalculationTo
	xHikisuu	= xHikisuu & ",selBunrui=" & apintSelBunrui
	xHikisuu	= xHikisuu & ",selShiire=" & apintSelShiire
	xHikisuu	= xHikisuu & ",selKensu=" & apintHyojiKensu
	xHikisuu	= xHikisuu & ",syokiSelBumon=" & apintSyokiSelBumon
	xHikisuu	= xHikisuu & ",syokiSelBunrui=" & apintSyokiSelBunrui
	xHikisuu	= xHikisuu & ",syokiSelShiire=" & apintSyokiSelShire
	xHikisuu	= xHikisuu & ",hidCheckTankaTani=" & apintTankaTaniHyojiFlag
	
%>
<body onload="location.href='batch_doing.asp?int_SessionID=<%=xSessionId%>&str_creDate=<%=apstrSysDate%>&str_exe=<%=Server.URLEncode(xEXE)%>&str_style=<%=xStyle%>&str_hikisuu=<%=xHikisuu%>&str_Return=<%=xReturnAsp%>'">
</body>
</html>
<%
	
	'正常終了
	afExecuteBatch_ipadiphone = True
	
End Function
%>
<%
Sub asHTMLReturnForm_Webkit()
'************************************************************************
'*  関数名　　: Sub asHTMLReturnForm_Webkit() 
'*  機能概要　: 戻るフォームの作成(Webkit向け)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.10.22 新規作成 by tamura
'************************************************************************
%>
<%'ﾄｯﾌﾟ画面に戻る%>
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmBackTop" target="_self" onsubmit="return false">
</form>
<%'ﾒﾆｭｰ画面に戻る%>
<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmBackMenu" target="_self">
</form>
<%'検索画面に戻る%>
<%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
  'ﾀﾌﾞﾚｯﾄ%>
<form action="kensaku_ipad.asp" method="POST" name="frmBackKensaku" target="_self">
<%End If%>
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
  'ｽﾏｰﾄﾌｫﾝ%>
<form action="kensaku_iphone.asp" method="POST" name="frmBackKensaku" target="_self">
<%End If%>
	<input type="hidden" name="selTenpo" value="<%= aplngTenpoCd%>">
	<input type="hidden" name="selBumon" value="<%= aplngBumonCd%>">
	<input type="hidden" name="selYearReferenceFrom" value="<%= apintYearReferenceFrom%>">
	<input type="hidden" name="selMonthReferenceFrom" value="<%= apintMonthReferenceFrom%>">
	<input type="hidden" name="selDayReferenceFrom" value="<%= apintDayReferenceFrom%>">
	<input type="hidden" name="selYearReferenceTo" value="<%= apintYearReferenceTo%>">
	<input type="hidden" name="selMonthReferenceTo" value="<%= apintMonthReferenceTo%>">
	<input type="hidden" name="selDayReferenceTo" value="<%= apintDayReferenceTo%>">
	<input type="hidden" name="selYearCalculationFrom" value="<%= apintYearCalculationFrom%>">
	<input type="hidden" name="selMonthCalculationFrom" value="<%= apintMonthCalculationFrom%>">
	<input type="hidden" name="selDayCalculationFrom" value="<%= apintDayCalculationFrom%>">
	<input type="hidden" name="selYearCalculationTo" value="<%= apintYearCalculationTo%>">
	<input type="hidden" name="selMonthCalculationTo" value="<%= apintMonthCalculationTo%>">
	<input type="hidden" name="selDayCalculationTo" value="<%= apintDayCalculationTo%>">
	<input type="hidden" name="selBunrui" value="<%= apintSelBunrui%>">
	<input type="hidden" name="selShiire" value="<%= apintSelShiire%>">
	<input type="hidden" name="selKensu" value="<%= apintHyojiKensu%>">
	<input type="hidden" name="syokiSelBumon" value="<%= apintSyokiSelBumon%>">
	<input type="hidden" name="syokiSelBunrui" value="<%= apintSyokiSelBunrui%>">
	<input type="hidden" name="syokiSelShiire" value="<%= apintSyokiSelShire%>">
</form>

<%
End Sub
%>
<%
Sub asHTMLHeaderMeisai_Webkit()
'************************************************************************
'*  関数名		: Sub asHTMLHeaderMeisai_Webkit() 
'*  版数		: 001
'*  機能概要	: 明細画面ヘッダHTML文作成(Webkitブラウザ用)
'*  引数		: xDispPhase : フェーズ
'*  備考		:
'*	更新履歴    : Rev 12.10.22  新規作成 by tamura
'************************************************************************

%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no" />
<title><%=P_CON_TITLE%></title>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/ecl.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= ORDER_STYLESHEET%>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
<%
'iScroll用スクリプト
If apintError = 0 Then
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Call csHTMLiScrollScript(56, 56)
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Call csHTMLiScrollScript(42, 60)
	End If
End If	
End Sub

Function afGetUriageDataNoneDayExsistFlag()
'************************************************************************
'*  関数名      : Function afGetUriageDataNoneDayExsistFlag() 
'*  機能概要    : 指定された期間に売上にデータがない日の有無を取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        : 
'*  更新履歴    : Rev 14.2.14  新規作成 by tamura
'*              : Rev 14.7.2   売上予算の警告表示に条件を追加 by 吉村
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xlngRecCnt
	
	afGetUriageDataNoneDayExsistFlag = False
	
On Error Resume Next
	
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " CASE WHEN (DATEDIFF(day,発注量計算売上実績予算.売上実績期間FROM,発注量計算売上実績予算.売上実績期間TO) + 1)  <> count(日別売上.売上日)"
	xSql = xSql & " THEN (CASE WHEN EXISTS "
	xSql = xSql & "(SELECT * FROM [WH_発注量計算一時] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
	xSql = xSql & " AND [作成日時] = '" & apstrSysDate & "'"
	xSql = xSql & " AND [条件ID] = " & apstrID
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [M_食材管理設定] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
	xSql = xSql & " ON [M_店舗].[企業CD] = [WH_発注量計算一時].[企業CD]"
	xSql = xSql & " AND [M_店舗].[店舗CD] = [WH_発注量計算一時].[店舗CD]"
	xSql = xSql & " WHERE [M_食材管理設定].[企業CD] = [WH_発注量計算一時].[企業CD]"
	xSql = xSql & " AND [M_食材管理設定].[企業食材CD] = [WH_発注量計算一時].[企業食材CD]"
	xSql = xSql & " AND "
	xSql = xSql & "(([M_食材管理設定].[業態CD] = 0 AND [M_食材管理設定].[店舗CD] = 0 AND [M_食材管理設定].[部門CD] = 0)"
	xSql = xSql & " OR"
	xSql = xSql & " ([M_食材管理設定].[業態CD] = [M_店舗].[業態CD] AND [M_食材管理設定].[店舗CD] = 0 AND [M_食材管理設定].[部門CD] = 0)"
	xSql = xSql & " OR"
	xSql = xSql & " ([M_食材管理設定].[業態CD] = 0 AND [M_食材管理設定].[店舗CD] = [WH_発注量計算一時].[店舗CD] AND [M_食材管理設定].[部門CD] = 0)"
	xSql = xSql & " OR"
	xSql = xSql & " ([M_食材管理設定].[業態CD] = 0 AND [M_食材管理設定].[店舗CD] = [WH_発注量計算一時].[店舗CD] AND [M_食材管理設定].[部門CD] = [WH_発注量計算一時].[部門CD])"
	xSql = xSql & ")"
	xSql = xSql & " AND [M_食材管理設定].[発注支援計算方法] = 2"
	xSql = xSql & ")"
	xSql = xSql & ")"
	xSql = xSql & " THEN 1"
	xSql = xSql & " ELSE 0"
	xSql = xSql & " END)"
	xSql = xSql & " ELSE 0"
	xSql = xSql & " END AS 実績未入力日フラグ"
	xSql = xSql & ",発注量計算売上実績予算.売上実績期間FROM"
	xSql = xSql & ",発注量計算売上実績予算.売上実績期間TO"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT TOP 1 * FROM [H_発注量計算売上実績予算F]"
	xSql = xSql & " WHERE [H_発注量計算売上実績予算F].企業CD = " & aplngKigyoCd
	xSql = xSql & " AND [H_発注量計算売上実績予算F].条件ID = " & apstrID
	xSql = xSql & ") AS 発注量計算売上実績予算"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "(SELECT A_日別売上F.*"
	xSql = xSql & " FROM A_日別売上F"
	xSql = xSql & " LEFT JOIN M_売上基本"
	xSql = xSql & " ON A_日別売上F.企業CD = M_売上基本.企業CD"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM [H_発注量計算売上実績予算F]"
	xSql = xSql & " WHERE [H_発注量計算売上実績予算F].企業CD = " & aplngKigyoCd
	xSql = xSql & " AND [H_発注量計算売上実績予算F].条件ID = " & apstrID
	xSql = xSql & " AND [H_発注量計算売上実績予算F].企業CD = A_日別売上F.企業CD"
	xSql = xSql & " AND [H_発注量計算売上実績予算F].店舗CD = A_日別売上F.店舗CD"
	xSql = xSql & ")"
	xSql = xSql & " AND "
	xSql = xSql & "(CASE M_売上基本.分析金額"
	xSql = xSql & " WHEN 0 THEN (ISNULL(A_日別売上F.総売上,0) + ISNULL(A_日別売上F.消費税,0))"
	xSql = xSql & " WHEN 1 THEN (ISNULL(A_日別売上F.総売上,0))"
	xSql = xSql & " WHEN 2 THEN (ISNULL(A_日別売上F.純売上,0) + ISNULL(A_日別売上F.消費税,0))"
	xSql = xSql & " WHEN 3 THEN (ISNULL(A_日別売上F.純売上,0))"
	xSql = xSql & " ELSE 0"
	xSql = xSql & " END) > 0 "
	xSql = xSql & ") AS 日別売上"
	xSql = xSql & "  ON 日別売上.企業CD = 発注量計算売上実績予算.企業CD"
	xSql = xSql & " AND 日別売上.店舗CD = 発注量計算売上実績予算.店舗CD"
	xSql = xSql & " AND 日別売上.売上日 >= 発注量計算売上実績予算.売上実績期間FROM"
	xSql = xSql & " AND 日別売上.売上日 <= 発注量計算売上実績予算.売上実績期間TO"
	xSql = xSql & " GROUP BY"
	xSql = xSql & " 発注量計算売上実績予算.売上実績期間FROM"
	xSql = xSql & ",発注量計算売上実績予算.売上実績期間TO"
	'Call csOutputLogTxt(err.number, "afGetUriageDataNoneDayExsistFlag(meisai_common_vbs.asp)予算:" & err.Description & "【SQL】" & xSql, "Debug", agProcId)
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xlngRecCnt,xTempTbl,False)
	Case SQL_DATA_NONE
		Call csOutputLogTxt(err.number, "afGetUriageDataNoneDayExsistFlag(meisai_common_vbs.asp)実績:データ無し:" & err.Description & "【SQL】" & xSql, "Error",agProcId)
		apintError = 99
		Call cfCloseDatabase
		Exit Function
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetUriageDataNoneDayExsistFlag(meisai_common_vbs.asp)実績:" & err.Description & "【SQL】" & xSql, "Error",agProcId)
		apintError = 99
		Call cfCloseDatabase
		Exit Function
	End Select
	
	apintUriageJissekiDataNoneDayExsistFlag = xTempTbl(0,0)
	apstrSansyoUriageYosanFromDate          = xTempTbl(1,0)
	apstrSansyoUriageYosanToDate            = xTempTbl(2,0)

	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " CASE WHEN (DATEDIFF(day,発注量計算売上実績予算.売上予算期間FROM,発注量計算売上実績予算.売上予算期間TO) + 1) <> count(日別売上予算.売上日)"
	xSql = xSql & " THEN 1"
	xSql = xSql & " ELSE 0"
	xSql = xSql & " END AS 予算未入力日フラグ"
	xSql = xSql & ",発注量計算売上実績予算.売上予算期間FROM"
	xSql = xSql & ",発注量計算売上実績予算.売上予算期間TO"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",MIN(売上予算期間FROM) AS 売上予算期間FROM"
	xSql = xSql & ",MAX(売上予算期間TO) AS 売上予算期間TO"
	xSql = xSql & " FROM [H_発注量計算売上実績予算F] "
	xSql = xSql & " WHERE [H_発注量計算売上実績予算F].企業CD = " & aplngKigyoCd
	xSql = xSql & " AND [H_発注量計算売上実績予算F].条件ID = " & apstrID
	xSql = xSql & " GROUP BY"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ") AS 発注量計算売上実績予算"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "(SELECT * FROM A_日別売上予算F"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM [H_発注量計算売上実績予算F]"
	xSql = xSql & " WHERE [H_発注量計算売上実績予算F].企業CD = " & aplngKigyoCd
	xSql = xSql & " AND [H_発注量計算売上実績予算F].条件ID = " & apstrID
	xSql = xSql & " AND [H_発注量計算売上実績予算F].企業CD = A_日別売上予算F.企業CD"
	xSql = xSql & " AND [H_発注量計算売上実績予算F].店舗CD = A_日別売上予算F.店舗CD"
	xSql = xSql & ")"
	xSql = xSql & " AND A_日別売上予算F.金額 > 0"
	xSql = xSql & ") AS 日別売上予算"
	xSql = xSql & "  ON 日別売上予算.企業CD = 発注量計算売上実績予算.企業CD"
	xSql = xSql & " AND 日別売上予算.店舗CD = 発注量計算売上実績予算.店舗CD"
	xSql = xSql & " AND 日別売上予算.売上日 >= 発注量計算売上実績予算.売上予算期間FROM"
	xSql = xSql & " AND 日別売上予算.売上日 <= 発注量計算売上実績予算.売上予算期間TO"
	xSql = xSql & " GROUP BY"
	xSql = xSql & " 発注量計算売上実績予算.売上予算期間FROM"
	xSql = xSql & ",発注量計算売上実績予算.売上予算期間TO"
	'Call csOutputLogTxt(err.number, "afGetUriageDataNoneDayExsistFlag(meisai_common_vbs.asp)予算:" & err.Description & "【SQL】" & xSql, "Debug", agProcId)

	'SQL実行
	Select Case cfMkArraySearchData(xSql,xlngRecCnt,xTempTbl,False)
		Case SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afGetUriageDataNoneDayExsistFlag(meisai_common_vbs.asp)予算:データ無し:" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			apintError = 99
			Call cfCloseDatabase
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetUriageDataNoneDayExsistFlag(meisai_common_vbs.asp)予算:" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			apintError = 99
			Call cfCloseDatabase
			Exit Function
	End Select
	
	apintUriageYosanDataNoneDayExsistFlag = xTempTbl(0,0)
	apstrYosokuUriageYosanFromDate        = xTempTbl(1,0)
	apstrYosokuUriageYosanToDate          = xTempTbl(2,0)
	
	'正常終了
	afGetUriageDataNoneDayExsistFlag = True
	
End Function
%>

<%
Function afCommaEditing(rValue,vKeta)
'************************************************************************
'*  関数名　　: Function afCommaEditing() 
'*  機能概要　: カンマ編集処理
'*  引数　　　: rValue:編集対象値
'*  戻り値　　: カンマ編集後の値
'*  備考　　　: 
'*	更新履　　: Rev 14.2.14 新規作成 by tamura
'************************************************************************
Dim xValue
Dim xStrTmp
Dim xZeroUme
Dim xIdx

	xStrTmp = CStr(rValue)
	xZeroUme = ""
	If xStrTmp = "" then
		afCommaEditing = xStrTmp
	Else
		xValue = Split(xStrTmp,".")
	
		If Ubound(xValue) = 1 Then
			'整数部
			if vKeta > 0 then
				for xIdx = 1 to vKeta
					xZeroUme = xZeroUme & "0"
				next
				if len(xValue(1)) > vKeta then
					afCommaEditing = cfChgKingaku(xValue(0)) & "." & xValue(1)
				else
					afCommaEditing = cfChgKingaku(xValue(0)) & "." & left(cstr(xValue(1)) & xZeroUme ,vKeta)
				end if
			else
				afCommaEditing = cfChgKingaku(xValue(0)) & "." & xValue(1)
			end if
		Else
			if vKeta > 0 then
				for xIdx = 1 to vKeta
					xZeroUme = xZeroUme & "0"
				next
				afCommaEditing = cfChgKingaku(xValue(0)) & "." & xZeroUme
			else
				afCommaEditing = cfChgKingaku(xValue(0))
			end if
		End If
	End If
end function
%>
