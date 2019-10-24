<!-- vbscript.asp -->
<%
'************************************************************************
'*  ファイル名　　: vbscript.asp
'*  機能概要　　　: Tablet・SmartPhone共通vbscript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.9.8 新規作成 by 神田
'************************************************************************
%>

<%
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
'◆◆◆　検索部関数　◆◆◆◆◆◆
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
%>

<%
Function afGetKigyoM()
'************************************************************************
'*  関数名　　: afGetKigyoM()
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.9.8 新規作成(list.asp afGetKigyoMから移行 ※店舗区分は取得しない) by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

Dim xGatsudo
Dim xGatsudoTo

Dim xIdx
Dim xCol
Dim xGetumatu
Dim xYobi
Dim xNow
Dim xDay
	
	afGetKigyoM = False	'戻値初期化
	
	'SQL文作成
	xSql = " SELECT M_企業.企業CD"
	xSql = xSql & ",M_企業.企業略称"
	xSql = xSql & ",決算日"
	xSql = xSql & ",月度ﾌﾗｸﾞ"
	xSql = xSql & ",棚卸日表示区分"
	xSql = xSql & ",曜日棚卸区分1"
	xSql = xSql & ",曜日棚卸区分2"
	xSql = xSql & ",曜日棚卸区分3"
	xSql = xSql & ",曜日棚卸区分4"
	xSql = xSql & ",曜日棚卸区分5"
	xSql = xSql & ",曜日棚卸区分6"
	xSql = xSql & ",曜日棚卸区分7"
	xSql = xSql & ",月末棚卸区分"
	xSql = xSql & ",'' AS 棚卸日"
	xSql = xSql & ",締年月"
	xSql = xSql & "   FROM M_企業"
	xSql = xSql & "  INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ"
	xSql = xSql & "     ON M_企業.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	If Cint(apintFcMode) = 1 Then
		'ｼﾞｰ
		xSql = xSql & "  INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD = " & aplngKigyoCd & ") FC_店舗"
		xSql = xSql & "     ON M_企業.企業CD = FC_店舗.企業CD"
	Else
		'本部・店舗
		xSql = xSql & "  WHERE M_企業.企業CD = " & aplngKigyoCd
	End If
	xSql = xSql & "  GROUP BY M_企業.企業CD"
	xSql = xSql & "          ,M_企業.企業略称"
	xSql = xSql & "          ,決算日"
	xSql = xSql & "          ,月度ﾌﾗｸﾞ"
	xSql = xSql & "          ,棚卸日表示区分"
	xSql = xSql & "          ,締年月"
	xSql = xSql & "          ,曜日棚卸区分1"
	xSql = xSql & "          ,曜日棚卸区分2"
	xSql = xSql & "          ,曜日棚卸区分3"
	xSql = xSql & "          ,曜日棚卸区分4"
	xSql = xSql & "          ,曜日棚卸区分5"
	xSql = xSql & "          ,曜日棚卸区分6"
	xSql = xSql & "          ,曜日棚卸区分7"
	xSql = xSql & "          ,月末棚卸区分"
	xSql = xSql & "  ORDER BY 1"
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,aplngKigyoCount,apstrKigyoInfo,False)
		Case SQL_NG
		'Dbエラー時処理
			apintErrorCd = 99
			Call csOutputLogTxt(err.number, "afGetKigyoM(common_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			apintErrorCd = 3
''			Call asErrorHTML(3)
			Exit Function
	End Select
	xNow = Format(now,"yyyy/mm/dd")


	'****** 閉店店舗判断用基点日を取得(ﾛｸﾞｲﾝ企業CDで取得) ******
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aplngKigyoCd
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
		'Dbエラー時処理
			apintErrorCd = 99
			Call csOutputLogTxt(err.number, "afGetKigyoM(common_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			apintErrorCd = 2
			Exit Function
	End Select
	Call csGetGetudo(cfSetDatetime,xData(0,0),xData(1,0),xGatsudo)					'月度取得
	Call csGetGetudoDate(xGatsudo,xData(0,0),xData(1,0),apstrGatsudoFr,xGatsudoTo)	'月度開始日取得


	For xIdx = 0 To Ubound(apstrKigyoInfo,2)
		'締年月が設定されていない場合→ｴﾗｰとする
		If apstrKigyoInfo(14,xIdx) = "" Then
			apintErrorCd = 5
			Exit Function
		End If
		
		
		If apstrKigyoInfo(4,xIdx) = "1" Then	'棚卸日表示
			xGetumatu=""
			If apstrKigyoInfo(12,xIdx) = "1" Then	'月末棚卸有り
				'直近月末の取得
				Call csGetGetudo(xNow,apstrKigyoInfo(2,xIdx),apstrKigyoInfo(3,xIdx),apstrKigyoInfo(13,xIdx))
				Call csGetGetudoDate(apstrKigyoInfo(13,xIdx),apstrKigyoInfo(2,xIdx),apstrKigyoInfo(3,xIdx),xDay,xGetumatu)
				If xGetumatu<>xNow Then
					xGetumatu=Format(DateAdd("d",-1,xDay),"yyyy/mm/dd")
				End If
			End If
			apstrKigyoInfo(13,xIdx) = xGetumatu
			For xCol = 0 To 6
				xYobi = Datepart("w",DateAdd("d",xCol*-1,xNow))
				If apstrKigyoInfo(cint(xYobi)+4,xIdx) = "1" Then	'nowが棚卸区分=1か？
					xDay = Format(DateAdd("d",xCol*-1,now),"yyyy/mm/dd")
					If xGetumatu < xDay Then
						apstrKigyoInfo(13,xIdx) = xDay
						Exit For
					End If
				End If
			Next
			If apstrKigyoInfo(14,xIdx) <> "" Then
			'締処理が行われている場合(最終締日と棚卸日の比較)
				Call csGetGetudoDate(apstrKigyoInfo(14,xIdx),apstrKigyoInfo(2,xIdx),apstrKigyoInfo(3,xIdx),xDay,xGetumatu)
				If xGetumatu >= apstrKigyoInfo(13,xIdx) Then
					apstrKigyoInfo(13,xIdx) = ""		'初期化(初期表示無し)
				End If
			End If
		Else
			apstrKigyoInfo(13,xIdx) = ""
		End If
	Next
	
	afGetKigyoM = True	'戻値セット
	
End Function
%>

<%
Function afMakeMessage(vMsgCd)
'************************************************************************
'*  関数名　　: asMakeErrorHtml()
'*  機能概要　: 検索部ｴﾗｰ画面作成
'*  引数　　　: vMsgCd : ﾒｯｾｰｼﾞｺｰﾄﾞ
'*  戻り値　　: ﾒｯｾｰｼﾞ
'*  備考　　　: 
'*  更新履歴　: Rev 11.9.8 新規作成 by 神田
'************************************************************************
Dim xMessage

	Select Case Cstr(vMsgCd)
		Case "0"
			xMessage = "検索条件を指定してください"
		Case "1"
			xMessage = "店舗マスタに必要なデータが存在しませんでした"
		Case "2"
			xMessage = "企業マスタに必要なデータが存在しませんでした"
		Case "3"
			xMessage = "在庫基本マスタに必要なデータが存在しませんでした"
		Case "4"
			xMessage = "大分類マスタに必要なデータが存在しませんでした"
		Case "5"
			xMessage = "在庫基本マスタの締年月が登録されていません"
		Case "99"
		'DBエラー処理
			xMessage = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select

	afMakeMessage = xMessage

	If Cstr(vMsgCd) <> "0" Then
%>
		<script Language="JavaScript">
		<!--
			//再検索ﾎﾞﾀﾝの非表示
			$("#idKensakuDispBtn").hide();
		//-->
		</script>
<%
	End If
End Function
%>



<%
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
'◆◆◆　明細部関数　◆◆◆◆◆◆
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
%>

<%
Sub asGetParams_Multi()
'************************************************************************
'*  関数名　　　: Sub asGetParams_Multi() 
'*  機能概要　　: パラメータ情報の取得(ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ)
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.9.8 新規作成 by 神田
'************************************************************************

    '企業コード
	If Request("selKigyo") = "" Then
		apintFcKbn   = 0
		aplngKigyoCd = Session("Wk_ComCD")
	Else
	'FCｵｰﾅｰ起動
		apintFcKbn   = 1
		aplngKigyoCd = Request("selKigyo")
	End If

	'店舗コード
	apintSelTenpoIdx = Clng(Request("selTenpo"))
	'部門コード
	aplngBumonCd = Clng(Right(Request("selBumon"),4))
	'発注分類コード
	aplngHBunruiCd  = Request("selBunrui")
	apintHBunruiKbn = Request("hidHBunruiKbn")
	If Trim(apintHBunruiKbn) = "" Then
		If Left(aplngHBunruiCd,1) = "G" Then
			'業態発注分類
			aplngHBunruiCd  = Clng(Right(aplngHBunruiCd,4))
			apintHBunruiKbn = 1
		Else
			'発注分類
			aplngHBunruiCd  = Clng(Right(aplngHBunruiCd,4))
			apintHBunruiKbn = 0
		End If
	Else
		aplngHBunruiCd  = Clng(Right(aplngHBunruiCd,4))
		apintHBunruiKbn = Cint(apintHBunruiKbn)
	End If
	'発注分類名称
	Dim objBASP
	Set objBASP = Server.CreateObject("BASP21")
	apstrBunruiName = objBASP.Base64(Trim(CStr(Request("selBunruiName"))), 5)
	Set objBASP = Nothing

	'大分類コード
	aplngDBunruiCd = Clng(Right(Request("selDaiBunrui"),4))
	If aplngDBunruiCd = "" Or aplngDBunruiCd = "NOSELECT" Or aplngDBunruiCd = 0 Then
		'選択無しの場合
		aplngDBunruiCd = -1
	End If
	'中分類コード
	aplngCBunruiCd = Clng(Right(Request("selChuBunrui"),4))
	If aplngCBunruiCd = "" or aplngCBunruiCd = "NOSELECT" Or aplngCBunruiCd = 0 Then
		'選択無しの場合
		aplngCBunruiCd = -1
	End If
	'SEISSIONID
	apstrSessionID  = Session.SessionID
	'作成日付
	If Request("hidSysDate") = "" Then
		apstrSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	Else
		apstrSysDate = Request("hidSysDate")
	End If

	'表示件数
	apintKensu           = Request("selKensu")
	'検索方向
	apintKensakuHoukou   = Request("hidKensakuHoukou")
	'表示データ先頭
	apintRcdNumber       = Request("hidRcdNumber")
	'検索条件
	apintKensakuJyouken  = Request("radKensakuJyouken")
	apintKensakuJyouken2 = Request("radKensakuJyouken2")

	'棚卸日
	apintYear  = Request("selYear")
	apintMonth = Request("selMonth")
	apintDay   = Request("selDay")
	apstrTanaoroshiDay = apintYear & "/" & apintMonth & "/" & apintDay

	'決算日
	apintKessanbi    = Request("hidKessanbi")
	'月度フラグ
	apintGetsudoFlg  = Request("hidGetsudoFlg")
	'理論値表示区分
	apintRironchiKbn = 0+Request("hidRironchiHyoujiKbn")
	'店舗区分
	apintTenpoKbn    = Request("hidTenpoKbn")
	'店舗名称
	apstrTenpoNm     = Request("hidTenpoNm")

	'見出し数
	aplngMidashiCnt = Request("hidMidashiCnt")
	'明細数
	aplngMeisaiCnt  = Request("hidMeisaiCnt")
	'食材数
	aplngFoodCnt    = Request("hidFoodCnt")
	'食材CD表示、非表示
	apintCdDispKbn  = Request("radSyokuzaiCd")

	apstrPrcId   = SESSION("PROCID")

End sub
%>

<%
Function afGetTenpoCd()
'************************************************************************
'*  関数名　　　: Function afGetTenpoCd()
'*  機能概要　　: 店舗CDを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetTenpoCd = False
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcMode, Session("Wk_ComCD"), apstrLogonUserId, apintSelTenpoKbn, "", aplngKigyoCd, apintSelTenpoIdx)
	xSql = xSql & "       ) WK_選択店舗"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTenpoCd(common_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 99
			Exit Function
		Case SQL_SUCCESS
	End Select

	'店舗CDのｾｯﾄ
	aplngTenpoCd = xData(1,0)

	afGetTenpoCd = True

End Function
%>
