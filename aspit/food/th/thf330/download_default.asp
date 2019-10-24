<!-- download_default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../thf330/download_Control.asp"-->
<!--#INCLUDE FILE="../thf330/download_js.asp"-->
<!--#INCLUDE FILE="../thf330/download_default_View.asp"-->
<!--#INCLUDE FILE="../thf330/download_jyoken_View.asp"-->
<!--#INCLUDE FILE="../thf330/download_View.asp"-->

<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: download_default.asp
'*	機能概要		: 卸在庫実績ダウンロード：ダウンロード処理
'*	備考			: 
'*	更新履歴		: Rev 11.11.14 新規作成 by 高木
'************************************************************************

'■変数宣言
Dim apstrDefMonth		'--- 初期値(システム日付)(月)

Dim apintDefault_FcMode			'FCモード (0:通常、1:ｼﾞｰ本部、2:ｻﾞｰ本部、3:SVR)
Dim apintDefault_ShoriMode		'処理モード (0:初期表示時、1:『条件指定』押下時、2:『ﾊﾟﾀｰﾝ設定』押下時、3:『ﾀﾞｳﾝﾛｰﾄﾞ』押下時)
Dim apstrDefault_KitenDay		'基点日
Dim apstrDefault_ShimeDay		'締日
Dim apintDefault_GatsudoFlg		'月度フラグ

Dim apintReturnFlg		'--- 戻るﾎﾞﾀﾝ押下ﾌﾗｸﾞ

'/---画面項目---/
Dim apSelShiireList			'--- 選択仕入先
Dim apSelKigyoList			'--- 選択企業
Dim apSelEigyosyoList		'--- 営業所ﾃﾞｰﾀ
Dim apstrSelDaiBunrui		'--- 選択大分類
Dim apintDLPatternKbn		'--- DLﾊﾟﾀｰﾝ区分

'--- 食材ｺｰﾄﾞ
Dim apstrSyokuzaiCD
Dim apintrdoSyokuzaiCD
'--- 食材名
Dim apstrSyokuzaiNm
Dim apintradSyokuzaiNm
'--- 出力条件
Dim apintrdoOutputJyoken
Dim apintchkOutputJyoken_1
Dim apintchkOutputJyoken_2
'--- 基点日
Dim apstrBaseYearFrom
Dim apstrBaseMonthFrom
Dim apstrBaseDayFrom
Dim apstrBaseYearTo
Dim apstrBaseMonthTo
Dim apstrBaseDayTo
'--- 条件選択
Dim apintrdoAlertJyoken
'--- ％指定
Dim apstrPerYear
Dim apstrPerMonth
Dim apstrPerDay
Dim apintPercentFrom
Dim apintPercentTo
'--- 期間指定
Dim apstrKikanYFrom
Dim apstrKikanMonthFrom
Dim apstrKikanDayFrom
Dim apstrKikanYearTo
Dim apstrKikanMonthTo
Dim apstrKikanDayTo
'--- 入出庫日
Dim apstrNyushukkoYearFrom
Dim apstrNyushukkoMonthFrom
Dim apstrNyushukkoDayFrom
Dim apstrNyushukkoYearTo
Dim apstrNyushukkoMonthTo
Dim apstrNyushukkoDayTo
'--- 賞味期限
Dim apstrSyoumikigenYearFrom
Dim apstrSyoumikigenMonthFrom
Dim apstrSyoumikigenDayFrom
Dim apstrSyoumikigenYearTo
Dim apstrSyoumikigenMonthTo
Dim apstrSyoumikigenDayTo
'--- ﾛｯﾄ番号
Dim apstrLotNumFrom
Dim apstrLotNumTo
Dim apintrdoLotNum
'--- 入出庫日
Dim apintNyushukkoKbn
'--- DLﾊﾟﾀｰﾝ名
Dim apintDLPatternCD
Dim apstrDLFileName

Dim apstrSelEigyosyoIniVal	'--- 営業所ﾘｽﾄの初期表示(仕入先ﾛｸﾞｵﾝ時)
Dim apstrSelDLPatternTop	'--- DLﾊﾟﾀｰﾝﾘｽﾄのtop	


	'共通初期処理を実行
	Call asDownLoadInitialProcess()
	
	'HTMLを作成
	Call asCreateDownLoadDefaultHtml()


Sub asDownLoadInitialProcess()
'************************************************************************
'*  関数名		: Sub asDownLoadInitialProcess()
'*  版数		: 001
'*  機能概要	: ダウンロード共通の初期処理を実行
'*  引数		: 
'*  備考		:
'*	更新履歴	: Rev 11.11.14 新規作成 by 高木
'************************************************************************
Dim xSysDate	'ｼｽﾃﾑ日付

	xSysDate	= cfSetDatetime

	'共通変数の初期化
	apintDefault_ShoriMode  = 0
	apintDefault_FcMode     = CInt(Right(Session("PROCID") ,1))
	apstrDefault_KitenDay   = ""
	apstrDefault_ShimeDay   = ""
	apintDefault_GatsudoFlg = 0
	'共通引継値取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintDefault_ShoriMode = CInt(Trim(CStr(Request("hidShoriMode"))))
	End If
	If Trim(CStr(Request("hidFcMode"))) <> "" Then
		apintDefault_FcMode = CInt(Trim(CStr(Request("hidFcMode"))))
	End If
	If Trim(CStr(Request("hidKitenDay"))) <> "" Then
		apstrDefault_KitenDay = Trim(CStr(Request("hidKitenDay")))
	End If
	If Trim(CStr(Request("hidShimeDay"))) <> "" Then
		apstrDefault_ShimeDay = Trim(CStr(Request("hidShimeDay")))
	End If
	If Trim(CStr(Request("hidGatsudoFlg"))) <> "" Then
		apintDefault_GatsudoFlg = Trim(CStr(Request("hidGatsudoFlg")))
	End If

	apintReturnFlg = Trim(CStr(Request("hidReturnFlg")))
	If apintReturnFlg = "" Then
		apintReturnFlg = 0
	End If
	
	'--- ｾﾚｸﾄ（仕入先、企業、営業所、大分類）
	apSelShiireList		= Trim(CStr(Request("selCK_ShiireList")))
	apSelKigyoList		= Trim(CStr(Request("selCK_KigyoList")))
	apSelEigyosyoList	= Trim(CStr(Request("selCK_EigyosyoList")))
	apstrSelDaiBunrui	= Trim(CStr(Request("selDaiBunruiList")))
	If apSelShiireList = "" Then
		apSelShiireList = 0
	End If
	If apSelKigyoList = "" Then
		apSelKigyoList = 0
	End If
	If apSelEigyosyoList = "" Then
		apSelEigyosyoList = 9999
	End If
	If apstrSelDaiBunrui = "" Then
		apstrSelDaiBunrui = 0
	End If
	
	'--- DLﾊﾟﾀｰﾝ区分
	apintDLPatternKbn = Trim(CStr(Request("hidDLpatternKbn_" & Trim(CStr(Request("selDLPattern"))))))
	If apintDLPatternKbn = "" Then
		apintDLPatternKbn = 0
	End If
	
	'--- 食材ｺｰﾄﾞ
	apstrSyokuzaiCD		= Trim(CStr(Request("txtSyokuzaiCd")))
	apintrdoSyokuzaiCD	= Trim(CStr(Request("rdoSyokuzaiCD")))
	'--- 食材名
	apstrSyokuzaiNm		= Trim(CStr(Request("txtSyokuzaiNm")))
	apintradSyokuzaiNm	= Trim(CStr(Request("rdoSyokuzaiNm")))
	'--- 出力条件
	apintrdoOutputJyoken	= Trim(CStr(Request("rdoOutputJyoken")))
	apintchkOutputJyoken_1	= Trim(CStr(Request("chkOutputJyoken_1")))
	apintchkOutputJyoken_2	= Trim(CStr(Request("chkOutputJyoken_2")))
	'--- 基点日
	apstrBaseYearFrom	= Trim(CStr(Request("selBase_Year_From")))
	apstrBaseMonthFrom	= Trim(CStr(Request("selBase_Month_From")))
	apstrBaseDayFrom	= Trim(CStr(Request("selBase_Day_From")))
	apstrBaseYearTo		= Trim(CStr(Request("selBase_Year_To")))
	apstrBaseMonthTo	= Trim(CStr(Request("selBase_Month_To")))
	apstrBaseDayTo		= Trim(CStr(Request("selBase_Day_To")))
	'--- 条件選択
	apintrdoAlertJyoken = Trim(CStr(Request("rdoAlertJyoken")))
	'--- ％指定
	apstrPerYear		= Trim(CStr(Request("selPer_Year")))
	apstrPerMonth		= Trim(CStr(Request("selPer_Month")))
	apstrPerDay			= Trim(CStr(Request("selPer_Day")))
	apintPercentFrom	= Trim(CStr(Request("txtPercentFrom")))
	apintPercentTo		= Trim(CStr(Request("txtPercentTo")))
	'--- 期間指定
	apstrKikanYFrom		= Trim(CStr(Request("selKikanY_From")))
	apstrKikanMonthFrom	= Trim(CStr(Request("selKikanM_From")))
	apstrKikanDayFrom	= Trim(CStr(Request("selKikanD_From")))
	apstrKikanYearTo	= Trim(CStr(Request("selKikanY_To")))
	apstrKikanMonthTo	= Trim(CStr(Request("selKikanM_To")))
	apstrKikanDayTo		= Trim(CStr(Request("selKikanD_To")))
	'--- 入出庫日
	apstrNyushukkoYearFrom	= Trim(CStr(Request("selNyushukkoYear_From")))
	apstrNyushukkoMonthFrom	= Trim(CStr(Request("selNyushukkoMonth_From")))
	apstrNyushukkoDayFrom	= Trim(CStr(Request("selNyushukkoDay_From")))
	apstrNyushukkoYearTo	= Trim(CStr(Request("selNyushukkoYear_To")))
	apstrNyushukkoMonthTo	= Trim(CStr(Request("selNyushukkoMonth_To")))
	apstrNyushukkoDayTo		= Trim(CStr(Request("selNyushukkoDay_To")))
	'--- 賞味期限
	apstrSyoumikigenYearFrom	= Trim(CStr(Request("selSyoumikigenYear_From")))
	apstrSyoumikigenMonthFrom	= Trim(CStr(Request("selSyoumikigenMonth_From")))
	apstrSyoumikigenDayFrom		= Trim(CStr(Request("selSyoumikigenDay_From")))
	apstrSyoumikigenYearTo		= Trim(CStr(Request("selSyoumikigenYear_To")))
	apstrSyoumikigenMonthTo		= Trim(CStr(Request("selSyoumikigenMonth_To")))
	apstrSyoumikigenDayTo		= Trim(CStr(Request("selSyoumikigenDay_To")))
	'--- ﾛｯﾄ番号
	apstrLotNumFrom	= Trim(CStr(Request("txtLotNum_From")))
	apstrLotNumTo	= Trim(CStr(Request("txtLotNum_To")))
	apintrdoLotNum	= Trim(CStr(Request("rdoLotNum")))
	'--- 入出庫区分
	apintNyushukkoKbn = Trim(CStr(Request("selNyushukkoKbn")))
	'--- DLﾊﾟﾀｰﾝ
	apintDLPatternCD	= Trim(CStr(Request("selDLPattern")))
	apstrDLFileName		= Trim(CStr(Request("txtDlFileName")))
	
	'--- 食材ｺｰﾄﾞ
	If apstrSyokuzaiCD = "" Then
		apstrSyokuzaiCD = ""
	End If
	If apintrdoSyokuzaiCD = "" Then
		apintrdoSyokuzaiCD = 2
	End If
	'--- 食材名
	If apstrSyokuzaiNm = "" Then
		apstrSyokuzaiNm = ""
	End If
	If apintradSyokuzaiNm = "" Then
		apintradSyokuzaiNm = 1
	End If
	'--- 出力条件
	If apintrdoOutputJyoken = "" Then
		apintrdoOutputJyoken = 1
	End If
	If apintchkOutputJyoken_1 = "" Then
		apintchkOutputJyoken_1 = 0
	End If
	If apintchkOutputJyoken_2 = "" Then
		apintchkOutputJyoken_2 = 0
	End If
	'--- 基点日
	If apstrBaseYearFrom = "" Then
		apstrBaseYearFrom = Year(xSysDate)
	End If
	If apstrBaseMonthFrom = "" Then
		apstrBaseMonthFrom = Month(xSysDate)
	End If
	If apstrBaseDayFrom = "" Then
		apstrBaseDayFrom = Day(xSysDate)
	End If
	If apstrBaseYearTo = "" Then
		apstrBaseYearTo = ""
	End If
	If apstrBaseMonthTo = "" Then
		apstrBaseMonthTo = ""
	End If
	If apstrBaseDayTo = "" Then
		apstrBaseDayTo = ""
	End If
	'--- 条件選択
	If apintrdoAlertJyoken = "" Then
		apintrdoAlertJyoken = 1
	End If
	'--- ％指定
	If apstrPerYear = "" Then
		apstrPerYear = ""
	End If
	If apstrPerMonth = "" Then
		apstrPerMonth = ""
	End If
	If apstrPerDay = "" Then
		apstrPerDay = ""
	End If
	If apintPercentFrom = "" Then
		apintPercentFrom = ""
	End If
	If apintPercentTo = "" Then
		apintPercentTo = ""
	End If
	'--- 期間指定
	If apstrKikanYFrom = "" Then
		apstrKikanYFrom = ""
	End If
	If apstrKikanMonthFrom = "" Then
		apstrKikanMonthFrom = ""
	End If
	If apstrKikanDayFrom = "" Then
		apstrKikanDayFrom = ""
	End If
	If apstrKikanYearTo = "" Then
		apstrKikanYearTo = ""
	End If
	If apstrKikanMonthTo = "" Then
		apstrKikanMonthTo = ""
	End If
	If apstrKikanDayTo = "" Then
		apstrKikanDayTo = ""
	End If
	'--- 入出庫日
	If apstrNyushukkoYearFrom = "" Then
		apstrNyushukkoYearFrom = ""
	End If
	If apstrNyushukkoMonthFrom = "" Then
		apstrNyushukkoMonthFrom = ""
	End If
	If apstrNyushukkoDayFrom = "" Then
		apstrNyushukkoDayFrom = ""
	End If
	If apstrNyushukkoYearTo = "" Then
		apstrNyushukkoYearTo = ""
	End If
	If apstrNyushukkoMonthTo = "" Then
		apstrNyushukkoMonthTo = ""
	End If
	If apstrNyushukkoDayTo = "" Then
		apstrNyushukkoDayTo = ""
	End If
	'--- 賞味期限
	If apstrSyoumikigenYearFrom = "" Then
		apstrSyoumikigenYearFrom = ""
	End If
	If apstrSyoumikigenMonthFrom = "" Then
		apstrSyoumikigenMonthFrom = ""
	End If
	If apstrSyoumikigenDayFrom = "" Then
		apstrSyoumikigenDayFrom = ""
	End If
	If apstrSyoumikigenYearTo = "" Then
		apstrSyoumikigenYearTo = ""
	End If
	If apstrSyoumikigenMonthTo = "" Then
		apstrSyoumikigenMonthTo = ""
	End If
	If apstrSyoumikigenDayTo = "" Then
		apstrSyoumikigenDayTo = ""
	End If
	'--- ﾛｯﾄ番号
	If apstrLotNumFrom = "" Then
		apstrLotNumFrom = ""
	End If
	If apstrLotNumTo = "" Then
		apstrLotNumTo = ""
	End If
	If apintrdoLotNum = "" Then
		apintrdoLotNum = 1
	End If
	'--- 入出庫区分
	If apintNyushukkoKbn = "" Then
		apintNyushukkoKbn = 0
	End If
	'--- DLﾊﾟﾀｰﾝ
	If apintDLPatternCD = "" Then
		apintDLPatternCD = 0
	End If
	If apstrDLFileName = "" Then
		apstrDLFileName = ""
	End If

	
	'DB接続
	If cfConnectDatabase = False Then
		apstrMessage = MSG_ERR001
		Exit Sub
	End If
		
	'処理モード別の処理を実行
	Select Case apintDefault_ShoriMode
		Case 0	'初期表示時
			
''			'企業情報を取得
''			If Not afGetHiduke() Then
''				Call cfCloseDatabase
''				Exit Sub
''			End If
''			
''			Dim xTo
''	
''			'閉店の基点日を取得
''			Call csGetGetudoDate(apstrDefMonth,apstrDefault_ShimeDay,apintDefault_GatsudoFlg,apstrDefault_KitenDay,xTo)
''	
''			'店舗一覧をワークに登録
''			If Not cfCheckSelectBoxMaster(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), False) Then
''				apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
''				Exit sub
''			End If
''	
''			'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
''			If Not cfIsExsistTenpoList(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 0, apstrDefault_KitenDay, False) Then
''				'店舗リストが存在しません
''				apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
''				Exit Sub
''			End If
''
			'■選択リストの存在チェック
			If CStr(Session("wk_ComType")) = CON_SIIRE Then
			'--- 仕入先ﾛｸﾞｲﾝ時
			
				'--- 企業リストデータ
				If Not cfIsExsistCK_KigyoList(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 0, apstrDefault_KitenDay, False) Then
					'企業リストが存在しない
					apstrMessage = Replace(MSG_INF005, "{0}", "取引設定")
					Exit Sub
				End If

				'--- 営業所ﾘｽﾄの初期表示
				If Not afGetShiiresakiInitialVal() Then
					Call cfCloseDatabase
					Exit Sub
				End If
				'--- "選択なし"ﾛｸﾞｲﾝ時以外で、戻るﾎﾞﾀﾝ押下時でない場合の初期表示設定
				If Session("wk_BrcCd") <> 0 and apintReturnFlg = 0 Then
					apSelEigyosyoList = apstrSelEigyosyoIniVal
				End IF
				
			Else
			'--- 本部・店舗ﾛｸﾞｲﾝ時
			
				'--- 仕入先リストデータ
				If Not cfIsExsistCK_ShiiresakiList(apintDefault_FcMode, Session("wk_ComCd"), Session("wk_BrcCd"), Session("LogonId"), Session("wk_ComType"), 0, apstrDefault_KitenDay, False) Then
					'仕入先リストが存在しません
					apstrMessage = Replace(MSG_INF005, "{0}", "取引設定")
					Exit Sub
				End If
				
				'--- 大分類リストデータ
				If Not cfIsExsistDaiBunruiList2(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 0, apstrDefault_KitenDay, False) Then
					apstrMessage = MSG_ERR001
					Exit Sub
				End If
			End If
			
			
			'--- 営業所リストデータを取得
			If Not cfIsExsistCK_EigyosyoList(apintDefault_FcMode, Session("wk_ComCd"), Session("wk_BrcCd"), Session("LogonId"), Session("wk_ComType"), 0, apstrDefault_KitenDay, False) Then
				apstrMessage = MSG_ERR001
				Exit Sub
			End If

			'--- DLパターン一覧を取得
			If Not afGetDLPatternList() Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
		Case 1	'ダウンロード画面表示時

			'前画面で入力した検索条件をワークテーブルに登録する
			If Not afInsertDLJyokenToWorkTable() Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
			'ファイル作成バッチを起動
			If Not afExecuteBatch Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
	End Select
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub

Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 企業マスタの設定値を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*	更新履歴　: Rev 11.11.14 新規作成 by 高木
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrCreateDate
	Dim xstrKessanM		'決算月
	Dim xstrKessanD		'決算日
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintDefDay		'初期日付
	Dim xintGetsudo
	Dim xintDispDefYear		'初期表示年度
	Dim xintDispDefMonth	'初期表示年月度
	Dim xintDispDefDay		'初期表示年月日
    Dim xTemp
	
	afGetHiduke = False
	
	xstrCreateDate = cfSetDatetime()
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , ISNULL(M_企業修正.売上初期日付, 0)"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & Session("wk_ComCd")
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_DATA_NONE
			apstrMessage = Replace(MSG_INF005, "{0}", "企業")
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHiduke(default_Control.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apstrMessage = MSG_ERR001
			Exit Function
	End Select
	
	'取得企業情報をセット
	xstrKessanD   = Right("00" & xTempTbl(1,0),2)	'決算日
	xstrKessanM   = Right("00" & xTempTbl(0,0),2)	'決算月
	xintNendoFlg  = CInt(xTempTbl(2,0))				'年度ﾌﾗｸﾞ
	xintGetudoFlg = CInt(xTempTbl(3,0))				'月度ﾌﾗｸﾞ
	xintDefDay    = CInt(xTempTbl(4,0))				'初期日付
	
	'基点日の算出
	Call csGetGetudo(xstrCreateDate, xstrKessanD ,xintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, xstrKessanD, xintGetudoFlg, apstrDefault_KitenDay, xTemp)
	
	'初期表示年月日を算出
	xintDispDefDay = Format(DateAdd("d", (-1 * xintDefDay), xstrCreateDate), "yyyy/mm/dd")
	'初期表示月度を算出
	Call csGetGetudo(xintDispDefDay, xstrKessanD, xintGetudoFlg, xintDispDefMonth)
	'初期表示年度を算出
	xintDispDefYear = cfGetTaisyoNendo(xintDispDefMonth, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	
	'締日、月度フラグを保持
	apstrDefault_ShimeDay   = xstrKessanD
	apintDefault_GatsudoFlg = xintGetudoFlg
	apstrDefMonth			= xintDispDefMonth
	
	'正常終了
	afGetHiduke = True
	
End Function
%>
