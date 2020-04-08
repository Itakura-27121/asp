<!-- ouen_default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../tb/common/include.asp"-->
<!--#INCLUDE FILE="../tbf010/ouen_Control.asp"-->
<!--#INCLUDE FILE="../tbf010/ouen_View.asp"-->
<!--#INCLUDE FILE="../tbf010/ouen_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : ouen_default.asp
'*  機能概要    : 応援入力：応援入力画面
'*  備考        :
'*  更新履歴    : Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*              : Rev 14.5.22  勤怠日付切替対応 by 高木
'*              : Rev 15.5.22  未締なのに締済みとなってしまうバグ対応 by 高木
'*              : Rev 15.6.8   応援交通費対応 by 田中
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.8   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*  		    : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 16.4.5   No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 20.3.19  No.113  【保守】店舗部署設定マスタで登録した部署が勤怠入力の応援時画面にて表示されない不具合の改修の件 by 力久
'************************************************************************
Dim apintFcMode			'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apintTenpoKbn		'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apstrKitenDay		'基点日
Dim apstrShimeDay		'締日
Dim apintGatsudoFlg		'月度フラグ
Dim apstrDefDateY		'年月日初期値(年)
Dim apstrDefDateM		'年月日初期値(月)
Dim apstrDefDateD		'年月日初期値(日)
Dim apstrDefGatsudoY	'年月初期値(年)
Dim apstrDefGatsudoM	'年月初期値(月)
Dim apintWebModifyKbn	'WEB修正区分(0:修正可、1:PAのみ、2:修正不可、※店舗以外の場合常に0)
Dim apintFlagManageBusho'M_勤怠基本.部署管理単位(0:企業単位/1:店舗単位)

Dim apblnOnlyKigyoBusho         '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

Dim apintDispMaxCnt		'表示件数
Dim apintOnlyError		'エラーデータのみ表示
Dim apintSearchJyoken	'表示条件
Dim apstrYear			'対象期間(年)
Dim apstrMonth			'対象期間(月)
Dim apstrDay			'対象期間(日)

Dim apstrYear_To		'対象期間To(年)
Dim apstrMonth_To		'対象期間To(月)
Dim apstrDay_To			'対象期間To(日)


Dim apstrKigyo			'企業名
Dim apintInputTenpo		'入力店舗
Dim apstrTenpo			'店舗名
Dim apintShowShainKbn	'表示従業員(0:社員,1:PA,9:全て)
Dim apstrJyugyoin		'社員CD
Dim apintSortOrder		'表示
Dim apintOuenError		'応援先部署不明データ(1:含む/2:含まない)
Dim apintOuenDateF		'対象期間FROM
Dim apintOuenDateT		'対象期間TO

Dim apOuenPageHoukou	'検索方向
Dim apOuenMaxCount		'応援データ表示件数
Dim apOuenRcdNumber		'応援データレコード位置
Dim apOuenRcdCount		'応援データ数
Dim apOuenListTbl()		'応援データリスト
Dim apOuenSearchResult	'応援データ検索結果

Dim apstrDefaultDay		'-- 本日

Dim apJitenOverDataTbl()     '自店交通費上限値ｵｰﾊﾞｰﾃﾞｰﾀ
Dim apJitenOverDataCnt       '自店交通費上限値ｵｰﾊﾞｰﾃﾞｰﾀ数

'M_勤怠基本・時間表示方法
Const P_CON_TIMEDISP_10 = 1             '10進表示

'M_勤怠基本・部署管理単位
Const P_CON_BUSHO_MANAGE_FLAG_KIGYO = 0	'企業単位で管理
Const P_CON_BUSHO_MANAGE_FLAG_TENPO = 1	'店舗単位で管理

    '検索ボタン押下時処理
    If Request("hidShoriMode") = 2 Then
        If cfTryCLng(Trim(CStr(Request("hidPageHoukou"))), 0) = 0 Then
            'データ取得時アクセスログの出力
            Call csWriteAccessLog("応援入力")
        End If
    End If

	'共通初期処理
	Call asMainLogicOuen_Init()
	
	Select Case Request("hidShoriMode")
	Case 4

        Call csCollectOperationLog("削除処理")
		'削除処理
		Call asMainLogicOuen_Delete()
		
		'HTMLを作成
		Call asCreateOuenHtml(3)
	Case 3
        Call csCollectOperationLog("登録処理")
		'登録処理
		Call asMainLogicOuen_Save()
		
		'HTMLを作成
		Call asCreateOuenHtml(3)
	Case 2
        Call csCollectOperationLog("検索実行")
		'検索処理
		Call asMainLogicOuen_Search()
		
		'HTMLを作成
		Call asCreateOuenHtml(2)
	Case Else
        Call csCollectOperationLog("初期表示")
		'HTMLを作成
		Call asCreateOuenHtml(1)
	End Select

Sub asMainLogicOuen_Init()
'************************************************************************
'*  関数名      : Sub asMainLogicOuen_Init
'*  機能概要    : 初期画面用の処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*              : Rev 14.5.22  勤怠日付切替対応 by 高木
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.8   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 15.10.7  №15_035 店舗ごとに部署作成・時間表記対応 店舗部署チェックの共通関数への引数を修正 by 藤本
'************************************************************************
Dim xGetsudoYM		'月度
Dim xEndDay			'月度終了日
Dim xKintaiKihonCnt
Dim xKintaiKihonTbl()

Dim xDefaultDay
	
	'変数初期化
	apintFcMode			 = CLng(Right(Session("PROCID") ,1))
	apintTenpoKbn		 = 9	'店舗+本部+配送
	apintDispMaxCnt		 = cfTryCLng(Trim(CStr(Request("selDispMaxCnt"))), 10)
	apintOnlyError		 = cfTryCLng(Trim(CStr(Request("chkOnlyError"))), 0)
	apintSearchJyoken	 = cfTryCLng(Trim(CStr(Request("rdoSearchJyoken"))), 1)
	apstrKigyo			 = cfNullToDefault(Trim(CStr(Request("selKigyo"))), "0")
	apintInputTenpo		 = cfTryCLng(Trim(CStr(Request("rdoInputTenpo"))), 1)
	apstrTenpo			 = cfNullToDefault(Trim(CStr(Request("selTenpo"))), "0")
	apintShowShainKbn	 = cfTryCLng(Trim(CStr(Request("rdoShowShainKbn"))), 9)
	apstrJyugyoin		 = cfNullToDefault(Trim(CStr(Request("txtJyugyoin"))), "")
	apintSortOrder		 = cfTryCLng(Trim(CStr(Request("rdoSortOrder"))), 1)

	apintOuenError		 = cfTryCLng(Trim(CStr(Request("rdoInputOuenErr"))), 1)'1:含む/2:含まない
	apintFlagManageBusho = cfTryCLng(Trim(CStr(Request("idBushoSelectorDummy_FlagManageBusho"))),0)'0:企業単位/1:店舗単位
    
    If (apintSortOrder = 1 and apintOuenError = 1) Then
        apintOuenDateF   = cfNullToDefault(Trim(CStr(Request("selYear"))), "") & "/" & cfNullToDefault(Trim(CStr(Request("selMonth"))), "") & "/" & cfNullToDefault(Trim(CStr(Request("selDay"))), "")
        apintOuenDateT   = cfNullToDefault(Trim(CStr(Request("selYear_To"))), "") & "/" & cfNullToDefault(Trim(CStr(Request("selMonth_To"))), "") & "/" & cfNullToDefault(Trim(CStr(Request("selDay_To"))), "")
    End If

	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogicOuen_Init(ouen_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	'締日・月度フラグ・月度・月度開始日・月度終了日の取得
	If Not(afGetGatsudoDay(Session("wk_ComCd"), cfSetDatetime(), 0, apstrShimeDay, apintGatsudoFlg, xGetsudoYM, apstrKitenDay, xEndDay)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
'▼ Rev 14.5.22 勤怠日付切替対応 add 高木
	'■日付取得
	If Not afGetHiduke(xDefaultDay) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	apstrDefaultDay=xDefaultDay
'▲ Rev 14.5.22 add 高木
	
	apstrDefDateY	 = CStr(Year(Now))
	apstrDefDateM	 = Right("0" & Month(Now), 2)
''	apstrDefDateD	 = Right("0" & Day(Now), 2)
	apstrDefDateD	 = Right(apstrDefaultDay, 2)	'-- Rev 14.5.22 勤怠日付切替対応 edit 高木
	apstrDefGatsudoY = Left(xGetsudoYM, 4)
	apstrDefGatsudoM = Right(xGetsudoYM, 2)
	apstrYear		 = cfNullToDefault(Trim(CStr(Request("selYear"))),  cfIIf(apintSearchJyoken = 1, apstrDefGatsudoY, apstrDefDateY))
	apstrMonth		 = cfNullToDefault(Trim(CStr(Request("selMonth"))), cfIIf(apintSearchJyoken = 1, apstrDefGatsudoM, apstrDefDateM))
	apstrDay		 = cfNullToDefault(Trim(CStr(Request("selDay"))), apstrDefDateD)
	

	apstrYear_To    = cfNullToDefault(Trim(CStr(Request("selYear_To"))), apstrDefDateY)
	apstrMonth_To   = cfNullToDefault(Trim(CStr(Request("selMonth_To"))), apstrDefDateM)
	apstrDay_To     = cfNullToDefault(Trim(CStr(Request("selDay_To"))), apstrDefDateD)


	'セレクト・検索レイヤ用共通必須処理
	If Not cfCheckSelectBoxMaster(apintFcMode, Session("wk_ComCd"), Session("LogonId"), False) Then
		apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Call cfCloseDatabase
		Exit sub
	End If
	If apintFcMode = 1 Then
		'企業リストの存在チェック
		If Not cfIsExsistKigyoList(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrKitenDay, False) Then
			apstrMessage = Replace(MSG_INF005, "{0}", "企業")
			Call cfCloseDatabase
			Exit sub
		End If
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrKitenDay, False) Then
		apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Call cfCloseDatabase
		Exit sub
	End If
	
	'部署リストの存在チェック
	If Not cfIsExistBushoList_Tbf010_Param(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrKitenDay, False) Then
		apstrMessage = Replace(MSG_INF005, "{0}", "部署")
		Call cfCloseDatabase
		Exit sub
	End If
    
    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho_Tbf010(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrKitenDay, apblnDegugMode, apblnOnlyKigyoBusho) Then
        apstrMessage = MSG_ERR001
        Call cfCloseDatabase
        Exit Sub
    End If
	
	If Trim(CStr(Session("wk_ComType"))) = CON_TENPO Then
		'勤怠基本マスタ取得
		If Not(afGetKintaiKihon(Session("wk_ComCd"), Session("wk_BrcCd"), xKintaiKihonCnt, xKintaiKihonTbl)) Then
			Call cfCloseDatabase
			Exit sub
		End If
		apintWebModifyKbn = CLng(xKintaiKihonTbl(5, 0))
	Else
		apintWebModifyKbn = 0
	End If
	
	'ボタン表示
	apblnShowActionBtn = True
	
	Call cfCloseDatabase
	
End Sub

Function afGetHiduke(ByRef rDefaultDay)
'************************************************************************
'*  関数名　　　  : Function afGetHiduke()
'*  機能概要　　  : 日付取得処理
'*  引数　　　　  : ByRef rDefaultDay      :取得の本日(OUT)
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 14.5.22 新規作成（勤怠日付切替対応） by 高木
'*                : Rev 14.7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*	              : Rev 15.8.28 自動チェックツールの判定箇所を修正 by 力久
'*  		      : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xSql 
Dim xData()
Dim xCnt
Dim xSystemDate
Dim xKigyoCd
Dim xSystemDate2
Dim xFcTenpoFlg    '勤怠基本マスタのFC店舗設定(0:なし、企業CD:あり)
Dim xResultCode
Dim xIsSystemRetryPossible
        	
	afGetHiduke = False
	
	'ｼﾞｰﾛｸﾞｲﾝ時は取得する勤怠基本ﾏｽﾀの企業CDを取得
	'ｼﾞｰ企業が勤怠基本が無い または FC店舗設定をみない場合、参照する企業設定を取得する
	If 	CLng(Right(Session("PROCID"),1)) = 1 Then
		
		xSql = ""
		xSql = xSql & " SELECT  "
		xSql = xSql & " 	M_店舗.企業CD "
		xSql = xSql & " FROM M_店舗 "
		'==店舗詳細===============================================================
		xSql = xSql & " 	LEFT JOIN M_店舗詳細  "
		xSql = xSql & " 	       ON M_店舗.企業CD = M_店舗詳細.企業CD  "
		xSql = xSql & "           AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
		'==企業修正===============================================================
		xSql = xSql & " 	LEFT JOIN M_企業修正 "
		xSql = xSql & "            ON M_店舗.企業CD = M_企業修正.企業CD "
		'==FC企業修正=============================================================
		xSql = xSql & " 	LEFT JOIN ( "
		xSql = xSql & " 	           SELECT 企業CD,FC店舗設定 "
		xSql = xSql & " 	             FROM M_企業修正 "
		xSql = xSql & " 	            WHERE 企業CD =" & CLng(Trim(CStr(Session("wk_ComCD"))))
		xSql = xSql & " 	          )FC企業修正 "
		xSql = xSql & "            ON M_店舗.FCｵｰﾅｰ企業CD = FC企業修正.企業CD "
		'==WHERE句================================================================
		xSql = xSql & " WHERE "
		xSql = xSql & "       M_店舗.企業CD <> " & CLng(Trim(CStr(Session("wk_ComCD"))))
		xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD = " & CLng(Trim(CStr(Session("wk_ComCD"))))
		xSql = xSql & "   AND (FC企業修正.FC店舗設定 = 0 OR FC企業修正.FC店舗設定 IS NULL) "
		xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'  "
		xSql = xSql & "        THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & " 	   ELSE '9999/99/99' END)>= '" & Format(now, "yyyy/mm/dd") & "' "
		xSql = xSql & " ORDER BY M_店舗.企業CD "

        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetHiduke(ouen_default.asp)", SESSION("PROCID"), apblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            xKigyoCd = xData(0,0)
        Case SQL_DATA_NONE
            xKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apstrMessage = MSG_ERR001
            Else
                apstrMessage = MSG_ERR057
            End If
            Exit Function
        End Select

	Else
		If Not afGetFCExistKintaiKihon(xFcTenpoFlg,xIsSystemRetryPossible) Then
            If xIsSystemRetryPossible Then
                apstrMessage = MSG_ERR001
            Else
                apstrMessage = MSG_ERR057
            End If
			Exit Function
		Else
			If Clng(xFcTenpoFlg) = 0 Then
				xKigyoCd =  CLng(Trim(CStr(Session("wk_ComCD"))))
			Else
				xKigyoCd = Clng(xFcTenpoFlg)
			End If
		End If
	End If
		
	xSql = ""
	xSql = xSql & " SELECT 締日, "
	xSql = xSql & "        日付切替時刻, "
	xSql = xSql & "        月度ﾌﾗｸﾞ, "
	xSql = xSql & "        日付切替区分 "
	xSql = xSql & "   FROM M_勤怠基本 "
	xSql = xSql & "  WHERE 企業CD = " & xKigyoCd

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetHiduke(ouen_default.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apstrMessage = MSG_ERR001
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

	'■本日日付を取得（※日付切替区分対応） 
	xSystemDate2 = cfSetDatetime

    If xData(1,0) = "00:00" Then
        xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
    Else        
        If xData(3,0) = "0" Then
            If Format(xSystemDate2,"HH:NN") < xData(1,0) Then
                xSystemDate = Format(DateAdd("d", -1, xSystemDate2),"YYYY/MM/DD")
            Else                
                xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
            End If            
        Else
            If Format(xSystemDate2,"HH:NN") < xData(1,0) Then
                xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
            Else
                xSystemDate = Format(DateAdd("d", 1, xSystemDate2),"YYYY/MM/DD")
            End If            
        End If    
    End If

	rDefaultDay = xSystemDate

	afGetHiduke = True
			
End Function

Sub asMainLogicOuen_Search()
'************************************************************************
'*	関数名			: Sub asMainLogicOuen_Search
'*	機能概要		: 検索処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogicOuen_Init(ouen_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	'応援データリストの取得
    apOuenPageHoukou	 = cfTryCLng(Trim(CStr(Request("hidPageHoukou"))), 0)
	apOuenMaxCount		 = cfTryCLng(Trim(CStr(Request("hidDispMaxCnt"))), apintDispMaxCnt)
	apOuenRcdNumber		 = Request("hidRcdNumber")
	If Not(afGetOuenList(apOuenPageHoukou, apOuenMaxCount, apOuenRcdNumber, apOuenRcdCount, apOuenListTbl, apOuenSearchResult)) Then
		Call cfCloseDatabase
		Exit Sub
	End If

	Call cfCloseDatabase
	
    If apOuenPageHoukou = 0 And apstrMessage = "" Then
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("応援入力")
    End If

End Sub

Sub asMainLogicOuen_Save()
'************************************************************************
'*	関数名			: Sub asMainLogicOuen_Save
'*	機能概要		: 登録処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.5.22  未締なのに締済みとなってしまうバグ対応 by 高木
'*                  : Rev 15.6.8   応援交通費対応 by 田中
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.08 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xlngKigyoCd				'企業CD
Dim xintTenpoCd				'応援元店舗CD
Dim xintShainCd				'社員CD
Dim xintShainKbn			'社員区分(0:社員,1:パート,2:アルバイト)
Dim xstrNengappi			'年月日
Dim xstrKeyOuenTimeF		'応援開始時刻(キー)
Dim xstrKeyOuenTimeT		'応援終了時刻(キー)
Dim xintSakiTenpoCd			'応援先店舗CD
Dim xintSakiTenpoIndex	    '応援先店舗表示順
Dim xintSakiBushoCd			'応援先部署
Dim xlngTravelCost			'交通費
Dim xintTravelCostKbn		'交通費区分
Dim xstrOuenTimeF			'応援開始時刻
Dim xstrOuenTimeT			'応援終了時刻
Dim xShainDataTbl()			'社員データ
Dim xCurrentTimeListCnt		'現在の勤怠応援データ数
Dim xCurrentTimeListTbl()	'現在の勤怠応援データリスト
Dim xtmpOuenTimeF
Dim xtmpOuenTimeT
Dim xtmpKintaiTimeF
Dim xtmpKintaiTimeT
Dim xlngJitenKotuhi         '自店交通費


Dim xHour
Dim xMinute
Dim xShimeDay
Dim xGatsudoFlg
Dim xGetsudoYM
Dim xBeginDay
Dim xEndDay
Dim xKintaiShimeDay
Dim xTankaTenpoCd
Dim xResult
Dim xIsEditable
Dim xIdx
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogicOuen_Init(ouen_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	xlngKigyoCd = CLng(Request("hidKigyoCd"))
	xintTenpoCd = CLng(Request("selSubOuenMotoTenpo"))
	If CLng(Request("hidMode")) = 0 Then
		xintShainCd = CLng(Request("selSubShain"))
		xstrNengappi = Trim(Request("selSubDate"))
		xstrKeyOuenTimeF = ""
		xstrKeyOuenTimeT = ""
	Else
		xintShainCd = CLng(Request("hidShainCd"))
		xstrNengappi = Trim(Request("hidNengappi"))
		xstrKeyOuenTimeF = Trim(Request("hidOuenTimeFrom"))
		xstrKeyOuenTimeT = Trim(Request("hidOuenTimeTo"))
	End If

	xintSakiTenpoIndex = cfTryCLng(Request("selSubOuenSakiTenpoCd"), 0)

    xintSakiTenpoCd = cfTryCLng(Request("hidOuenSakiTenpoCd"), 0)

    If (xintSakiTenpoCd = 0) Then
        '表示順⇒店舗CDに変換する
	    If Not(afGetTenpoCd(xlngKigyoCd, xintSakiTenpoIndex, xintSakiTenpoCd)) Then
		    Call cfCloseDatabase
		    Exit Sub
	    End If
    End If

	If Not(afGetShainData(xlngKigyoCd, xintShainCd, xstrNengappi, xShainDataTbl)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	xintShainKbn = CLng(xShainDataTbl(0, 0))
	xintSakiBushoCd = CLng(Right(Trim(Request("selSubOuenSakiBusho")), 4))
	If (CLng(xShainDataTbl(1, 0)) = xintSakiTenpoCd) AND (CLng(xShainDataTbl(2, 0)) = xintSakiBushoCd) Then
		'自所属への応援は不可
		apstrMessage = MSG_ERR034
		Call cfCloseDatabase
		Exit Sub
	End If
	xlngTravelCost = CLng(Request("txtSubTravelCost"))
	xintTravelCostKbn = CLng(Request("rdoSubTravelCostKbn"))
	xstrOuenTimeF = Trim(Request("txtSubOuenTimeF"))
	xstrOuenTimeT = Trim(Request("txtSubOuenTimeT"))
	xlngJitenKotuhi = CLng(Request("txtJitenKotuhi"))

	'WEB修正区分チェック
	Select Case apintWebModifyKbn
	Case 0	'修正可
	Case 1	'P/Aのみ修正可
		If xintShainKbn = 0 Then
			apstrMessage = "店舗では入力できません。"
			Call cfCloseDatabase
			Exit Sub
		End If
	Case 2	'修正不可
		apstrMessage = "店舗では入力できません。"
		Call cfCloseDatabase
		Exit Sub
	End Select
	
	'締日・月度フラグ・月度・月度開始日・月度終了日の取得
	If Not(afGetGatsudoDay(xlngKigyoCd, xstrNengappi, cfIIf(xintShainKbn = 0, 0, 1), xShimeDay, xGatsudoFlg, xGetsudoYM, xBeginDay, xEndDay)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	'勤怠締日の取得
	If Not(afGetKintaiShimeDay(xlngKigyoCd, xintTenpoCd, xintShainKbn, xKintaiShimeDay)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	xIsEditable = True
	'勤怠締チェック
	If Not(afCheckKintaiShime(xlngKigyoCd, xintTenpoCd, xintShainKbn, xstrNengappi, xIsEditable)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	If Not(xIsEditable) Then
		If xintShainKbn = 0 Then
			apstrMessage = Replace(Replace(MSG_ERR035, "{0}", "社員"), "{1}", xKintaiShimeDay)
		Else
			apstrMessage = Replace(Replace(MSG_ERR035, "{0}", "パート･アルバイト"), "{1}", xKintaiShimeDay)
		End If
		Call cfCloseDatabase
		Exit Sub
	End If
	'勤怠入力制御マスタチェック
	If Not(afCheckKintaiControl(xlngKigyoCd, xintTenpoCd, xintShainKbn, xstrNengappi, xIsEditable)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	If Not(xIsEditable) Then
		apstrMessage = Replace(MSG_ERR038, "{0}", xstrNengappi)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'登録処理
	If Not(afInsertCurrent(xlngKigyoCd, xintShainCd, xstrNengappi, xlngJitenKotuhi)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	If Not(afGetCurrentTimeList(xCurrentTimeListCnt, xCurrentTimeListTbl)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	If CLng(xCurrentTimeListTbl(0, 0)) <> 0 Then
		apstrMessage = Replace(MSG_INF006, "{0}", "勤怠ファイル")
		Call cfCloseDatabase
		Exit Sub
	End If
	'Call asOutputDebugModeLogMessage("IsNull(xCurrentTimeListTbl(2, 0))=" & IsNull(xCurrentTimeListTbl(2, 0)))
	If Not(IsEmpty(xCurrentTimeListTbl(1, 0))) And Not(IsNull(xCurrentTimeListTbl(1, 0))) And xCurrentTimeListTbl(1, 0) <> "" And _
	   Not(IsEmpty(xCurrentTimeListTbl(2, 0))) And Not(IsNull(xCurrentTimeListTbl(2, 0))) And xCurrentTimeListTbl(2, 0) <> "" Then
		xtmpKintaiTimeF = CStr(xCurrentTimeListTbl(1, 0))
		xtmpKintaiTimeT = CStr(xCurrentTimeListTbl(2, 0))
		'Call csOutputLogTxt(err.number, "xtmpKintaiTimeF=[" + xtmpKintaiTimeF + "] xtmpKintaiTimeT=[" + xtmpKintaiTimeT + "]", "Debug", P_CON_LOG_NAME)
		If xtmpKintaiTimeF > xtmpKintaiTimeT Then
			Call csConvertTimeToHM(xtmpKintaiTimeT, xHour, xMinute)
			xtmpKintaiTimeT = CStr(CLng(xHour) + 24) & ":" & xMinute
		End If
		'応援時間の勤怠時間内チェック
		If xtmpKintaiTimeF > xstrOuenTimeF Then
			Call csConvertTimeToHM(xstrOuenTimeF, xHour, xMinute)
			xtmpOuenTimeF = CStr(CLng(xHour) + 24) & ":" & xMinute
		Else
			xtmpOuenTimeF = xstrOuenTimeF
		End If
		If xtmpKintaiTimeF > xstrOuenTimeT Then
			Call csConvertTimeToHM(xstrOuenTimeT, xHour, xMinute)
			xtmpOuenTimeT = CStr(CLng(xHour) + 24) & ":" & xMinute
		Else
			xtmpOuenTimeT = xstrOuenTimeT
		End If
		If (xtmpKintaiTimeF > xtmpOuenTimeF) Or (xtmpKintaiTimeT < xtmpOuenTimeF) Or (xtmpKintaiTimeF > xtmpOuenTimeT) Or (xtmpKintaiTimeT < xtmpOuenTimeT) Or (xtmpOuenTimeF >= xtmpOuenTimeT) Then
			apstrMessage = Replace(Replace(MSG_ERR031, "{0}", CStr(xCurrentTimeListTbl(1, 0)) ), "{1}", CStr(xCurrentTimeListTbl(2, 0)) )
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	If xCurrentTimeListCnt > 1 Then
		For xIdx = 1 To UBound(xCurrentTimeListTbl, 2)
			If CStr(xCurrentTimeListTbl(1, xIdx)) <> xstrKeyOuenTimeF Then
				'応援開始時間の重複チェック
				If CStr(xCurrentTimeListTbl(1, xIdx)) = xstrOuenTimeF Then
					apstrMessage = Replace(Replace(Replace(MSG_ERR032, "{0}", CStr(xintShainCd)), "{1}", xstrNengappi), "{2}", xstrOuenTimeF)
					Call cfCloseDatabase
					Exit Sub
				End If
			End If
		Next
	End If
	If CLng(Request("hidMode")) = 0 Then
		'新規登録モード
		If Not(afInsertOuenData(xlngKigyoCd, xintShainCd, xintShainKbn, xstrNengappi _
			, xintSakiTenpoCd, xintSakiBushoCd, xlngTravelCost, xintTravelCostKbn, xstrOuenTimeF, xstrOuenTimeT)) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Else
		'更新モード
		If Not(afUpdateOuenData(xlngKigyoCd, xintShainCd, xstrNengappi, xstrKeyOuenTimeF, xstrKeyOuenTimeT _
			, xintSakiTenpoCd, xintSakiBushoCd, xlngTravelCost, xintTravelCostKbn, xstrOuenTimeF, xstrOuenTimeT)) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	
	'WM_単価時間設定にデータ登録を行う
	If Not(afGetTankaTenpoCd(xintTenpoCd, xTankaTenpoCd)) Then
		Call cfCloseDatabase
		Exit Sub
	End If

	If Not(cfKintaiCommon_RegistTankaSettingWork(apstrSessionId, apstrCreateDate, xlngKigyoCd, xTankaTenpoCd, xBeginDay, xEndDay, False)) Then
        If (apblnRetryPossible_tb) Then
        'リトライ可
            apstrMessage = MSG_ERR001
        Else
        'リトライ不可
            apstrMessage = MSG_ERR057
        End If  
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'勤怠データ更新共通処理
	xResult = cfKintaiDataUpdate(G_CON_TB_PROC_FLAG_KINTAI, apstrSessionId, apstrCreateDate, Session("LogonId"), xlngKigyoCd, xintShainCd, xstrNengappi, "", "", "", "", "", False)
	Select Case xResult
	Case G_CON_TB_RETURN_VAL_SUCCESS
		'正常終了
		apstrMessage = MSG_INF001

        '自店交通費上限値ﾁｪｯｸし、ﾒｯｾｰｼﾞを生成する
        Call afGetJitenOverData(apJitenOverDataTbl, apJitenOverDataCnt)

	Case G_CON_TB_RETURN_VAL_SHIME_ZUMI
		'勤怠締済
		If xintShainKbn = 0 Then
			apstrMessage = Replace(Replace(MSG_ERR035, "{0}", "社員"), "{1}", xKintaiShimeDay)
		Else
			apstrMessage = Replace(Replace(MSG_ERR035, "{0}", "パート･アルバイト"), "{1}", xKintaiShimeDay)
		End If
		Call cfCloseDatabase
		Exit Sub
	Case G_CON_TB_RETURN_VAL_NODATA
		'勤怠データ無し
		apstrMessage = Replace(Replace(MSG_ERR031, "{0}", CStr(xCurrentTimeListTbl(1, 0)) ), "{1}", CStr(xCurrentTimeListTbl(2, 0)) )
		Call cfCloseDatabase
		Exit Sub
	Case G_CON_TB_RETURN_VAL_OUEN_OVERLAP
		'応援データ重複
		apstrMessage = Replace(Replace(MSG_ERR033, "{0}", CStr(xintShainCd)), "{1}", xstrNengappi)
		Call cfCloseDatabase
		Exit Sub
	Case G_CON_TB_RETURN_VAL_SHIFT_OVERLAP
		'シフト重複
		apstrMessage = "シフト重複のため処理できません。"
		Call cfCloseDatabase
		Exit Sub
	Case G_CON_TB_RETURN_VAL_KAKUNINZUMI
		'勤怠確認済み
		apstrMessage = "勤怠確認済みのため処理できません。"
		Call cfCloseDatabase
		Exit Sub
	Case G_CON_TB_RETURN_VAL_DAKOKUERR
		'打刻マージエラー
		apstrMessage = "打刻マージエラーのため処理できません。"
		Call cfCloseDatabase
		Exit Sub
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        'その他エラー（リトライ可）
		apstrMessage = MSG_ERR001
		Call cfCloseDatabase
		Exit Sub
    Case G_CON_RESULT_CODE_NG
        'その他エラー（リトライ不可）
		apstrMessage = MSG_ERR057
		Call cfCloseDatabase
		Exit Sub
	Case Else
		'その他エラー
		apstrMessage = MSG_ERR001
		Call cfCloseDatabase
		Exit Sub
	End Select
	
	Call cfCloseDatabase
	
End Sub

Sub asMainLogicOuen_Delete()
'************************************************************************
'*	関数名			: Sub asMainLogicOuen_Delete
'*	機能概要		: 削除処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.6.8   応援交通費対応 by 田中
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xlngKigyoCd				'企業CD
Dim xintTenpoCd				'応援元店舗CD
Dim xintShainCd				'社員CD
Dim xintShainKbn			'社員区分(0:社員,1:パート,2:アルバイト)
Dim xstrNengappi			'年月日
Dim xstrKeyOuenTimeF		'応援開始時刻(キー)
Dim xstrKeyOuenTimeT		'応援終了時刻(キー)
Dim xShainDataTbl()			'社員データ
Dim xShimeDay
Dim xGatsudoFlg
Dim xGetsudoYM
Dim xBeginDay
Dim xEndDay
Dim xKintaiShimeDay
Dim xTankaTenpoCd
Dim xResult
Dim xlngJitenKotuhi         '自店交通費
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogicOuen_Init(ouen_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	xlngKigyoCd = CLng(Request("hidKigyoCd"))
	xintTenpoCd = CLng(Request("selSubOuenMotoTenpo"))
	xintShainCd = CLng(Request("hidShainCd"))
	xstrNengappi = Trim(Request("hidNengappi"))
	xstrKeyOuenTimeF = Trim(Request("hidOuenTimeFrom"))
	xstrKeyOuenTimeT = Trim(Request("hidOuenTimeTo"))
	xlngJitenKotuhi = Trim(Request("txtJitenKotuhi"))
	If Not(afGetShainData(xlngKigyoCd, xintShainCd, xstrNengappi, xShainDataTbl)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	xintShainKbn = CLng(xShainDataTbl(0, 0))
	'締日・月度フラグ・月度・月度開始日・月度終了日の取得
	If Not(afGetGatsudoDay(xlngKigyoCd, xstrNengappi, cfIIf(xintShainKbn = 0, 0, 1), xShimeDay, xGatsudoFlg, xGetsudoYM, xBeginDay, xEndDay)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	'勤怠締日の取得
	If Not(afGetKintaiShimeDay(xlngKigyoCd, xintTenpoCd, xintShainKbn, xKintaiShimeDay)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'削除処理
	
	'現在分登録
	If Not(afInsertCurrent(xlngKigyoCd, xintShainCd, xstrNengappi, xlngJitenKotuhi)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	'今回分削除
	If Not(afDeleteOuenData(xlngKigyoCd, xintShainCd, xstrNengappi, xstrKeyOuenTimeF, xstrKeyOuenTimeT)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'WM_単価時間設定にデータ登録を行う
	If Not(afGetTankaTenpoCd(xintTenpoCd, xTankaTenpoCd)) Then
		Call cfCloseDatabase
		Exit Sub
	End If

	If Not(cfKintaiCommon_RegistTankaSettingWork(apstrSessionId, apstrCreateDate, xlngKigyoCd, xTankaTenpoCd, xBeginDay, xEndDay, False)) Then
        If (apblnRetryPossible_tb) Then
        'リトライ可
            apstrMessage = MSG_ERR001
        Else
        'リトライ不可
            apstrMessage = MSG_ERR057
        End If  		
        Call cfCloseDatabase
		Exit Sub
    End If
	
	'勤怠データ更新共通処理
	xResult = cfKintaiDataUpdate(G_CON_TB_PROC_FLAG_KINTAI, apstrSessionId, apstrCreateDate, Session("LogonId"), xlngKigyoCd, xintShainCd, xstrNengappi, "", "", "", "", "", False)
	Select Case xResult
	Case G_CON_TB_RETURN_VAL_SUCCESS
		'正常終了
		apstrMessage = MSG_INF002

        '自店交通費上限値ﾁｪｯｸし、ﾒｯｾｰｼﾞを生成する
        Call afGetJitenOverData(apJitenOverDataTbl, apJitenOverDataCnt)

	Case G_CON_TB_RETURN_VAL_SHIME_ZUMI
		'勤怠締済
		If xintShainKbn = 0 Then
			apstrMessage = Replace(Replace(MSG_ERR035, "{0}", "社員"), "{1}", xKintaiShimeDay)
		Else
			apstrMessage = Replace(Replace(MSG_ERR035, "{0}", "パート･アルバイト"), "{1}", xKintaiShimeDay)
		End If
		Call cfCloseDatabase
		Exit Sub
	Case G_CON_TB_RETURN_VAL_SHIFT_OVERLAP
		'シフト重複
		apstrMessage = "シフト重複のため処理できません。"
		Call cfCloseDatabase
		Exit Sub
	Case G_CON_TB_RETURN_VAL_KAKUNINZUMI
		'勤怠確認済み
		apstrMessage = "勤怠確認済みのため処理できません。"
		Call cfCloseDatabase
		Exit Sub
	Case G_CON_TB_RETURN_VAL_DAKOKUERR
		'打刻マージエラー
		apstrMessage = "打刻マージエラーのため処理できません。"
		Call cfCloseDatabase
		Exit Sub
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        'その他エラー（リトライ可）
		apstrMessage = MSG_ERR001
		Call cfCloseDatabase
		Exit Sub

    Case G_CON_RESULT_CODE_NG
        'その他エラー（リトライ不可）
		apstrMessage = MSG_ERR057
		Call cfCloseDatabase
		Exit Sub	
    
    Case Else
		'その他エラー
		apstrMessage = MSG_ERR001
		Call cfCloseDatabase
		Exit Sub
	End Select
	
	
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afGetFCExistKintaiKihon(ByRef rFcTenpoFlg,ByRef rIsSystemRetryPossible)
'************************************************************************
'*  関数名　　　  : Function afGetFCExistKintaiKihon()
'*  機能概要　　  : 勤怠基本マスタのFC店舗設定を取得
'*  引数　　　　  : rFcTenpoFlg(OUT),rIsSystemRetryPossible(OUT)
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*  		      : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xSql
Dim xWhere
Dim xCnt
Dim xList()
Dim xResultCode

	afGetFCExistKintaiKihon = False
	
	xSql = ""
	xSql = xSql & "SELECT M_勤怠基本.企業CD "
	xSql = xSql & "  FROM M_勤怠基本 "
	xSql = xSql & " INNER JOIN M_企業修正 "
	xSql = xSql & "    ON M_勤怠基本.企業CD = M_企業修正.企業CD "	
	xWhere = ""
	xWhere = xWhere & " WHERE M_勤怠基本.企業CD IN " 
	xWhere = xWhere & "		 (SELECT FCｵｰﾅｰ企業CD FROM M_店舗 "
	xWhere = xWhere & "		   WHERE 企業CD = " & CLng(Trim(CStr(Session("wk_ComCD"))))
	xWhere = xWhere & "		   AND   店舗CD = " & CLng(Trim(CStr(Session("wk_BrcCD")))) & ") "
	xWhere = xWhere & "   AND M_企業修正.ＦＣ店舗設定 = 1 "

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql & xWhere, Nothing, xCnt, xList, "afGetFCExistKintaiKihon(ouen_default.asp)", Session("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rFcTenpoFlg = xList(0,0)
    Case SQL_DATA_NONE
        rFcTenpoFlg = 0
    Case Else
        'SQL_NG
        rIsSystemRetryPossible = cfSystemRetryPossible(xResultCode)
        Exit Function
    End Select

	afGetFCExistKintaiKihon = True

End Function
%>

<%
Function afGetJitenOverData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　　  : Function afGetJitenOverData
'*  機能概要　　  : 自店交通費上限値情報取得処理
'*	引数		  : ByRef rListTbl：ﾃﾞｰﾀ配列(OUT)
'*	引数		  : ByRef rListCnt：ﾃﾞｰﾀ数  (OUT)
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 15.6.8 新規作成 by 田中
'*  		      : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xSql
Dim xResultCode

	afGetJitenOverData = False

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "        WB_勤怠データ更新F.年月日 "
	xSql = xSql & "      , WB_勤怠データ更新F.氏名 "
	xSql = xSql & "      , WB_勤怠データ更新F.社員CD "
	xSql = xSql & "      , WB_勤怠データ更新F.自店交通費 "
	xSql = xSql & "      , B_勤怠ｻﾌﾞF.交通費 AS 更新値"
	xSql = xSql & " FROM WB_勤怠データ更新F "
	xSql = xSql & " LEFT JOIN B_勤怠ｻﾌﾞF "
	xSql = xSql & "   ON WB_勤怠データ更新F.企業CD = B_勤怠ｻﾌﾞF.企業CD "
	xSql = xSql & "  AND WB_勤怠データ更新F.社員CD = B_勤怠ｻﾌﾞF.社員CD "
	xSql = xSql & "  AND WB_勤怠データ更新F.年月日 = B_勤怠ｻﾌﾞF.年月日 "
	xSql = xSql & " WHERE WB_勤怠データ更新F.SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "   AND WB_勤怠データ更新F.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND WB_勤怠データ更新F.対象ﾌﾗｸﾞ = 1 "
	xSql = xSql & "   AND WB_勤怠データ更新F.交通費区分 = 2 "
	xSql = xSql & "   AND WB_勤怠データ更新F.応援ﾌﾗｸﾞ = 0 "
	xSql = xSql & "   AND WB_勤怠データ更新F.自店交通費 <> B_勤怠ｻﾌﾞF.交通費 "

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, rListCnt, rListTbl, "afGetJitenOverData(ouen_default.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '上限値を超えたレコードが存在する場合、更新完了メッセージに追記する
        asMakeMessage_LimitOver()
    Case SQL_DATA_NONE
        Exit function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

	afGetJitenOverData = True

End Function
%>

<%
Sub asMakeMessage_LimitOver()
'************************************************************************
'*  関数名　　　  : Sub asMakeMessage_LimitOver
'*  機能概要　　  : 自店交通費上限値ｵｰﾊﾞｰﾒｯｾｰｼﾞ処理
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 15.6.8 新規作成 by 田中
'************************************************************************
    Dim xIdx
    Dim xWeekday

    apstrMessage = ""
	Select Case Request("hidShoriMode")
	Case 4
        '削除メッセージ
        apstrMessage = MSG_INF002
	Case 3
        '更新メッセージ
        apstrMessage = MSG_INF003
    End Select
    apstrMessage = apstrMessage & "<br><br>"
    apstrMessage = apstrMessage & "自店交通費が上限値を超えた為、入力値とは異なる交通費で更新されています。" & "<br><br>"

    Redim apstrMsgData(4, apJitenOverDataCnt -1)
	For xIdx = 0 To apJitenOverDataCnt - 1
        apstrMsgData(0, xIdx) = apJitenOverDataTbl(0, xIdx)
        apstrMsgData(1, xIdx) = apJitenOverDataTbl(1, xIdx)
        apstrMsgData(2, xIdx) = apJitenOverDataTbl(2, xIdx)
        apstrMsgData(3, xIdx) = apJitenOverDataTbl(3, xIdx)
        apstrMsgData(4, xIdx) = apJitenOverDataTbl(4, xIdx)

        select case WeekDay(apstrMsgData(0, xIdx))
	    case 1
		    xWeekday = "(日)"
	    case 2
		    xWeekday = "(月)"
	    case 3
		    xWeekday = "(火)"
	    case 4
		    xWeekday = "(水)"
	    case 5
		    xWeekday = "(木)"
	    case 6
		    xWeekday = "(金)"
	    case 7
		    xWeekday = "(土)"
	    end select		

        apstrMessage = apstrMessage & left(CStr(apstrMsgData(0, xIdx)), 4) & "年"
        apstrMessage = apstrMessage & mid(CStr(apstrMsgData(0, xIdx)), 6, 2) & "月"
        apstrMessage = apstrMessage & right(CStr(apstrMsgData(0, xIdx)), 2) & "日"
        apstrMessage = apstrMessage & xWeekday & "　　　"
        apstrMessage = apstrMessage & " 従業員コード：" & apstrMsgData(2, xIdx) & "　　　"
        apstrMessage = apstrMessage & " 氏名：" & apstrMsgData(1, xIdx) & "　　　"
        apstrMessage = apstrMessage & " 自店交通費：《入力値》　　" & cfFormatCommaNumber(apstrMsgData(3, xIdx), 0) & "円" & "　　"
        apstrMessage = apstrMessage & " 《更新値》　　" & cfFormatCommaNumber(apstrMsgData(4, xIdx), 0) & "円"

    Next

End Sub
%>