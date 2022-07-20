<!-- kensaku.asp Rev 22.7.7 -->

<%
'************************************************************************
'*  ファイル名　: kensaku.asp
'*  版数　　　　: 001
'*  機能概要　　: 検索画面を表示
'*  備考　　　　:
'*  更新履歴　　: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　: 2012/03/15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  　　　　　　: Rev 12.6.11  No.362 新勤怠管理 ４次(画面遷移対応) by 吉村
'*  　　　　　　: Rev 12.10.10 新勤怠4次(月給者・画面遷移対応) by 神田
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*  　　　　　　: Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'************************************************************************
%>

<%
'◆◆変数宣言◆◆
Dim aplngKigyoCd		'所属企業CD
Dim aplngTenpoCd		'所属店舗CD
Dim apintScreenId		'呼出元判別用CD(1:tbr041 2:tbr042 3:tbr043)
Dim apstrProgFolder		'起動元ﾌｫﾙﾀﾞ名(tbr040 or tbr041 or tbr042 or tbr043)
Dim apintTenpoKbn		'店舗区分（0：店舗 1:本部）

Dim apstrToday			'当日度
Dim	apstrMonth			'今月度(勤怠基本ﾏｽﾀ)
Dim apstrShimeStartDate	'月度開始日(勤怠基本ﾏｽﾀ)
Dim apstrShimeEndDate	'月度終了日(勤怠基本ﾏｽﾀ)
Dim apblnOnlyKigyoBusho '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

Dim apstrMasterMonth	'今月度(企業ﾏｽﾀ)
Dim apstrMasterStartDate'月度開始日(企業ﾏｽﾀ)
Dim apstrMasterEndDate	'月度終了日(企業ﾏｽﾀ)

Dim apIntPatternDataCnt	'M_勤怠集計表ﾊﾟﾀｰﾝデータ取得数
Dim apStrPatternData()	'M_勤怠集計表ﾊﾟﾀｰﾝデータ
Dim apIntSetItemDataCnt	'M_勤怠集計表設定項目データ取得数
Dim apStrSetItemData()	'M_勤怠集計表設定項目データ

Dim apPageInfomation	'ページ情報
'検索部の設定値
Dim apstrHizukePhase	'日付指定
Dim apstrHizuke_Start_Y	'対象期間From年
Dim apstrHizuke_Start_M	'対象期間From月
Dim apstrHizuke_Start_D	'対象期間From日
Dim apstrHizuke_End_Y	'対象期間To年
Dim apstrHizuke_End_M	'対象期間To月
Dim apstrHizuke_End_D	'対象期間To日
Dim apstrGatsudo_Y		'対象月度 年
Dim apstrGatsudo_M		'対象月度 月
Dim apstrKikanDateNissu '期間指定(日数)
Dim apstrDefKigyo		'企業CD
Dim apstrDefTenpo		'店舗CD
Dim apstrDefBusho		'部署CD
Dim apstrKanriKubunJyoken'管理区分条件
Dim apstrKanriKubunCd	'管理区分(ORのとき)
Dim apstrKanriKubun1	'管理区分1
Dim apstrKanriKubun2	'管理区分2
Dim apstrKanriKubun3	'管理区分3
Dim apstrShainKbn		'社員区分
Dim apstrHyojiShozoku	'表示対象データ
Dim apstrOuen			'応援
Dim apstrKoutuuhi		'交通費
Dim apstrCountMoney		'カウント金額
Dim apstrWarning		'人件費警告
Dim apstrSort			'ソート順
Dim apstrPdfFormat		'帳票出力フォーマット
Dim apstrSelItem1		'出力パターン1
Dim apstrSelItem2		'出力パターン2
Dim apstrSelItem3		'出力パターン3
Dim apstrJinKenKingaku_From '人件費金額From
Dim apstrJinKenKingaku_To   '人件費金額To
%>

<%
Sub asMain_Kensaku()
'************************************************************************
'*  関数名　　: Sub asMain_Kensaku() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　: 2012/03/15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*	          : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************

	'値設定
	aplngKigyoCd        = Session("Wk_ComCD")
	aplngTenpoCd        = Session("Wk_BrcCD")
	apstrProgFolder     = LCase(SESSION("PROCID"))
	apintScreenId       = Right(SESSION("PROCID"),1)

	'DB接続
	If Not cfConnectDatabase() Then
		apintErrorCd = 99
		Exit Sub
	End If

	If Cstr(apintScreenId) = 0 Then
		'店舗区分を取得
		If Not afGetTenpoKbn() Then Exit Sub
	Else
		apintTenpoKbn = "1"
	End If

	'閉店非表示基点日の取得
	If Not afGetMasterBaseDate() Then Exit Sub

	'月度を取得
	If Not afGetShimeDate() Then Exit Sub

	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(CLng(Right(Session("PROCID"),1)), Session("Wk_ComCd"), Session("LOGONID"), False) Then
		apintErrorCd = 99
		Exit Sub
	End If
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(CLng(Right(Session("PROCID"),1)), Session("Wk_ComCd"), Session("LOGONID"), apintTenpoKbn, apstrMonth, False) Then
		apintErrorCd = 1
		Exit sub
	End If
    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrMasterStartDate, apblnDegugMode, apblnOnlyKigyoBusho) Then
        apstrMessage = MSG_ERR001
        Call cfCloseDatabase
        Exit Sub
    End If

	'帳票出力ﾌｫｰﾏｯﾄプルダウン用データ取得
	If Not afGetPatternData() Then Exit Sub

	'帳票出力設定項目用データ取得
	If Not afGetSetItemData() Then Exit Sub

	'初期表示値のセット
	Call asSetDefaultInformation()

	'DB接続解除
	Call cfCloseDatabase()

End Sub
%>

<%
Sub asSetDefaultInformation()
'************************************************************************
'*  関数名　　　: Sub asSetDefaultInformation()
'*  機能概要　　: 初期表示変数を取得
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.10.10 新規作成 by 神田
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************


	Set apPageInfomation = New PageInfomation

	'デフォルト値
	apstrHizukePhase      = 0	'日付指定
	apstrHizuke_Start_Y   = CLng(DatePart("yyyy",apstrShimeStartDate))	'対象期間From年
	apstrHizuke_Start_M   = CLng(DatePart("m",apstrShimeStartDate))		'対象期間From月
	apstrHizuke_Start_D   = CLng(DatePart("d",apstrShimeStartDate))		'対象期間From日
	apstrHizuke_End_Y     = CLng(datepart("yyyy",apstrToday))	'対象期間To年
	apstrHizuke_End_M     = CLng(datepart("m",apstrToday))		'対象期間To月
	apstrHizuke_End_D     = CLng(datepart("d",apstrToday))		'対象期間To日
	apstrGatsudo_Y        = CLng(DatePart("yyyy",apstrMonth))	'対象月度 年
	apstrGatsudo_M        = Month(apstrMonth)					'対象月度 月
	apstrKikanDateNissu   = Cstr(cfGetDaysInMonth(apstrToday))	'対象期間日数
	apstrDefKigyo         = 0	'企業CD
	apstrDefTenpo         = 0	'店舗CD
	apstrDefBusho         = 0	'部署CD
	apstrKanriKubunJyoken = 0	'管理区分条件
	apstrKanriKubunCd     = ""	'管理区分(ORのとき)
	apstrKanriKubun1      = 0	'管理区分1
	apstrKanriKubun2      = 0	'管理区分2
	apstrKanriKubun3      = 0	'管理区分3
	apstrShainKbn         = 2	'社員区分
	apstrHyojiShozoku     = 1	'表示対象データ
	apstrOuen             = 0	'応援
	apstrKoutuuhi         = 0	'交通費
	apstrCountMoney       = 0	'カウント金額
	apstrWarning          = 0	'人件費警告
	apstrSort             = 0	'ソート順
	apstrPdfFormat        = 0	'帳票出力フォーマット
	apstrSelItem1         = 0	'出力パターン1
	apstrSelItem2         = 0	'出力パターン2
	apstrSelItem3         = 0	'出力パターン3
	apstrJinKenKingaku_From = ""	    '人件費累計金額From
	apstrJinKenKingaku_To   = ""  '人件費累計金額To

	If cfTryCLng(Trim(CStr(Request("hidPageMove"))), 0) = 1 Then
		'画面遷移時(勤怠集計表部署からの遷移)
		apstrHizukePhase    = 1
		apstrHizuke_Start_Y = CLng(Request("hidFromY"))
		apstrHizuke_Start_M = CLng(Request("hidFromM"))
		apstrHizuke_Start_D = CLng(Request("hidFromD"))
		apstrHizuke_End_Y   = CLng(Request("hidToY"))
		apstrHizuke_End_M   = CLng(Request("hidToM"))
		apstrHizuke_End_D   = CLng(Request("hidToD"))
		apstrDefKigyo       = Request("hidKigyoCd")
		apstrDefTenpo       = Request("hidTenpo")
		Select Case cfTryCLng(Trim(CStr(Request("hidShainKbn"))), 9)
		Case 0
			apstrShainKbn = 0
		Case 1
			apstrShainKbn = 1
		Case Else
			apstrShainKbn = 2
		End Select
	ElseIf cfTryCLng(Trim(CStr(Request("hidPageMove"))), 0) = 2 Then
		'戻る遷移時(勤怠一覧表から戻る)
		Call apPageInfomation.SetStringPageInfo(Request("hidBackInfo"))
		apstrHizukePhase      = cfTryCLng(apPageInfomation.GetItem("KikanJyoken"), apstrHizukePhase)		'日付指定
		apstrHizuke_Start_Y   = CLng(cfNullToDefault(apPageInfomation.GetItem("FromY"), apstrHizuke_Start_Y))	'対象期間From年
		apstrHizuke_Start_M   = CLng(cfNullToDefault(apPageInfomation.GetItem("FromM"), apstrHizuke_Start_M))	'対象期間From月
		apstrHizuke_Start_D   = CLng(cfNullToDefault(apPageInfomation.GetItem("FromD"), apstrHizuke_Start_D))	'対象期間From日
		apstrHizuke_End_Y     = CLng(cfNullToDefault(apPageInfomation.GetItem("ToY"), apstrHizuke_End_Y))	'対象期間To年
		apstrHizuke_End_M     = CLng(cfNullToDefault(apPageInfomation.GetItem("ToM"), apstrHizuke_End_M))	'対象期間To月
		apstrHizuke_End_D     = CLng(cfNullToDefault(apPageInfomation.GetItem("ToD"), apstrHizuke_End_D))	'対象期間To日
		apstrKikanDateNissu   = CLng(cfNullToDefault(apPageInfomation.GetItem("Nissu"), apstrKikanDateNissu))	'選択日数	
		apstrGatsudo_Y        = CLng(cfNullToDefault(apPageInfomation.GetItem("GatsudoY"), apstrGatsudo_Y))	'対象月度 年
		apstrGatsudo_M        = CLng(cfNullToDefault(apPageInfomation.GetItem("GatsudoM"), apstrGatsudo_M))	'対象月度 月
		apstrDefKigyo         = cfNullToDefault(apPageInfomation.GetItem("Kigyo"), apstrDefKigyo)			'企業CD
		apstrDefTenpo         = cfNullToDefault(apPageInfomation.GetItem("Tenpo"), apstrDefTenpo)			'店舗CD
		apstrDefBusho         = cfNullToDefault(apPageInfomation.GetItem("Busho"), apstrDefBusho)			'部署CD
		apstrKanriKubunJyoken = cfTryCLng(apPageInfomation.GetItem("KanriKbnType"), apstrKanriKubunJyoken)	'管理区分条件
		apstrKanriKubunCd     = cfNullToDefault(apPageInfomation.GetItem("KanriKbn"), apstrKanriKubunCd)	'管理区分(ORのとき)
		apstrKanriKubun1      = cfNullToDefault(apPageInfomation.GetItem("KanriKbn1"), apstrKanriKubun1)	'管理区分1
		apstrKanriKubun2      = cfNullToDefault(apPageInfomation.GetItem("KanriKbn2"), apstrKanriKubun2)	'管理区分2
		apstrKanriKubun3      = cfNullToDefault(apPageInfomation.GetItem("KanriKbn3"), apstrKanriKubun3)	'管理区分3
		apstrShainKbn         = cfTryCLng(apPageInfomation.GetItem("ShainKbn"), apstrShainKbn)				'社員区分
		apstrHyojiShozoku     = cfTryCLng(apPageInfomation.GetItem("HyojiShozoku"), apstrHyojiShozoku)		'表示対象データ
		apstrOuen             = cfTryCLng(apPageInfomation.GetItem("Ouen"), apstrOuen)						'応援
		apstrKoutuuhi         = cfTryCLng(apPageInfomation.GetItem("Koutuuhi"), apstrKoutuuhi)				'交通費
		apstrCountMoney       = cfTryCLng(apPageInfomation.GetItem("CountMoney"), apstrCountMoney)			'カウント金額
		apstrSort             = cfTryCLng(apPageInfomation.GetItem("Sort"), apstrSort)						'ソート順
		apstrPdfFormat        = cfTryCLng(apPageInfomation.GetItem("PdfFormat"), apstrPdfFormat)			'帳票出力フォーマット
		apstrSelItem1         = cfTryCLng(apPageInfomation.GetItem("SetItem1"), apstrSelItem1)				'出力パターン1
		apstrSelItem2         = cfTryCLng(apPageInfomation.GetItem("SetItem2"), apstrSelItem2)				'出力パターン2
		apstrSelItem3         = cfTryCLng(apPageInfomation.GetItem("SetItem3"), apstrSelItem3)				'出力パターン3
		apstrWarning          = cfTryCLng(apPageInfomation.GetItem("Keikoku"), apstrWarning)				'警告
		apstrJinKenKingaku_From       = cfNullToDefault(apPageInfomation.GetItem("JinkenhiKingaku_From"), apstrJinKenKingaku_From)				'出力パターン2
		apstrJinKenKingaku_To         = cfNullToDefault(apPageInfomation.GetItem("JinkenhiKingaku_To"), apstrJinKenKingaku_To)				'出力パターン3
	End If

	Set apPageInfomation = Nothing

End Sub
%>

<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn()
'*  版数　　　: 001
'*  機能概要　: 店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql

	afGetTenpoKbn = False
	
	'店舗マスタからデータ取得
	xSql = ""
	xSql = xSql & " SELECT M_店舗.店舗区分"
	xSql = xSql & " FROM  M_店舗"
	xSql = xSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
	xSql = xSql & " AND	  M_店舗.店舗CD = " & aplngTenpoCd

	Select Case cfGetSearchData(xSql,apintTenpoKbn,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			apintErrorCd = 1
			Exit Function
	End Select
	
	afGetTenpoKbn = True
	
End Function
%>

<%
Function afGetMasterBaseDate()
'************************************************************************
'*  関数名　　: Function afGetMasterBaseDate()
'*  版数　　　: 001
'*  機能概要　: 閉店非表示基点日の取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2011/04/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xSysDate

	afGetMasterBaseDate = False

	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aplngKigyoCd
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetMasterBaseDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrorCd = 99
			Exit Function
	End Select

	'システム日付取得(yyyy/mm/dd)
	xSysDate = Left(cfSetDatetime(),10)

	Call csGetGetudo(xSysDate,xData(0,0),xData(1,0),apstrMasterMonth)	'月度取得
	Call csGetGetudoDate(apstrMasterMonth,xData(0,0),xData(1,0),apstrMasterStartDate,apstrMasterEndDate) '月度開始日取得

	afGetMasterBaseDate = True

End Function
%>

<%
Function afGetShimeDate()
'************************************************************************
'*  関数名　　: Function afGetShimeDate()
'*  版数　　　: 001
'*  機能概要　: 月度取得(M_勤怠基本から)
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2011/04/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xCount
Dim xData()
Dim xSysDate

	afGetShimeDate = False


	xSysDate = cfSetDatetime

	xSql = "SELECT "
	xSql = xSql & "締日,日付切替時刻,月度ﾌﾗｸﾞ,人件費累計開始日 " 
	xSql = xSql & "FROM M_勤怠基本 WHERE 企業CD = " & aplngKigyoCd
	Select Case cfMkArraySearchData(xSql,xCount,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetShimeDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrorCd = 99
			Exit Function

		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			If Cstr(apintScreenId) = "0" Then
			'通常時はｴﾗｰ処理
				apintErrorCd = 2
				Exit Function
			Else
			'ｼﾞｰ・ｻﾞｰ・SVR時は企業ﾏｽﾀの日付を設定
				apstrMonth          = apstrMasterMonth
				apstrShimeStartDate = apstrMasterStartDate
				apstrShimeEndDate   = apstrMasterEndDate
			End If

		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
			Call csGetGetudo(xSysDate,xData(0,0),xData(2,0),apstrMonth)	'月度取得
			Call csGetGetudoDate(apstrMonth,xData(0,0),xData(2,0),apstrShimeStartDate,apstrShimeEndDate)		
	End Select

	'当日度
	apstrToday       = xSysDate

	afGetShimeDate = True

End Function

Function afGetPatternData()
'************************************************************************
'*  関数名　　: Function afGetPatternData()
'*  機能概要　: M_勤怠集計表ﾊﾟﾀｰﾝ取得
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
Dim xSql

	afGetPatternData = False
	
	xSql = ""
	xSql = xSql & " SELECT ﾊﾟﾀｰﾝCD, ﾊﾟﾀｰﾝ名称"
	xSql = xSql & " FROM M_勤怠集計表ﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE 企業CD =" & Session("Wk_ComCd")
	xSql = xSql & " ORDER BY ﾊﾟﾀｰﾝCD"
	
	Select Case cfMkArraySearchData(xSql, apIntPatternDataCnt, apStrPatternData, False)
	Case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetPatternData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrorCd = 99
		Exit Function
	End Select
	
	afGetPatternData = True
	
End Function

Function afGetSetItemData()
'************************************************************************
'*  関数名　　: Function afGetSetItemData()
'*  機能概要　: M_勤怠集計表設定項目取得
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
Dim xSql

	afGetSetItemData = False
	
	xSql = ""
	xSql = xSql & " SELECT 項目CD, 項目名"
	xSql = xSql & " FROM M_勤怠集計表設定項目"
	xSql = xSql & " ORDER BY 項目CD"
	
	Select Case cfMkArraySearchData(xSql, apIntSetItemDataCnt, apStrSetItemData, False)
	Case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetSetItemData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrorCd = 99
		Exit Function
	Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
		apintErrorCd = 1
		Exit Function
	End Select
	
	afGetSetItemData = True

End Function
%>

<%
Sub asMakeHtml_Kensaku()
'************************************************************************
'*	関数名		: Sub asMakeHtml_Kensaku()
'*	機能概要	: HTML文作成
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*  			: 2012/03/15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  			: Rev 12.6.11  No.362 新勤怠管理 ４次(画面遷移対応) by 吉村
'*  			: Rev 12.7.2   配送店舗表示 by 西野
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　　　　: Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'************************************************************************
Dim xIdx		'カウンタ
Dim xKigyoTitle	'企業名ﾀｲﾄﾙ
Dim xYearFrom	'年From
Dim xYearTo		'年To
	
	xYearFrom = datepart("yyyy",apstrToday)-2
	xYearTo   = datepart("yyyy",apstrToday)+1

	If Cstr(apintScreenId) = "1" Then
		xKigyoTitle = "企業名(R)"
	End If
	If Cstr(apintScreenId) = "2" Then
		xKigyoTitle = "企業名(E)"
	End If
%>


<!--HTML本文開始-->
<div id="idMainWrapper">

<form action="../<%=apstrProgFolder%>/default.asp" method="POST" id="idFrmKensaku" name="frmKensaku" onsubmit="return false" target="_self">

<!--検索条件ヘッダ-->
<div class="divKensakuFrame">
	<!--検索条件-->
	<table class="tbl_radius tbl_shadow tbl_border" width="100%">
	<tr>
		<td width="150px" class="cell_header">日付指定</td>
		<td nowrap class="cell_field" colspan="3">
			<label for="rdoHizuke_1">
				<input type="radio" name="rdoHizuke" id="rdoHizuke_1" value="0" onclick="asjSetGatsudo();"
				 <%=cfCompareToChecked(CStr(apstrHizukePhase),"0")%>>月度指定
			</label>
			<label for="rdoHizuke_2">
				<input type="radio" name="rdoHizuke" id="rdoHizuke_2" value="1" onclick="asjSetHizuke();afGetYoubi_Start();afGetYoubi_End();"
				 <%=cfCompareToChecked(CStr(apstrHizukePhase),"1")%>>日付範囲指定
			</label>
			<input type="hidden" name="hidHizukePhase" value="<%= apstrHizukePhase %>">
		</td>
	</tr>
	<tr>
		<td width="150px" class="cell_header">対象期間</td>
		<td nowrap class="cell_field" colspan="3">
			<div id="divNenHtml"></div>
		</td>
	</tr>
<%'ｼﾞｰ・ｻﾞｰ
  If Cstr(apintScreenId) = "1" Or Cstr(apintScreenId) = "2" Then%>
	<tr>
		<td width="150px" class="cell_header"><%=xKigyoTitle%></td>
		<td nowrap class="cell_field" colspan="3">
			<select id="idKigyoSelector" name="selKigyoList" class="sel_100per" align="left"></select>
		</td>
	</tr>
	<input type="hidden" id="idSelect_Kigyo_InitValue"    value="<%= apstrDefKigyo %>">
	<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" value="1">
<%ElseIf Cstr(apintScreenId) = "3" Then %>
	<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="0">
<%Else%>
	<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="<%= aplngKigyoCd %>" />
<% End If %>
<%'本部
  If (apintTenpoKbn = "1") Then%>
	<tr>
		<td width="150px" class="cell_header_search TenpoSearchAreaOpener">
			<table width="100%" border="0" cellpadding="0" cellspacing="0" style="margin:0px;">
			<tr>
				<td align="left" nowrap><span style="color:white">店舗名</span></td>
				<td align="right">
					<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
				</td>
				<td width="10px"></td>
			</tr>
			</table>
		</td>
		<td nowrap class="cell_field" colspan="3">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" multiple size="3"></select>
			<%'店舗セレクト用hidden項目 %>
			<input type="hidden" id="idSelect_Tenpo_InitValue" value="<%= apstrDefTenpo %>">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
		</td>
	</tr>
	<%Else%>
	<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(0, Session("wk_ComCd"), Session("wk_BrcCd"), Session("LogonID"), True)%>">
<%End If%>
	<tr>
		<td rowspan="2" width="150px" class="cell_header">
            <span class="BushoNarrowArea">
                <table>
                    <tr>
                        <td><img src="<%= G_CON_IMG_BTN_NARROW%>" id="imgNarrow" class="img_button"　width="30px" height="20px" style="display: none;"></td>
                    </tr>
                    <tr>
                        <td><img src="<%= G_CON_IMG_BTN_ALL_DISP%>" id="imgAllDisp" class="img_button"　width="30px" height="20px" style="display: none;"></td>
                    </tr>
                </table>
            </span>
            <span>部署名</span>
		</td>
		<td rowspan="2" class="cell_field">
			<select id="idBushoSelector" name="selBusyo" class="sel_100per" multiple size="7"></select>
			<%'部署セレクト用hidden項目 %>
			<input type="hidden" aspitignore="true" id="idBushoSelector_InitValue"          value="<% = apstrDefBusho %>">
			<input type="hidden" aspitignore="true" id="idBushoSelector_FlagNoSelect"       value="1">
			<input type="hidden" aspitignore="true" id="idBushoSelector_ValueType"          value="<% = G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO %>">
            <% If apblnOnlyKigyoBusho Then %>
            <input type="hidden" aspitignore="true" id="idBushoSelector_IdTenpoSelect" value="">
            <% Else %>
            <input type="hidden" aspitignore="true" id="idBushoSelector_IdTenpoSelect" value="idTenpoSelector">
            <% End If %>
			<input type="hidden" aspitignore="true" id="idBushoSelector_IdKigyoSelect"      value="idKigyoSelector">
			<input type="hidden" aspitignore="true" id="idBushoSelector_ShiborikomiKbn">
            <input type="hidden" aspitignore="true" id="idBushoSelector_IdBushoNarrowArea"       value ="idBushoNarrowArea">
            <input type="hidden" aspitignore="true" id="idBushoSelector_ImgNarrow"               value="imgNarrow">
            <input type="hidden" aspitignore="true" id="idBushoSelector_ImgAllDisp"              value="imgAllDisp">
 			<input type="hidden" aspitignore="true" id="idBushoSelector_OnlyKigyoBusho"          value="<% = apblnOnlyKigyoBusho %>">
            <input type="hidden" aspitignore="true" id="idBushoSelector_FlagManageBusho"/>
            <span class="BushoNarrowArea" id ="idBushoNarrowArea">
		</td>
		<td width="100px" class="cell_header">管理区分条件</td>
		<td class="cell_field">
			<label for="rdoKanriKbn_0">
				<input type="radio" name="rdoKanriKbn" id="rdoKanriKbn_0" value="0" onclick="frmKensaku.hidKanriKbn.value=this.value;asjDispSelectKanri('0');"
				 <%=cfCompareToChecked(CStr(apstrKanriKubunJyoken),"0")%>>OR
			</label>
			<label for="rdoKanriKbn_1">
				<input type="radio" name="rdoKanriKbn" id="rdoKanriKbn_1" value="1" onclick="frmKensaku.hidKanriKbn.value=this.value;asjDispSelectKanri('1');"
				 <%=cfCompareToChecked(CStr(apstrKanriKubunJyoken),"1")%>>AND
			</label>
			<input type="hidden" name="hidKanriKbn" value="<%= apstrKanriKubunJyoken %>">
	　　</td>
	</tr>
	<tr>
		<td width="100px" class="cell_header">管理区分</td>
		<td class="cell_field">
			<select id="idKanriKubunSelector" name="selKanriKubun" class="sel_100per" style="display:block;" multiple size="4"></select>
			<input type="hidden" id="idSelect_KanriKubun_InitValue" value="<%= apstrKanriKubunCd %>">
			<table id="idSelKanriSingle" width="100%" height="100%" style="display:none">
				<tr>
					<td>
						<select id="idKanriKubunSelector1" name="selKanriKbn1" class="sel_100per"></select>
						<input type="hidden" id="idSelect_KanriKubun_InitValue1" value="<%= apstrKanriKubun1 %>">
					</td>
				</tr>
				<tr>
					<td>
						<select id="idKanriKubunSelector2" name="selKanriKbn2" class="sel_100per"></select>
						<input type="hidden" id="idSelect_KanriKubun_InitValue2" value="<%= apstrKanriKubun2 %>">
					</td>
				</tr>
				<tr>
					<td>
						<select id="idKanriKubunSelector3" name="selKanriKbn3" class="sel_100per"></select>
						<input type="hidden" id="idSelect_KanriKubun_InitValue3" value="<%= apstrKanriKubun3 %>">
					</td>
				</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td nowrap class="cell_header" width="150px">従業員区分</td>
		<td nowrap class="cell_field">
			<label for="cbxJugyoin_0">
				<input type="radio" name="cbxJugyoin" id="cbxJugyoin_0" value="0" onclick="frmKensaku.rdoJugyoin.value=this.value"
				 <%=cfCompareToChecked(CStr(apstrShainKbn),"0")%>>社員
			</label>
			<label for="cbxJugyoin_1">
				<input type="radio" name="cbxJugyoin" id="cbxJugyoin_1" value="1" onclick="frmKensaku.rdoJugyoin.value=this.value"
				 <%=cfCompareToChecked(CStr(apstrShainKbn),"1")%>>ＰＡ
			</label>
			<label for="cbxJugyoin_2">
				<input type="radio" name="cbxJugyoin" id="cbxJugyoin_2" value="2" onclick="frmKensaku.rdoJugyoin.value=this.value"
				 <%=cfCompareToChecked(CStr(apstrShainKbn),"2")%>>全員
			</label>
			<input type="hidden" name="rdoJugyoin" value="<%= apstrShainKbn %>">
		</td>
		<td nowrap rowspan="2" class="cell_header" width="100px">表示対象データ</td>
		<td nowrap rowspan="2" class="cell_field">
			<label for="rdoHyoujiSyozoku_0">
				<input type="radio" name="rdoHyoujiSyozoku" id="rdoHyoujiSyozoku_0" value="0" onclick="frmKensaku.hidHyoujiSyozoku.value=this.value"
				 <%=cfCompareToChecked(CStr(apstrHyojiShozoku),"0")%>>現在の所属の店舗で集約して表示
			</label>
			<br>
			<label for="rdoHyoujiSyozoku_1">
				<input type="radio" name="rdoHyoujiSyozoku" id="rdoHyoujiSyozoku_1" value="1" onclick="frmKensaku.hidHyoujiSyozoku.value=this.value"
				 <%=cfCompareToChecked(CStr(apstrHyojiShozoku),"1")%>>入力実績の店舗で表示
			</label>
			<input type="hidden" name="hidHyoujiSyozoku" value="<%= apstrHyojiShozoku %>">
		</td>
	</tr>
	<tr>
		<td nowrap class="cell_header" width="150px">応援</td>
		<td nowrap class="cell_field">
			<label for="rdoOuen_0">
				<input type="radio" name="rdoOuen" id="rdoOuen_0" value="0" onclick="frmKensaku.hidOuen.value=this.value"
				 <%=cfCompareToChecked(CStr(apstrOuen),"0")%>>応援表示無し
			</label>
			<br>
			<label for="rdoOuen_1">
				<input type="radio" name="rdoOuen" id="rdoOuen_1" value="1" onclick="frmKensaku.hidOuen.value=this.value"
				 <%=cfCompareToChecked(CStr(apstrOuen),"1")%>>応援表示有り(出勤日数表示1)
			</label>
			<br>
			<label for="rdoOuen_2">
				<input type="radio" name="rdoOuen" id="rdoOuen_2" value="2" onclick="frmKensaku.hidOuen.value=this.value"
				 <%=cfCompareToChecked(CStr(apstrOuen),"2")%>>応援表示有り(出勤日数表示2)
			</label>
			<input type="hidden" name="hidOuen" value="<%= apstrOuen %>">
		</td>
	</tr>
	<tr>
		<td nowrap class="cell_header" width="150px">交通費表示</td>
		<td nowrap class="cell_field">
			<label for="rdoKoutuuhi_0">
				<input type="radio" name="rdoKoutuuhi" id="rdoKoutuuhi_0" value="0" onclick="frmKensaku.hidKoutuuhi.value=this.value"
				 <%=cfCompareToChecked(CStr(apstrKoutuuhi),"0")%>>人件費に含む
			</label>
			<label for="rdoKoutuuhi_1">
				<input type="radio" name="rdoKoutuuhi" id="rdoKoutuuhi_1" value="1" onclick="frmKensaku.hidKoutuuhi.value=this.value"
				 <%=cfCompareToChecked(CStr(apstrKoutuuhi),"1")%>>表示しない
			</label>
			<input type="hidden" name="hidKoutuuhi" value="<%= apstrKoutuuhi %>">
		</td>
		<td nowrap class="cell_header" width="100px">カウント金額</td>
		<td nowrap class="cell_field">
			<label for="rdoCountMoney_0">
				<input type="radio" name="rdoCountMoney" id="rdoCountMoney_0" value="0" onclick="frmKensaku.hidCountMoney.value=this.value"
				 <%=cfCompareToChecked(CStr(apstrCountMoney),"0")%>>人件費に含む
			</label>
			<label for="rdoCountMoney_1">
				<input type="radio" name="rdoCountMoney" id="rdoCountMoney_1" value="1" onclick="frmKensaku.hidCountMoney.value=this.value"
				 <%=cfCompareToChecked(CStr(apstrCountMoney),"1")%>>表示しない
			</label>
			<input type="hidden" name="hidCountMoney" value="<%= apstrCountMoney %>">
		</td>
	</tr>
	<tr>
		<td nowrap class="cell_header" width="100px" rowspan="2">人件費警告</td>
		<td nowrap class="cell_field" colspan="3">
			<label for="rdoKeikoku_0">
				<input type="radio" name="rdoKeikoku" id="rdoKeikoku_0" value="0" onclick="frmKensaku.hidKeikoku.value=this.value"
				 <%=cfCompareToChecked(CStr(apstrWarning),"0")%>/>警告設定がある従業員のみ表示
			</label>
			<label for="rdoKeikoku_1">
				<input type="radio" name="rdoKeikoku" id="rdoKeikoku_1" value="1" onclick="frmKensaku.hidKeikoku.value=this.value" 
				 <%=cfCompareToChecked(CStr(apstrWarning),"1")%>/>全員
			</label>
			<input type="hidden" name="hidKeikoku" value="<%= apstrWarning %>"/>
		</td>
	</tr>
	<tr>
		<td nowrap class="cell_field" colspan="3">
			人件費累計金額が
			<input type="text" name="txtJinkenhiKingaku_From" id="txtJinkenhiKingaku_From" class="txtNum4" maxlength="4" value="<%= apstrJinKenKingaku_From %>"/>　～　
			<input type="text" name="txtJinkenhiKingaku_To" id="txtJinkenhiKingaku_To" class="txtNum4" maxlength="4" value="<%= apstrJinKenKingaku_To %>"/>　万円の従業員を表示
		</td>
	</tr>
	<tr>
		<td nowrap class="cell_header" width="150px">ソート(改頁)順</td>
		<td nowrap class="cell_field" colspan="3">
			<select name="selSort" class="sel_100per">
				<option value="0" <%=cfCompareToSelected(CStr(apstrSort),"0")%>>0:店舗(改頁), 従業員区分</option>
				<option value="1" <%=cfCompareToSelected(CStr(apstrSort),"1")%>>1:店舗(改頁), 従業員コード</option>
				<option value="2" <%=cfCompareToSelected(CStr(apstrSort),"2")%>>2:店舗, 部署(改頁), 従業員区分</option>
				<option value="3" <%=cfCompareToSelected(CStr(apstrSort),"3")%>>3:店舗, 部署(改頁), 従業員コード</option>
				<option value="4" <%=cfCompareToSelected(CStr(apstrSort),"4")%>>4:店舗, 部署, 管理区分(改頁), 従業員区分</option>
				<option value="5" <%=cfCompareToSelected(CStr(apstrSort),"5")%>>5:店舗, 部署, 管理区分(改頁), 従業員コード</option>
			</select>
		</td>
	</tr>
	<tr>
		<td nowrap class="cell_header" width="150px">帳票出力フォーマット</td>
		<td nowrap class="cell_field" colspan="3">
			<select id="idSelPdfFormat" name="selPdfFormat" style="width: 80%" onchange="asjDispSelectPdfFormat(this.value);asjSetPatterneForSearch(this.value)">
				<option selected value="0" <%=cfCompareToSelected(CStr(apstrPdfFormat),"0")%>>固定出力項目</option>
				<% If apIntPatternDataCnt > 0 Then
				       For xIdx = 0 To UBound(apStrPatternData, 2) %>
				<option value="<%= apStrPatternData(0,xIdx) %>" <%=cfCompareToSelected(CStr(apstrPdfFormat), CStr(apStrPatternData(0,xIdx)))%>><%=apStrPatternData(1,xIdx) %></option>
				    <% Next
				   End If %>
				<option value="999" <%=cfCompareToSelected(CStr(apstrPdfFormat),"999")%>>項目選択</option>
			</select>
			<% If CStr(apintTenpoKbn) = "1" And Cstr(apintScreenId) <> "3" Then %>
			<span id="idLinkPdfPatternSet" class="forLinkText cleafix" onclick="asOpenPdfPatternSet()">帳票出力パターン設定</span>
			<% End If %>
			<br>
			<table id="idSelPdfItem" width="100%" style="display:none">
				<tr>
					<td>
						<select id="idSetItem1" name="selSetItem1" class="sel_100per">
						  <option selected value="0" <%=cfCompareToSelected(CStr(apstrSelItem1),"0")%>>選択無し</option>
					      <% If apIntSetItemDataCnt > 0 Then
					           For xIdx = 0 To UBound(apStrSetItemData, 2) %>
					      <option value="<%= apStrSetItemData(0,xIdx) %>" <%=cfCompareToSelected(CStr(apstrSelItem1), CStr(apStrSetItemData(0,xIdx)))%>><%=apStrSetItemData(1,xIdx) %></option>
					        <% Next
					         End If %>
						</select>
					</td>
					<td>
						<select id="idSetItem2" name="selSetItem2" class="sel_100per">
						<option selected value="0" <%=cfCompareToSelected(CStr(apstrSelItem2),"0")%>>選択無し</option>
					      <% If apIntSetItemDataCnt > 0 Then
					           For xIdx = 0 To UBound(apStrSetItemData, 2) %>
					      <option value="<%= apStrSetItemData(0,xIdx) %>" <%=cfCompareToSelected(CStr(apstrSelItem2), CStr(apStrSetItemData(0,xIdx)))%>><%=apStrSetItemData(1,xIdx) %></option>
					        <% Next
					         End If %>
						</select>
					</td>
					<td>
						<select id="idSetItem3" name="selSetItem3" class="sel_100per">
						<option selected value="0" <%=cfCompareToSelected(CStr(apstrSelItem3),"0")%>>選択無し</option>
					      <% If apIntSetItemDataCnt > 0 Then
					           For xIdx = 0 To UBound(apStrSetItemData, 2) %>
					      <option value="<%= apStrSetItemData(0,xIdx) %>" <%=cfCompareToSelected(CStr(apstrSelItem3), CStr(apStrSetItemData(0,xIdx)))%>><%=apStrSetItemData(1,xIdx) %></option>
					        <% Next
					         End If %>
						</select>
					</td>
				</tr>
			</table>
			<div id="idNoPdfItem" style="display:block;height:22px"></div>
		</td>
	</tr>
	</table>
<br>
	<!-- リセットボタン -->
	<img src="<%=G_CON_IMG_BTN_SUB_RESET%>" class="img_button img_right" alt="入力リセット" onclick="asjReset();asjGetCookie();asSetKensakuDisplayOnLoad();">
<br>
</div>

	<input type="hidden" name="hidMasterStartDate" value="<%=apstrMasterStartDate%>">
	<input type="hidden" name="hidKigyoCd"	value="<%=aplngKigyoCd%>">
	<input type="hidden" name="hidTenpoCd"	value="<%=aplngTenpoCd%>">
	<input type="hidden" name="hidSessionId"value="<%=apstrSessionId%>">
	<input type="hidden" name="hidTenpoKbn" value="<%=apintTenpoKbn%>">
	<input type="hidden" name="hidMonth"	value="<%=apstrMonth%>">
	<input type="hidden" name="hidKaiPage">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
	<input type="hidden" name="hidJinkenhiKingaku_From">
	<input type="hidden" name="hidJinkenhiKingaku_To">
	<input type="hidden" name="hiddateKikanDateTo_Y" id="hiddateKikanDateTo_Y" value=""/>
	<input type="hidden" name="hiddateKikanDateTo_M" id="hiddateKikanDateTo_M" value=""/>
	<input type="hidden" name="hiddateKikanDateTo_D" id="hiddateKikanDateTo_D" value=""/>
	<input type="hidden" name="hidSelKikanDateNissu"/>
	<%'共通セレクトボックス用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= CLng(Right(Session("PROCID"),1)) %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Session("wk_ComCd") %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LogonID") %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= 9 %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrMasterStartDate %>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">
	<%'カレンダーレイヤー用hidden項目%>
	<input type="hidden" id="idCalender_HideIdName" value="idDivMain">

	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
	<input type="hidden" name="hidStrDateTime">
	<input type="hidden" id="idHidErrorFlg" name="hidErrorFlg" value="0">
</form>
<form id="idFrmMain" name="frmMain">
	<%'検索条件用hidden項目 %>
	<input type="hidden" name="hidMasterStartDate" value="<%=apstrMasterStartDate%>">
	<input type="hidden" name="hidKigyoCd"	 value="<%=aplngKigyoCd%>">
	<input type="hidden" name="hidTenpoCd"	 value="<%=aplngTenpoCd%>">
	<input type="hidden" name="hidSessionId" value="<%=apstrSessionId%>">
	<input type="hidden" name="hidTenpoKbn"  value="<%=apintTenpoKbn%>">
	<input type="hidden" name="hidMonth"	 value="<%=apstrMonth%>">
	<input type="hidden" name="hidSelTenpo">
	<input type="hidden" name="hidSelBusyo">
	<input type="hidden" name="hidSelKanriKubun">
	<input type="hidden" name="hidTaisho_Year">
	<input type="hidden" name="hidTaisho_Month">
	<input type="hidden" name="hidSelHizuke_StartY">
	<input type="hidden" name="hidSelHizuke_StartM">
	<input type="hidden" name="hidSelHizuke_StartD">    
	<input type="hidden" name="hidYoubi_Start">
	<input type="hidden" name="hiddateKikanDateTo_Y" />
	<input type="hidden" name="hiddateKikanDateTo_M" />
	<input type="hidden" name="hiddateKikanDateTo_D" />
	<input type="hidden" name="hidSelKikanDateNissu"/>	
	<input type="hidden" name="hidYoubi_End">
	<input type="hidden" name="hidSelKigyoList">
	<input type="hidden" name="hidRdoJugyoin">
	<input type="hidden" name="hidKanriKbn">
	<input type="hidden" name="hidHyoujiSyozoku">
	<input type="hidden" name="hidOuen">
	<input type="hidden" name="hidKoutuuhi">
	<input type="hidden" name="hidCountMoney">
	<input type="hidden" name="hidKeikoku"/>
	<input type="hidden" name="hidJinkenhiKingaku_From"/>
	<input type="hidden" name="hidJinkenhiKingaku_To"/>
	<input type="hidden" name="hidSelSort">
	<input type="hidden" name="hidSelPdfFormat">
	<input type="hidden" name="hidSelSetItem1">
	<input type="hidden" name="hidSelSetItem2">
	<input type="hidden" name="hidSelSetItem3">
	<input type="hidden" name="hidSelKanriKbn1">
	<input type="hidden" name="hidSelKanriKbn2">
	<input type="hidden" name="hidSelKanriKbn3">
	<input type="hidden" name="hidSelKigyoName">
	<input type="hidden" name="hidKaiPage">
	<input type="hidden" name="hidHizukePhase">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
	<input type="hidden" id="idHidStrDateTime" name="hidStrDateTime">
	<input type="hidden" name="hidCurrentTenpo" value="<% = Request("hidCurrentTenpo") %>">
</form>
</div>

	<script Language="JavaScript">
	<!--
    history.forward();

    $(function () {

        //読込時処理

        <%	If (cfTryCLng(Trim(CStr(Request("hidPageMove"))), 0) = 1) Then %>
        //画面遷移時(勤怠集計表部署から遷移)

        //初期画面表示処理
            asSetKensakuDisplayOnLoad();

        //戻るボタン有効化
        $("#imgBackToPreUrl").show();
        $("#imgBackToPreUrl").click(function(){
            frmBackToPrePage.submit();
        });

        //検索実行処理
        asKensakuExecute_FromOtherPG();

        <%	ElseIf (cfTryCLng(Trim(CStr(Request("hidPageMove"))), 0) = 2) Then %>
        //戻る遷移時(勤怠一覧表から戻る)

        //初期画面表示処理
            asSetKensakuDisplayOnLoad();

        //検索実行処理
        asKensakuExecute_FromOtherPG();

        <%	Else %>
        //通常起動時

        //Cookie取得
            asjGetCookie();
        //初期画面表示処理
        asSetKensakuDisplayOnLoad();

        <%	End If %>


        })


    //月度指定選択時innerHTMLセット
    function asjSetGatsudo(){
        var xHtml
        //年
        <% if Trim(CStr(Session("ComType"))) = 1 then %>
		xHtml= "<input type='text' name='Taisho_Year' id='Taisho_Year' class='txtNum4' maxlength='4' style='HEIGHT:20px' value='<%=apstrGatsudo_Y%>'> 年 "
		<% else %>
		xHtml= "<select size='1' name='Taisho_Year' id='Taisho_Year' style='HEIGHT: 20px; WIDTH: 60px'>"
		<% for xIdx = xYearFrom to  xYearTo %>
			<% if (xIdx = apstrGatsudo_Y) then %>
				xHtml= xHtml + "<option value='<%=xIdx%>' selected><%=xIdx%></option>"
			<% else %>
				xHtml= xHtml + "<option value='<%=xIdx%>'><%=xIdx%></option>"
			<% end if %>
		<% next%>
		xHtml= xHtml + "</select> 年 "
		<% end if %>
		    //月
		xHtml= xHtml + "<select size='1' name='Taisho_Month' id='Taisho_Month' style='HEIGHT: 20px; WIDTH: 45px'>"
		<% for xIdx = 1 to  12 %>
			<% if (xIdx = apstrGatsudo_M) then %>
				xHtml= xHtml + "<option value='<%=Right("00" & xIdx,2)%>' selected><%=xIdx%></option>"
			<% else %>
				xHtml= xHtml + "<option value='<%=Right("00" & xIdx,2)%>'><%=xIdx%></option>"
			<% end if %>
		<% next %>
		xHtml= xHtml + "</select> 月度"
			
            JavaScript:document.getElementById("divNenHtml").innerHTML = xHtml;
        document.frmKensaku.hidHizukePhase.value = 0;
    }
	
    //日付範囲指定選択時innerHTMLセット
    function asjSetHizuke(){
        var xHtml
        var xIdx
		
        //日付指定　開始日　(デフォルト：月度開始日)
        //年(管理者の場合はテキストボックス)
        <% if Trim(CStr(Session("ComType"))) = 1 then %>
		xHtml= "<input type='text' name='selHizuke_StartY' id='idHizuke_StartY' class='txtNum4' maxlength='4' style='HEIGHT:20px' value='<%=apstrHizuke_Start_Y%>'> 年 "
		<% else %>
		xHtml= "<select size='1' name='selHizuke_StartY' id='idHizuke_StartY' style='HEIGHT:20px; WIDTH:60px' onchange='afGetYoubi_Start();afGetYoubi_End();'>"
		<% for xIdx = xYearFrom to  xYearTo %>
			<% if (xIdx = apstrHizuke_Start_Y) then %>
				xHtml= xHtml + "<option value='<%=xIdx%>' selected><%=xIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=xIdx%>'><%=xIdx%></option>"
			<% end if %>
		<% next %>
		xHtml= xHtml + "</select> 年 "
		<% end if %>
		    //月
		xHtml= xHtml + "<select size='1' name='selHizuke_StartM' id='idHizuke_StartM' style='HEIGHT:20px; WIDTH:45px' onchange='afGetYoubi_Start();afGetYoubi_End();'>"
		<% for xIdx = 1 to 12 %>
			<% if (xIdx = apstrHizuke_Start_M) then %>
				xHtml= xHtml + "<option value='<%=Right("00" & xIdx,2)%>' selected><%=xIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=Right("00" & xIdx,2)%>'><%=xIdx%></option>"
			<% end if %>
		<% next %>
		xHtml= xHtml + "</select> 月 "
			    //日
			    xHtml= xHtml + "<select size='1' name='selHizuke_StartD' id='idHizuke_StartD' style='HEIGHT:20px; WIDTH:45px' onchange='afGetYoubi_Start();afGetYoubi_End();'>"
                <% for xIdx = 1 to 31 %>
                    <% if (xIdx = apstrHizuke_Start_D) then %>
                        xHtml= xHtml + "<option value='<%=Right("00" & xIdx,2)%>' selected><%=xIdx%></option>"
                    <%else%>
                        xHtml= xHtml + "<option value='<%=Right("00" & xIdx,2)%>'><%=xIdx%></option>"
                    <% end if %>
                <% next %>
                xHtml= xHtml + "</select> 日<span id='idYoubi_Start'></span> "
                        //ｶﾚﾝﾀﾞｰ画像
                        xHtml= xHtml + "<img src='<%=G_CON_IMG_CALENDER%>' valign='middle' class='point imgCalender' alt='カレンダーを表示します'"
        xHtml= xHtml + " onclick=" + '"' + "csSetCalender('idHizuke_StartY','idHizuke_StartM','idHizuke_StartD','対象期間From',null,afGetYoubi_Start,'<%=xYearFrom%>','<%=xYearTo%>',10,100);" + '"' + ">"
        xHtml= xHtml + " から "

        xHtml= xHtml + "<select id='selKikanDateNissu' name='selKikanDateNissu' onchange='afGetYoubi_End();'>"
        <% For xIdx = 1 To 31 Step 1 %>
            <% If xIdx = 31 Then %>
                xHtml= xHtml + "<option value='<%=xIdx%>' selected><%=xIdx%></option>" 
            <% Else %>
                xHtml= xHtml + "<option value='<%=xIdx%>' ><%=xIdx%></option>" 
            <% End If %>
        <% next %>
        xHtml= xHtml + "</select>日間　"
        xHtml= xHtml + "[<span id = 'lbldateKikanDateTo'></span><span id='idYoubi_End'></span>]"

        JavaScript:document.getElementById("divNenHtml").innerHTML = xHtml;
        document.frmKensaku.hidHizukePhase.value = 1;
    }


    //-->	
	</script>
<%
End Sub
%>

