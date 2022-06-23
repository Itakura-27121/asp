<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Charset = "Shift_JIS"%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/javacheck.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="../../tb/common_old/include.asp"-->
<!--#INCLUDE FILE="../../te/common/include.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<!--#INCLUDE FILE="update.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面表示
'*  備考        :
'*  更新履歴    : Rev 11.12.13 新規作成 by 神田
'*              : Rev 12.8.8   週間ｼﾌﾄ入力用に関数共通化 by 神田
'*              : Rev 12.9.14  新勤怠4次フェーズ対応 by 神田
'*              : Rev 14.9.22  勤怠シフト改修三次 by 内田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.8.24  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 16.1.13  tb/common → tb/common_old に変更（エラー検知ログ未対応のため）  by 土井
'*              : Rev 16.4.1   No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 18.4.12 【保守対応】必要合計人数・合計シフト人数の色付けがされない不具合を修正（help-2401） by 末永
'*              : Rev 20.6.15  No.159 シフト入力で2桁の勤務区分を対応（s-1068） by 吉村み
'*              : Rev 21.8.4   No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No12 by 吉村
'*              : Rev 22.6.23 V2A9-394 シフト入力　画面がずれる(help-8008) by大隈
'************************************************************************
%>

<%
'◆ 変数宣言 ◆

'SESSION情報変数
Dim aplngLogonKigyoCd	'ﾛｸﾞｲﾝ企業CD
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apintFcMode			'(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apstrLogonUserId	'ﾛｸﾞｵﾝﾕｰｻﾞID

'検索部引継用変数
Dim apintKensakuJouken		'検索条件(1:シフトを作成する 2:シフトを作成する(複写) 3:警告者を表示する 4:メールを送信する)
Dim apintHyojiJouken		'表示条件条件(1:日付指定 2:従業員指定)
Dim aplngSelKigyoCd			'選択企業CD
Dim aplngSelTenpoCd			'選択店舗CD
Dim aplngSelTenpoIdx		'選択店舗INDEX
Dim aplngSelBusyoCd			'選択部署
Dim apstrDateFrom			'検索日付From
Dim apstrDateTo				'検索日付To
Dim apstrDateCopyS          '複写先対象日付From
Dim apstrDateCopyE          '複写先対象日付To
Dim aplngSyainKbn			'従業員区分(0:社員 1:PA 2:全員)
Dim aplngSyainCd			'従業員CD
Dim apstrSyainNm			'氏名
Dim apstrBirthDay			'年齢
Dim apintShinseiYotei		'申請・予定表示
Dim apintJinkenhi           '人件費予算/予測を表示する
Dim apintHituyoNinzu        '必要合計人数を表示する
Dim apintKeikokusha         '警告者のみ表示する
Dim apintShokuzaiTanni_Tenpo'所属単位表示(店舗)
Dim apintShokuzaiTanni_Busho'所属単位表示(部署)
Dim apstrKanriKubun			'管理区分(配列)
Dim apintNyuryoku           '入力方法(0:シフトパターン選択 1:時間入力 2:シフトパターン順＋時間入力)
Dim apintCopyToDisplay      '複写先表示内容(0:複写元表示情報 1:複写先情報を優先 2:複写先申請情報（休暇のみ）を優先 3:複写先申請情報を優先)
Dim apintSort				'ソート順(0:シフトパターン順 1:入力順 2:部署順)
Dim apstrTimeFrom			'時間指定From
Dim apstrTimeTo				'時間指定To
Dim apstrWorkTimeFrom		'労働時間From
Dim apstrWorkTimeTo			'労働時間To
Dim apstrRestTime			'休憩時間
Dim apstrShiftRest			'休憩加味するか(0:加味しない / 1:加味する)

Dim apblnDateFor            '検索期間ﾌﾗｸﾞ(False:年月日(単日)検索 True:対象期間検索)

'勤怠系ﾏｽﾀ取得用
Dim aplngFcKigyoCd			'FC企業かﾛｸﾞｲﾝ企業か(FC企業:M_企業修正.FC店舗設定=1 And 店舗=FC店舗)
'Phase
Dim apintPhase				'ﾌｪｰｽﾞ(1:再計算 2:更新 3:年月日⇔従業員検索)
'シフト基本マスタ情報
Dim apstrKaisiTime			'開始時間
Dim apintBunseki			'分析時間単位
'勤怠基本マスタ情報
Dim apintShiftSumNinzuKubun	'合計ｼﾌﾄ人数表示区分[0:総時間数換算 / 1:総人数換算]
Dim apintTimeDisp	        '時間表示方法[1：10進表示/2：60進表示]


'店舗情報
Dim apintFcKubun			'FC区分(1:FC店舗)
Dim apintFlagManageBusho	'部署管理単位(0:企業単位/1:店舗単位)

'明細部取得用変数
Dim apstrSessionId			'SESSIONID
Dim apstrCreateDate			'ﾜｰｸ作成日時
Dim apstrTblData()			'対象社員ﾏｽﾀﾃﾞｰﾀ
Dim aplngDataCnt			'対象社員ﾏｽﾀﾃﾞｰﾀ総数
Dim aplngDataTotalCnt		'検索ﾃﾞｰﾀ総数【「警告」検索用変数】
Dim apstrShiftData()		'シフトデータ【画面表示させる配列】
Dim apstrShiftDataCopyFrom()    '複写元シフトデータ【画面表示させる配列】
Dim apstrShiftDataCopyTo()  '複写先シフトデータ【画面表示させる配列】
Dim apstrHaichiF()			'人員配置F,申請Fﾃﾞｰﾀ
Dim apstrHaichiCnt			'人員配置F,申請Fﾃﾞｰﾀ件数
Dim apstrHaichiFCopyFrom()	'人員配置F,申請Fﾃﾞｰﾀ(複写元)
Dim apstrHaichiCntCopyFrom	'人員配置F,申請Fﾃﾞｰﾀ件数(複写元)
Dim apstrHaichiFCopyTo()	'人員配置F,申請Fﾃﾞｰﾀ(複写先)
Dim apstrHaichiCntCopyTo	'人員配置F,申請Fﾃﾞｰﾀ件数(複写先)
Dim apstrJinin()			'必要人員数ﾃﾞｰﾀ
Dim apintJininCnt			'必要人員数ﾃﾞｰﾀ件数
Dim apstrWorkData()			'ﾜｰｸ取得ﾃﾞｰﾀ
Dim apstrWorkDataCopyFrom()	'ﾜｰｸ取得ﾃﾞｰﾀ(複写元)
Dim apstrWorkDataCopyTo()	'ﾜｰｸ取得ﾃﾞｰﾀ(複写先)
Dim apstrKinmuKubunData()	'勤務区分ﾃﾞｰﾀ
Dim aplngKinmuKubunCnt		'勤務区分ﾃﾞｰﾀ件数
Dim apstrPatternList()		'ｼﾌﾄﾊﾟﾀｰﾝﾘｽﾄﾃﾞｰﾀ
Dim apintPatternListCnt		'ｼﾌﾄﾊﾟﾀｰﾝﾘｽﾄﾃﾞｰﾀ件数

'ヘッダー部計算値
Dim aplngUriage_Yosan		'売上[予算]
Dim aplngUriage_Yosoku		'売上[予測]
Dim aplngJinkenhi			'人件費
Dim aplngJinkenRitu_Yosan	'人件費率[予算]
Dim aplngJinkenRitu_Yosoku	'人件費率[予測]
Dim aplngTotalWorkTime()	'総労働時間(合計/社員/PA)
Dim aplngShiftJinkenhi()	'ｼﾌﾄ人件費(合計/社員/PA)
Dim aplngShiftJinkenRitu_Yosan() 'ｼﾌﾄ人件費率[予算](合計/社員/PA)
Dim aplngShiftJinkenRitu_Yosoku()'ｼﾌﾄ人件費率[予測](合計/社員/PA)

'警告条件データ
Dim aplngAlertCount			'警告条件データ総数
Dim apstrAlertData()		'警告条件データ

'項目データ
Dim apstrItemDisplay()		'明細項目の表示非表示設定
Dim aplngItemDisplayCnt		'明細項目の表示数
Dim aplngItemTableWidth		'明細項目のテーブル幅

'祝日データ
Dim apstrHolidayData()		'祝日データ
Dim aplngHolidayCount		'祝日データ総数

'メール送信者データ
Dim apstrMailSendData()		'メール送信者データ
Dim aplngMailSendCount		'メール送信者総数

'従業員入替処理用変数
Dim aplngChangeMotoCode		'入替元社員CD
Dim aplngChangeMotoDate		'入替元年月日
Dim aplngChangeSakiCode		'入替先社員CD
Dim aplngChangeMotoDateCopyTo	'入替元年月日(複写先)

'『年月日⇔従業員』用変数
Dim apstrDateSpanFrom		'『年月日⇔従業員』用日付(From)
Dim apstrDateSpanTo			'『年月日⇔従業員』用日付(To)
Dim aplngSwitchShainCd		'『年月日⇔従業員』用社員CD

Dim apintCopyToShiftCnt     'ｼﾌﾄ入力されている複写先件数
Dim apblnCopyFromHoliday    '複写が全て公休かどうか

Dim apblnEnableLinkTEF21    '期間シフト入力へのリンク有無

Const CON_KOUKYU = "O2"

	'○ﾌｪｰｽﾞ
	apintPhase = Request("hidPhase")

    If CStr(apintPhase) = "" Then
        'データ取得時アクセスログの出力
        Call csWriteAccessLog("シフト入力")
    End If

	'メイン
    Set apRequestDataMap = New RequestDataMap
    Set apPageMoveUtil = New PageMoveUtil
	Call asMain()
    Set apPageMoveUtil = Nothing
    Set apRequestDataMap = Nothing
	
	'DB接続解除
	Call cfCloseDatabase()

%>

<%
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain() 
'*  機能概要    : 明細画面メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.12.13 新規作成 by 神田
'*              : Rev 14.9.22  勤怠シフト改修三次 by 内田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.8.24  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 16.4.1   No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 21.8.4   No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
Dim xTemp()
Dim xCnt
Dim xSql
Dim xKanriKubun
Dim xMeisaiJouken


	'セッションチェック
	If Not cfSessionCheck_t Then Exit Sub

	'DB接続
	If Not(cfConnectDatabase()) Then
		Call asMakeHtml_Error(99)
		Exit Sub
	End If

	'◆◆◆各値の取得処理◆◆◆
	'○ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
    apintTenpoKbn	  = 9
	apintFcMode       = CLng(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	'○検索画面引継
	apintKensakuJouken = Request("radKensakuJyouken")	'検索条件
	'検索条件
	apintHyojiJouken = Request("radHyojiJyouken")	    '表示条件
	If CStr(apintPhase) = "3" Then
		apintHyojiJouken = Request("hidRadHyojiJouken")
	End If
	aplngSelKigyoCd  = Request("selKigyo")	'選択企業CD
	aplngSelTenpoIdx = Request("selTenpo")	'選択店舗INDEX
	'選択店舗
	If Cstr(SESSION("wk_ComType")) = CON_TENPO Then
	    '店舗ログイン
	    aplngSelTenpoCd = CLng(Trim(CStr(Session("wk_BrcCD"))))
	Else
	    '上記以外の場合は店舗INDEXから店舗CDを取得
    	If Not afGetTenpoCdFromIndex() Then Exit Sub
    End If
	aplngSelBusyoCd  = Request("selBusyo")	'選択部署
	'選択部署
	If CStr(aplngSelBusyoCd) = "0" Then
		aplngSelBusyoCd = "NOSELECT"
	Else
		aplngSelBusyoCd = aplngSelBusyoCd
	End If
	aplngSyainKbn            = Request("rdoSyainKbn")			'従業員区分
	aplngSyainCd             = Request("txtSyainCd")			'従業員
	apstrBirthDay            = Request("rdoBirthDay")			'年齢
	apintShinseiYotei        = Request("chkShinseiYotei")		'申請予定表示
	apintJinkenhi            = Request("chkJinkenhi")		    '人件費予算表示する
	apintHituyoNinzu         = Request("chkHituyoNinzu")		'必要合計人数表示
	apintKeikokusha          = Request("chkKeikokusha")		    '警告者のみ表示
	apintShokuzaiTanni_Tenpo = Request("chkShozokuTanni_Tenpo")	'所属単位表示(店舗)
	apintShokuzaiTanni_Busho = Request("chkShozokuTanni_Busho")	'所属単位表示(部署)
	apintNyuryoku            = Request("rdoNyuryoku")			'入力方法
	apintCopyToDisplay       = Request("rdoCopyToDisplay")		'複写先表示内容
	apintSort                = Request("hidSort")				'ｿｰﾄ順
	apstrDateFrom            = Request("hidDateFrom")			'対象日付(From)
	apstrDateTo              = Request("hidDateTo")				'対象日付(To)
	apstrDateCopyS           = Request("hidDateCopyS")			'複写先対象日付(From)
	apstrDateCopyE           = Request("hidDateCopyE")			'複写先対象日付(To)
    apblnUseAppApply         = (Trim(Request("hidUseAppApply")) = "1")  'アプリ申請機能の利用企業の場合にTrue

    
    If CStr(aplngSyainCd) <> "" Then
    	aplngNaibuSyainCd = 0 
        '(検索条件の)表示用社員CDから社員CDを取得
        If Not cfGetNaibuShainCD(aplngLogonKigyoCd, aplngSyainCd, aplngNaibuSyainCd) Then 
        	Call asMakeHtml_Error(99)
        	Exit Sub 
        End if
        '内部用社員CD取得できなかった場合のチェック
        if clng(aplngNaibuSyainCd) = 0 then
        	Call asMakeHtml_Error(11)
        	Exit Sub
        end if
    End If
    
	'対象日付
	If (CLng(apintKensakuJouken) = 1 or CLng(apintKensakuJouken) = 2) and CLng(apintHyojiJouken) = 1 Then
	    '(シフトを作成するorシフトを作成する(複写)) and 日付指定の場合は単日検索
	    apblnDateFor = False
	Else
	    '上記以外は期間検索
	    apblnDateFor = True
	End If
	
	If apblnDateFor = False Then
	    '単日検索の場合は対象期間の開始終了を同じにする
		apstrDateTo = apstrDateFrom
		apstrDateCopyE = apstrDateCopyS
	End If
	If CStr(apintPhase) = "3" Then
		If CLng(apintHyojiJouken) = 2 Then
			'『年月日→従業員』の場合
			apstrDateFrom = Request("hidDateSpanFrom")
			apstrDateTo   = Request("hidDateSpanTo")
		Else
			'『従業員→年月日』の場合
			apstrDateFrom = Request("hidSwitchDate")
			apstrDateTo   = Request("hidSwitchDate")
		End If
	End If
	'管理区分
	If CStr(Request("selKanriKubun_1")) = "0" And CStr(Request("selKanriKubun_2")) = "0" And CStr(Request("selKanriKubun_3")) = "0" Then
		apstrKanriKubun = ""
	Else
		xKanriKubun = ""
		If CStr(Request("selKanriKubun_1")) <> "0" Then
			xKanriKubun = CLng(Right(Request("selKanriKubun_1"),2))
		End If
		If CStr(Request("selKanriKubun_2")) <> "0" Then
			If xKanriKubun = "" Then
				xKanriKubun = CLng(Right(Request("selKanriKubun_2"),2))
			Else
				xKanriKubun = xKanriKubun & "," & CLng(Right(Request("selKanriKubun_2"),2))
			End If
		End If
		If CStr(Request("selKanriKubun_3")) <> "0" Then
			If xKanriKubun = "" Then
				xKanriKubun = CLng(Right(Request("selKanriKubun_3"),2))
			Else
				xKanriKubun = xKanriKubun & "," & CLng(Right(Request("selKanriKubun_3"),2))
			End If
		End If
		apstrKanriKubun = Split(xKanriKubun,",")
	End If
	'警告条件
	apstrTimeFrom     = Request("txtTimeFrom")		'時間指定(From)
	apstrTimeTo       = Request("txtTimeTo")		'時間指定(To)
	apstrWorkTimeFrom = Request("txtWorkTimeFrom")	'労働時間(From)
	apstrWorkTimeTo   = Request("txtWorkTimeTo")	'労働時間(To)
	apstrRestTime     = Request("txtRestTime")		'休憩時間
	apstrShiftRest    = Request("hidShiftRestCheck")'ｼﾌﾄ可能時間

    '部署管理単位
    If Trim(Request("hidFlagManageBusho")) = "" Then    
        '初期値は企業単位
        apintFlagManageBusho = P_CON_BUSHO_MANAGE_FLAG_KIGYO
    Else
        apintFlagManageBusho = Request("hidFlagManageBusho")
    End If


	'期間シフトor予実表からの遷移時フラグ
	apintPageMove = Request("hidPageMove")			'画面遷移モード

	'○明細引継項目
	'SESSIONID
	If Trim(Request("hidSessionId")) = "" Then
		apstrSessionId = Session.SessionID
	Else
		apstrSessionId = Trim(Request("hidSessionId"))
	End If
	'作成日時
	If Trim(Request("hidCreateDate")) = "" Then
		apstrCreateDate = cfSetDatetime()
	Else
		apstrCreateDate = Trim(Request("hidCreateDate"))
	End If
	'従業員入替用変数
	aplngChangeMotoCode = Request("hidChangeMotoCode")	'入替元社員CD(社員CD)
	aplngChangeMotoDate = Request("hidChangeMotoDate")	'入替元年月日
	aplngChangeSakiCode = Request("hidChangeSakiCode")	'入替先社員CD(表示用社員CD)
	aplngChangeMotoDateCopyTo = Request("hidChangeMotoDateCopyTo")	'入替元年月日(複写先)

    If CStr(aplngChangeSakiCode) <> "" Then
		aplngNaibuChangeSakiSyainCd = 0 
        '(検索条件の)表示用社員CDから社員CDを取得
        If Not cfGetNaibuShainCD(aplngLogonKigyoCd, aplngChangeSakiCode, aplngNaibuChangeSakiSyainCd) Then 
        	Call asMakeHtml_Error(99)
        	Exit Sub 
        End if
        '内部用社員CD取得できなかった場合のチェック
        if clng(aplngNaibuChangeSakiSyainCd) = 0 then
        	Call asMakeHtml_Error(11)
        	Exit Sub
        end if
    End If
    
	'『年月日⇔従業員』用日付
	If CStr(apintPhase) = "" Then
		'初期検索時
		Select Case CLng(apintKensakuJouken)
		Case 1  'シフトを作成する
		    If CLng(apintHyojiJouken) = 1 Then
			    '「年月日」検索の場合
			    apstrDateSpanFrom = Format(DateAdd("d",-7,apstrDateFrom),"yyyy/mm/dd")
			    apstrDateSpanTo   = Format(DateAdd("d",7,apstrDateFrom),"yyyy/mm/dd")
		    Else
			    '「従業員」検索の場合
			    apstrDateSpanFrom = apstrDateFrom
			    apstrDateSpanTo   = apstrDateTo
		    End If
		Case 2  'シフトを作成する(複写)
		    If CLng(apintHyojiJouken) = 1 Then
			    '「年月日」検索の場合
			    apstrDateSpanFrom = Format(DateAdd("d",-7,apstrDateCopyS),"yyyy/mm/dd")
			    apstrDateSpanTo   = Format(DateAdd("d",7,apstrDateCopyS),"yyyy/mm/dd")
		    Else
			    '「従業員」検索の場合
			    apstrDateSpanFrom = apstrDateCopyS
			    apstrDateSpanTo   = apstrDateCopyE
		    End If
		Case Else   '警告者を表示する,メールを送信する
			apstrDateSpanFrom = apstrDateFrom
			apstrDateSpanTo   = apstrDateTo
		End Select
	Else
		apstrDateSpanFrom = Request("hidDateSpanFrom")
		apstrDateSpanTo   = Request("hidDateSpanTo")
	End If
	'『年月日⇔従業員』用社員CD
	aplngSwitchShainCd = Request("hidSwitchShainCd")

    If CStr(aplngSwitchShainCd) <> "" Then
        '(検索条件の)表示用社員CDから社員CDを取得
        If Not cfGetNaibuShainCD(aplngSelKigyoCd, aplngSwitchShainCd, aplngNaibuSyainCd) Then Exit Sub
    End If


    '★画面遷移時戻ってくるためにPageMoveUtilにデータを設定する
    Call apPageMoveUtil.SetItem("intExecKubun", apintKensakuJouken)             '検索条件
    Call apPageMoveUtil.SetItem("radKensakuJyouken", Request("radHyojiJyouken"))'検索条件部の表示条件(1:日付指定 2:従業員指定)
    Call apPageMoveUtil.SetItem("hidselDate", Request("hidDateFrom"))           '対象年月日(FROM)
    Call apPageMoveUtil.SetItem("hidselDateTo", Request("hidDateTo"))           '対象年月日(TO)
    Call apPageMoveUtil.SetItem("selKigyo", aplngSelKigyoCd)                    '選択企業CD
    Call apPageMoveUtil.SetItem("selTenpo", aplngSelTenpoIdx)                   '選択店舗INDEX
    Call apPageMoveUtil.SetItem("selBusyo", CLng(Request("selBusyo")))          '選択部署CD
    Call apPageMoveUtil.SetItem("intJugyoinKubun", aplngSyainKbn)               '従業員区分
    Call apPageMoveUtil.SetItem("txtSyainCd", aplngSyainCd)                     '従業員CD
    Call apPageMoveUtil.SetItem("intAgeKubun", apstrBirthDay)                   '年齢
    Call apPageMoveUtil.SetItem("intKanrikubun1", CLng(Right(Request("selKanriKubun_1"),2)))    '管理区分1
    Call apPageMoveUtil.SetItem("intKanrikubun2", CLng(Right(Request("selKanriKubun_2"),2)))    '管理区分2
    Call apPageMoveUtil.SetItem("intKanrikubun3", CLng(Right(Request("selKanriKubun_3"),2)))    '管理区分3
    Call apPageMoveUtil.SetItem("strTimeFrom", apstrTimeFrom)                   '警告条件：時間指定(FROM)
    Call apPageMoveUtil.SetItem("strTimeTo", apstrTimeTo)                       '警告条件：時間指定(TO)
    Call apPageMoveUtil.SetItem("strWorkTimeFrom", apstrWorkTimeFrom)           '警告条件：労働時間(FROM)
    Call apPageMoveUtil.SetItem("strWorkTimeTo", apstrWorkTimeTo)               '警告条件：労働時間(TO)
    Call apPageMoveUtil.SetItem("strRestTime", apstrRestTime)                   '警告条件：休憩時間
    Call apPageMoveUtil.SetItem("intShinseiYotei", apintShinseiYotei)           '表示内容：申請/予定を表示する
    Call apPageMoveUtil.SetItem("intJinkenhi", apintJinkenhi)                   '表示内容：人件費予算/予測を表示する 
    Call apPageMoveUtil.SetItem("intHituyoNinzu", apintHituyoNinzu)             '表示内容：必要合計人数を表示する 
    Call apPageMoveUtil.SetItem("intKeikokusha", apintKeikokusha)               '表示内容：警告者のみ表示する 
    Call apPageMoveUtil.SetItem("intShokuzaiTanni_Tenpo", apintShokuzaiTanni_Tenpo) '所属単位を表示する/店舗
    Call apPageMoveUtil.SetItem("intShokuzaiTanni_Busho", apintShokuzaiTanni_Busho) '所属単位を表示する/部署
    Call apPageMoveUtil.SetItem("intNyuryoku", apintNyuryoku)                   '入力方法
    Call apPageMoveUtil.SetItem("intCopyToDisplay", apintCopyToDisplay)         '複写先表示内容
    Call apPageMoveUtil.SetItem("hidSort", apintSort)                           '表示順
    Call apPageMoveUtil.SetItem("intPhase", apintPhase)                         'ﾌｪｰｽﾞ(1:再計算 2:更新 3:年月日⇔従業員検索)
    Call apPageMoveUtil.SetItem("lngSwitchShainCd", aplngSwitchShainCd)         '『年月日⇔従業員』用社員CD
    Call apPageMoveUtil.SetItem("hidSwitchDate", Request("hidSwitchDate"))      '『年月日⇔従業員』用対象日付
    Call apPageMoveUtil.SetItem("intHyojiJouken", apintHyojiJouken)             '『年月日⇔従業員』用の表示条件(1:日付指定 2:従業員指定)



    apintCopyToShiftCnt = 0
    apblnCopyFromHoliday = false

    '期間シフト表へのリンク表示判定
    apblnEnableLinkTEF21 = cfCheckUseFunction_t("tef21" & apintFcMode, False)
    If apintPageMove = 1 Then
        '他画面からの遷移の場合は非表示
        apblnEnableLinkTEF21 = False
    End If

	'◆◆◆勤怠系ﾏｽﾀをﾛｸﾞｲﾝ・FC企業どちらで見るかをｾｯﾄ◆◆◆
	If Not afSetFcKigyoCode() Then Exit Sub

	'◆◆◆開始時間取得◆◆◆
	xSql = "SELECT 開始時間,分析時間単位 FROM M_ｼﾌﾄ基本 "
	xSql = xSql & " WHERE 企業CD = " & aplngFcKigyoCd
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
		Case SQL_SUCCESS
			apstrKaisiTime = Left(xTemp(0,0),2)
			apintBunseki   = CLng(xTemp(1,0))
		Case SQL_DATA_NONE
			Call asMakeHtml_Error(3)
			Exit Sub
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Sub
	End Select

	'◆◆◆合計ｼﾌﾄ人数表示区分の取得◆◆◆
	xSql = "SELECT ISNULL(合計ｼﾌﾄ人数表示区分,0) AS 合計ｼﾌﾄ人数表示区分 "
	xSql = xSql & "  FROM M_企業修正 "
	xSql = xSql & " WHERE 企業CD = " & aplngFcKigyoCd
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
		Case SQL_SUCCESS
			apintShiftSumNinzuKubun = CLng(xTemp(0,0))
		Case SQL_DATA_NONE
			Call asMakeHtml_Error(3)
			Exit Sub
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Sub
	End Select

	'◆◆◆時間表示方法の取得◆◆◆★
	xSql = "SELECT 時間表示方法 "
	xSql = xSql & "  FROM M_勤怠基本 "
	xSql = xSql & " WHERE 企業CD = " & aplngFcKigyoCd
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
		Case SQL_SUCCESS
			apintTimeDisp = CLng(xTemp(0,0))
		Case SQL_DATA_NONE
            apintTimeDisp = P_CON_TIMEDISP_10
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Sub
	End Select


	'◆◆◆社員名取得◆◆◆
    If aplngSyainCd <> "" Then
		'社員名を取得
		If Not(afGetDat_SyainName()) Then Exit Sub
	End If


	'◆◆◆ワークデータ更新処理(update.asp)◆◆◆
	If CStr(apintPhase) <> "" Then
		'更新データの作成
		If Not(afGetData()) Then Exit Sub
		'ワーク更新処理
		If Not(afUpdData()) Then Exit Sub

		If CStr(aplngChangeMotoCode) <> "" And CStr(aplngChangeSakiCode) <> "" Then
			'入替元社員CD・入替先社員CDが存在する場合
			
			If CLng(apintKensakuJouken) = 2 Then
			    '複写時は従業員代替処理を行う
			    '表示用データ代替
    			If Not (afSubstituteWorkUpdate(false)) Then Exit Sub
    			'複写元データ代替
    			If Not (afSubstituteWorkUpdate(true)) Then Exit Sub
    			'複写先データ代替
    			If Not (afSubstituteWorkUpdate_CopyTo()) Then Exit Sub
			Else
			    'ｼﾌﾄ作成時は従業員入替処理を行う
			    If Not (afChangeWorkUpdate()) Then Exit Sub
			End If
		End If

		'人件費計算処理
		Select Case cfUpdateKintaiJinkenhi(apstrSessionId, apstrCreateDate, apstrLogonUserId, aplngSelKigyoCd, apstrDateSpanFrom, apstrDateSpanTo)
			Case SQL_NG, G_CON_TB_RETURN_VAL_DB_ERROR, G_CON_TB_RETURN_VAL_OTHER_ERROR, G_CON_TB_RETURN_VAL_SHIFT_OVERLAP
			'DBエラー, 勤怠共通関数DBエラー, 勤怠共通関数その他エラー, シフト重複
				Call asMakeHtml_Error(99)
				Exit Sub
			Case G_CON_TB_RETURN_VAL_NODATA, G_CON_TB_RETURN_VAL_SUCCESS
			'対象データ無し, 処理成功
		End Select
	End If

	'◆◆◆データ更新処理(update.asp)◆◆◆
	If CStr(apintPhase) = "2" Then

		'WE_月給人件費の登録
		If CLng(apintKensakuJouken) = 1 Then    'シフト作成
	        If Not cfInsertGekkyuWorkTable(apstrSessionId, apstrCreateDate, apstrDateFrom, apstrDateTo) Then
		        Call asMakeHtml_Error(99)
		        Exit Sub
	        End If
    	Else    '複写時
	        If Not cfInsertGekkyuWorkTable(apstrSessionId, apstrCreateDate, apstrDateCopyS, apstrDateCopyE) Then
		        Call asMakeHtml_Error(99)
		        Exit Sub
	        End If
    	End If

		objConn.BeginTrans	'ﾄﾗﾝｻﾞｸｼｮﾝ開始

		'更新処理(E_人員配置F)
		If Not(cfKoushinJininhaichiFromWork(apstrSessionId, apstrCreateDate)) Then
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			Call asMakeHtml_Error(99)
			Exit Sub
		End If

		'更新処理(E_勤怠F,E_応援F)
		If Not(afKoushinEKintaiFileFromWork_TEF060()) Then
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			Call asMakeHtml_Error(99)
			Exit Sub
		End If

		'更新処理(E_月給人件費)
		If Not cfKoushinGekkyuFileFromWork(apstrSessionId, apstrCreateDate) Then
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			Call asMakeHtml_Error(99)
			Exit Sub
		End If

		objConn.CommitTrans	'ｺﾐｯﾄ


		'ストアド：PE_公休ｼﾌﾄ登録を呼出して、月給者の公休データ作成
		If CLng(apintKensakuJouken) = 1 Then    'シフト作成
		    If Not afExecutePEKoukyuShift(apstrSessionId, apstrCreateDate, apstrDateFrom, apstrDateTo, apstrLogonUserId) Then
			    Call asMakeHtml_Error(99)
			    Exit Sub
		    End If
    	Else    '複写時
		    If Not afExecutePEKoukyuShift(apstrSessionId, apstrCreateDate, apstrDateCopyS, apstrDateCopyE, apstrLogonUserId) Then
			    Call asMakeHtml_Error(99)
			    Exit Sub
		    End If
    	End If

		'処理終了メッセージ
		Call asMakeHtml_Error(10)
		Exit Sub
	End If

	'◆◆◆明細データ取得処理◆◆◆
	Select Case CLng(apintKensakuJouken)
		Case 1, 2
		    If apintHyojiJouken = 1 Then
		    '「年月日」検索
        		If CLng(apintKensakuJouken) = 1 Then    'シフト作成
    			    '検索データ取得
		    	    If Not(afGetData_ShiftSF(apstrDateFrom, "", true)) Then Exit Sub
			        'ワークデータ取得
			        If Not afGetWorkData(apstrDateFrom, 0, 0) Then Exit Sub

			        'データ配列セット
			        Call asSetData(0, apstrShiftData, apstrWorkData)

			        'WE_月給人件費の登録
			        If Not cfInsertGekkyuWorkTable(apstrSessionId, apstrCreateDate, apstrDateFrom, apstrDateTo) Then
				        Call asMakeHtml_Error(99)
				        Exit Sub
			        End If

		    	Else    '複写時
				    '検索データ取得
    	    	    If Not(afGetData_ShiftSF(apstrDateCopyS, apstrDateFrom, true)) Then Exit Sub
			        'ワークデータ取得(複写先)
			        If Not afGetWorkData(apstrDateCopyS, 0, 1) Then Exit Sub
			        'ワークデータ取得(複写元)
			        If Not afGetWorkData(apstrDateFrom, 0, 2) Then Exit Sub
			        
			        '複写元が全て公休の場合、処理中断
			        If apblnCopyFromHoliday = false Then
            			asMakeHtml_Error(15)
			            Exit Sub
			        End If

			        'データ配列セット(複写先)
			        Call asSetData(1, apstrShiftDataCopyTo, apstrWorkDataCopyTo)
			        'データ配列セット(複写元)
			        Call asSetData(2, apstrShiftDataCopyFrom, apstrWorkDataCopyFrom)

			        'ワークデータ登録(表示用)
			        If Not afInsertWorkTable_Copy(apstrDateCopyS, apstrDateFrom) Then Exit Sub
    	    	    If Not(afGetData_ShiftSF(apstrDateCopyS, apstrDateFrom, false)) Then Exit Sub
			        'ワークデータ取得(表示用)
			        If Not afGetWorkData(apstrDateCopyS, 0, 0) Then Exit Sub
			        'データ配列セット(表示用)
			        Call asSetData(3, apstrShiftData, apstrWorkData)

			        'WE_月給人件費の登録
			        If Not cfInsertGekkyuWorkTable(apstrSessionId, apstrCreateDate, apstrDateCopyS, apstrDateCopyE) Then
				        Call asMakeHtml_Error(99)
				        Exit Sub
			        End If

		    	End If

			    'ﾍｯﾀﾞｰ情報取得
			    If Not afGetTotalData() Then Exit Sub

			    '警告条件情報取得
			    If Not afGetAlertData() Then Exit Sub

			    '項目表示区分を取得
			    If Not afGetItemDisplay() Then Exit Sub

			    'HTML作成
			    Call asEditHTML()

		    Else
		    '「従業員」検索
		        '検索データ取得
		        If Not(afSetData_Jugyoin(0)) Then Exit Sub
		        
		        If CLng(apintKensakuJouken) = 2 Then
		            '表示用データ
    		        If Not(afSetData_Jugyoin(1)) Then Exit Sub
		        End If

			    If CLng(apintKensakuJouken) = 2 Then
			        '複写元が全て公休の場合、処理中断
			        If apblnCopyFromHoliday = false Then
            			asMakeHtml_Error(15)
			            Exit Sub
			        End If
			    End If

        		If CLng(apintKensakuJouken) = 1 Then    'シフト作成
			        'WE_月給人件費の登録
			        If Not cfInsertGekkyuWorkTable(apstrSessionId, apstrCreateDate, apstrDateFrom, apstrDateTo) Then
				        Call asMakeHtml_Error(99)
				        Exit Sub
			        End If
		    	Else    '複写時
			        'WE_月給人件費の登録
			        If Not cfInsertGekkyuWorkTable(apstrSessionId, apstrCreateDate, apstrDateCopyS, apstrDateCopyE) Then
				        Call asMakeHtml_Error(99)
				        Exit Sub
			        End If
		    	End If

			    'ﾍｯﾀﾞｰ情報取得
			    If Not afGetTotalData() Then Exit Sub

			    '警告条件情報取得
			    If Not afGetAlertData() Then Exit Sub

			    '項目表示区分を取得
			    If Not afGetItemDisplay() Then Exit Sub

			    '祝日データ取得
			    If Not afGetHoliday() Then Exit Sub

			    'HTML作成
			    Call asEditHTML()
            End If
		Case 3
		'「警告」検索

			'検索データ取得
			If Not afGetData_Alert() Then Exit Sub

			'警告条件情報取得
			If Not afGetAlertData() Then Exit Sub

			'項目表示区分を取得
			If Not afGetItemDisplay() Then Exit Sub

			'祝日データ取得
			If Not afGetHoliday() Then Exit Sub

			'HTML作成
			Call asEditHTML()

		Case 4
		'「メール送信」検索
			'従業員一覧データを取得
			If Not afGetMailSendList() Then Exit Sub

			'HTML作成
			Call asMakeHtml_MailList()
	End Select
	
    If CStr(apintPhase) = "" Then
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("シフト入力")
    End If
	
End Sub
%>

<%

Function afGetTenpoCdFromIndex()
'************************************************************************
'*  関数名　　: Function afGetTenpoCdFromIndex()
'*  機能概要　: 店舗INDEXから店舗CDの取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xParameterList

	Set xParameterList = New ParameterList

	afGetTenpoCdFromIndex = False
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngSelKigyoCd, aplngSelTenpoIdx, xParameterList)
	xSql = xSql & "       ) WK_選択店舗"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt, xData, "afGetTenpoCdFromIndex(meisai.asp)", Session("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTenpoCdFromIndex(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			asMakeHtml_Error(99)
        	Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			asMakeHtml_Error(99)
        	Set xParameterList = Nothing
			Exit Function
		Case SQL_SUCCESS
	End Select

	aplngSelTenpoCd = xData(1,0)

	Set xParameterList = Nothing

	afGetTenpoCdFromIndex = True

End Function
%>

<%
Function afSetFcKigyoCode()
'************************************************************************
'*  関数名　　: Function afSetFcKigyoCode()
'*  機能概要　: FC企業CDを使用するか判断[←勤怠系ﾏｽﾀで使用する企業CD]
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xData
Dim xFcKigyo

	afSetFcKigyoCode = False

	'選択企業をｾｯﾄ
	aplngFcKigyoCd = aplngSelKigyoCd

	'FC区分を初期値にセット
	apintFcKubun = 0

	xSql = ""
	xSql = xSql & "SELECT FCｵｰﾅｰ企業CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aplngSelKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aplngSelTenpoCd
	xSql = xSql & "   AND 真FC区分 = 1 "
	Select Case cfGetSearchData(xSql, xFcKigyo, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afSetFcKigyoCode(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			asMakeHtml_Error(99)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し⇒ﾛｸﾞｲﾝ企業
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り⇒FC店舗設定を確認

			'FC区分をセット
			apintFcKubun = 1

			xSql = ""
			xSql = xSql & "SELECT FC店舗設定"
			xSql = xSql & "  FROM M_企業修正"
			xSql = xSql & " WHERE 企業CD = " & xFcKigyo
			xSql = xSql & "   AND FC店舗設定 = 1 "
			'店舗CDﾃﾞｰﾀ取得
			Select Case cfGetSearchData(xSql, xData, False)
				Case SQL_NG
				'ｴﾗｰ
					Call csOutputLogTxt(err.number, "afSetFcKigyoCode(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
					asMakeHtml_Error(99)
					Exit Function
				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し⇒ﾛｸﾞｲﾝ企業
				Case SQL_SUCCESS
				'ﾃﾞｰﾀ有り⇒FCｵｰﾅｰ企業
					aplngFcKigyoCd = xFcKigyo
			End Select
	End Select

	afSetFcKigyoCode = True

End Function
%>

<%
Function afGetDat_SyainName()
'************************************************************************
'*  関数名　　: Function afGetDat_SyainName() 
'*  機能概要　: 社員名の取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql	'SQL
Dim xResult	'結果

	afGetDat_SyainName = False

	xSql = "SELECT 氏名 FROM M_社員 "
	xSql = xSql & " WHERE 企業CD = " & aplngSelKigyoCd
	xSql = xSql & "   AND 表示用社員CD = " & aplngSyainCd
	Select Case cfGetSearchData(xSql,xResult,False)
		Case SQL_SUCCESS
			apstrSyainNm = xResult
		Case SQL_DATA_NONE
			Call asMakeHtml_Error(11)
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDat_SyainName(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
	End Select
	
	afGetDat_SyainName = True

End Function
%>
<%
Function afGetItemDisplay()
'************************************************************************
'*  関数名　　: Function afGetItemDisplay()
'*  機能概要　: 項目の表示非表示を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx

	afGetItemDisplay = False
	
	xSql = ""
	xSql = xSql & " SELECT 項目CD "
	xSql = xSql & "      , 表示順 "
	xSql = xSql & "   FROM M_ｼﾌﾄ入力項目設定 "
	xSql = xSql & "  WHERE 企業CD = (SELECT TOP(1)企業CD "
	xSql = xSql & "                    FROM M_ｼﾌﾄ入力項目設定 "
	'※シフト入力項目設定はログイン企業で取得※
	xSql = xSql & "                   WHERE 企業CD IN (0," & aplngLogonKigyoCd & ")"
	xSql = xSql & "                   ORDER BY 企業CD DESC )"
	If (CLng(apintKensakuJouken) = 1 or CLng(apintKensakuJouken) = 2) and CLng(apintHyojiJouken) = 2 Then
	'「従業員」検索の場合、年月日を追加
	    xSql = xSql & " UNION "
	    xSql = xSql & " SELECT TOP(1) 0 AS 項目CD "
	    xSql = xSql & "      , 1 AS 表示順 "
	End If
	If CLng(apintKensakuJouken) = 2 Then
	'「シフトを作成する（複写）」の場合、複写を追加
	    xSql = xSql & " UNION "
	    xSql = xSql & " SELECT TOP(1) -1 AS 項目CD "
	    xSql = xSql & "      , 1 AS 表示順 "
	End If
	xSql = xSql & "  ORDER BY 表示順 "
	xSql = xSql & "         , 項目CD "
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetItemDisplay(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			asMakeHtml_Error(99)
			Exit Function
		Case SQL_DATA_NONE
			asMakeHtml_Error(99)
			Exit Function
		Case SQL_SUCCESS
			Redim apstrItemDisplay(Ubound(xData,2),3)
			aplngItemDisplayCnt = 0
			For xIdx = 0 To Ubound(xData,2)
				'表示順セット
				If (CLng(apintKensakuJouken) = 1 or CLng(apintKensakuJouken) = 2) and CLng(apintHyojiJouken) = 2 Then
					'「従業員」検索の場合
					If CStr(xData(0,xIdx)) = "15" Or CStr(xData(0,xIdx)) = "20" Then
						'従業員CD・氏名は強制的に非表示に
						xData(1,xIdx) = 0
					End If
				End If
				If CLng(apintNyuryoku) = 0 Then
				    '入力方法が「シフトパターン選択」の場合、「入力」は非表示
				    If CStr(xData(0,xIdx)) = "50" Then
				        xData(1,xIdx) = 0
				    End If
				End If
				If CLng(apintNyuryoku) = 1 Then
				    '入力方法が「時間入力」の場合、「選択」は非表示
				    If CStr(xData(0,xIdx)) = "70" Then
				        xData(1,xIdx) = 0
				    End If
				End If
				apstrItemDisplay(xIdx,1) = xData(1,xIdx)
				If CStr(xData(1,xIdx)) <> "0" Then
					aplngItemDisplayCnt = aplngItemDisplayCnt + 1
				End If

				'項目名セット
				Select Case CStr(xData(0,xIdx))
					Case "-1"
						apstrItemDisplay(xIdx,0) = "切替"
						apstrItemDisplay(xIdx,2) = "切替"
						apstrItemDisplay(xIdx,3) = ""
					Case "0"
						apstrItemDisplay(xIdx,0) = "年月日"
						apstrItemDisplay(xIdx,2) = ""
						apstrItemDisplay(xIdx,3) = ""
					Case "10"
						apstrItemDisplay(xIdx,0) = "従区"
						apstrItemDisplay(xIdx,2) = P_CON_IDX_SYAINKBN
						apstrItemDisplay(xIdx,3) = P_CON_DISP_IDX_JYUGYOINKBN
					Case "15"
						apstrItemDisplay(xIdx,0) = "従業員CD"
						apstrItemDisplay(xIdx,2) = P_CON_IDX_HYOJISYAINCD
						apstrItemDisplay(xIdx,3) = P_CON_DISP_IDX_JUGYOINCD
					Case "20"
						apstrItemDisplay(xIdx,0) = "氏名"
						apstrItemDisplay(xIdx,2) = P_CON_IDX_SYAINNM
						apstrItemDisplay(xIdx,3) = ""
					Case "25"
						apstrItemDisplay(xIdx,0) = "年少者"
						apstrItemDisplay(xIdx,2) = P_CON_IDX_BIRTHDAY
						apstrItemDisplay(xIdx,3) = P_CON_DISP_IDX_SEINENGAPPI
					Case "30"
						apstrItemDisplay(xIdx,0) = "管理区分"
						apstrItemDisplay(xIdx,2) = P_CON_IDX_KANRI_1
						apstrItemDisplay(xIdx,3) = P_CON_DISP_IDX_KANRIKBN
					Case "35"
						apstrItemDisplay(xIdx,0) = "ﾗﾝｸ"
						apstrItemDisplay(xIdx,2) = P_CON_IDX_RANK
						apstrItemDisplay(xIdx,3) = P_CON_DISP_IDX_RANK
					Case "40"
						apstrItemDisplay(xIdx,0) = "評価"
						apstrItemDisplay(xIdx,2) = P_CON_IDX_HYOUKA
						apstrItemDisplay(xIdx,3) = P_CON_DISP_IDX_HYOUKA
					Case "45"
						apstrItemDisplay(xIdx,0) = "申請"
						apstrItemDisplay(xIdx,2) = P_CON_IDX_SHINSEI
						apstrItemDisplay(xIdx,3) = P_CON_DISP_IDX_SHINSEI
					Case "50"
						apstrItemDisplay(xIdx,0) = "入力"
						apstrItemDisplay(xIdx,2) = "入力"
						apstrItemDisplay(xIdx,3) = ""
					Case "55"
						apstrItemDisplay(xIdx,0) = "労働"
						apstrItemDisplay(xIdx,2) = P_CON_IDX_ROUDOTIME
						apstrItemDisplay(xIdx,3) = ""
					Case "60"
						apstrItemDisplay(xIdx,0) = "勤務区分"
						apstrItemDisplay(xIdx,2) = P_CON_IDX_KINMUKBN
						apstrItemDisplay(xIdx,3) = P_CON_DISP_IDX_KINMUKBN
					Case "65"
						apstrItemDisplay(xIdx,0) = "ﾊﾟﾀｰﾝ"
						apstrItemDisplay(xIdx,2) = P_CON_IDX_PATTERN
						apstrItemDisplay(xIdx,3) = P_CON_DISP_IDX_PATTERN
					Case "70"
						apstrItemDisplay(xIdx,0) = "選択"
						apstrItemDisplay(xIdx,2) = P_CON_IDX_SENTAKU
						apstrItemDisplay(xIdx,3) = ""
				End Select
			Next
	End Select

	afGetItemDisplay = True

End Function
%>

<%
Sub asSetData(ByVal vFlg, ByRef rShiftData(), ByRef rWorkData())
'************************************************************************
'*  関数名　　: Sub asSetData() 
'*  機能概要　: データの作成(日別)
'*  引数　　　: vFlg：0→通常　1→複写先　2→複写元　3→表示用
'*  　　　    : rShiftData：値設定先配列(apstrShiftData, apstrShiftDataCopyTo, apstrShiftDataCopyFrom)
'*  　　　    : rWorkData：値設定元配列(apstrWorkData, apstrWorkDataCopyTo, apstrWorkDataCopyFrom)
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xShiftIdx
Dim xIdx
Dim xIdx2
Dim xColFrom
Dim xColTo
Dim xValue
Dim xStartValue

    If CLng(apintKensakuJouken) = 3 Then
	    '「警告」検索時
	    If aplngDataTotalCnt = 0 Then
		    xStartValue = 0
		    Redim Preserve rShiftData(P_CON_IDX_LASTCOL,aplngDataCnt*2)
	    Else
		    xStartValue = aplngDataTotalCnt
		    Redim Preserve rShiftData(P_CON_IDX_LASTCOL,Ubound(rShiftData,2) + aplngDataCnt*2)
	    End If
    Else
	    '「年月日」検索時
	    Redim Preserve rShiftData(P_CON_IDX_LASTCOL,aplngDataCnt*2)
	    xStartValue = 0
    End If

    For xIdx = 0 To aplngDataCnt - 1
	    xShiftIdx = xIdx + xStartValue
	    rShiftData(P_CON_IDX_SYAINCD,xShiftIdx*2)   = apstrTblData(P_CON_S_SYAIN_CD,xIdx)	'従業員CD
	    rShiftData(P_CON_IDX_SYAINNM,xShiftIdx*2)   = apstrTblData(P_CON_S_SYAIN_NM,xIdx)	'氏名
	    rShiftData(P_CON_IDX_SYAINKBN,xShiftIdx*2)  = apstrTblData(P_CON_S_SYAIN_KBN,xIdx)	'従業員区分
        rShiftData(P_CON_IDX_HYOJISYAINCD,xShiftIdx*2)   = apstrTblData(P_CON_S_HYOJISYAIN_CD,xIdx)	'表示用従業員CD
        If vFlg = 2 Then
            '複写元の場合
	        rShiftData(P_CON_IDX_KINMUKBN,xShiftIdx*2)  = apstrTblData(P_CON_S_KINMU_KBN_COPY,xIdx)	'勤務区分
	        rShiftData(P_CON_IDX_ROUDOTIME,xShiftIdx*2) = apstrTblData(P_CON_S_ROUDOTIME_COPY,xIdx) '労働時間
	        rShiftData(P_CON_IDX_TENPO,xShiftIdx*2)     = apstrTblData(P_CON_S_TENPO_CD_COPY,xIdx)	'店舗CD(所属)
	        rShiftData(P_CON_IDX_BUSYO,xShiftIdx*2)     = apstrTblData(P_CON_S_BUSYO_CD_COPY,xIdx)	'部署CD(所属)
	        rShiftData(P_CON_IDX_TENPO_COPY_TO,xShiftIdx*2)     = apstrTblData(P_CON_S_TENPO_CD,xIdx)	'複写先店舗CD(所属)
	        rShiftData(P_CON_IDX_BUSYO_COPY_TO,xShiftIdx*2)     = apstrTblData(P_CON_S_BUSYO_CD,xIdx)	'複写先部署CD(所属)
        Else
	        rShiftData(P_CON_IDX_KINMUKBN,xShiftIdx*2)  = apstrTblData(P_CON_S_KINMU_KBN,xIdx)	'勤務区分
	        rShiftData(P_CON_IDX_ROUDOTIME,xShiftIdx*2) = apstrTblData(P_CON_S_ROUDOTIME,xIdx)  '労働時間
	        rShiftData(P_CON_IDX_TENPO,xShiftIdx*2)     = apstrTblData(P_CON_S_TENPO_CD,xIdx)	'店舗CD(所属)
	        rShiftData(P_CON_IDX_BUSYO,xShiftIdx*2)     = apstrTblData(P_CON_S_BUSYO_CD,xIdx)	'部署CD(所属)
        End If
	    If CLng(apintKensakuJouken) = 3 Then
		    '「警告」検索時
		    rShiftData(P_CON_IDX_DATE,xShiftIdx*2)  = apstrTblData(P_CON_S_SYAIN_DATE,xIdx)	'年月日
	    Else
		    '「年月日」検索時
            If vFlg = 1 or vFlg = 3 Then
                '複写先・表示用の場合
			    rShiftData(P_CON_IDX_DATE,xShiftIdx*2)  = apstrDateCopyS					'複写先年月日
			Else
			    rShiftData(P_CON_IDX_DATE,xShiftIdx*2)  = apstrDateFrom						'年月日
			End If
	    End If
	    rShiftData(P_CON_IDX_KINMU_SHIFT_PT,xShiftIdx*2) = apstrTblData(P_CON_S_PATTERN_CD,xIdx)	'ｼﾌﾄﾊﾟﾀｰﾝCD(勤務設定)
        rShiftData(P_CON_IDX_SHINSEI_OUEN_KBN,xShiftIdx*2) = apstrTblData(P_CON_S_SHINSEI_OUEN_KBN,xIdx)	'申請応援区分
	    If CLng(apintKensakuJouken) = 2 Then
            rShiftData(P_CON_IDX_OUEN_NG,xShiftIdx*2) = apstrTblData(P_CON_S_OUEN_NG,xIdx)	'応援不可ﾌﾗｸﾞ
        Else
            rShiftData(P_CON_IDX_OUEN_NG,xShiftIdx*2) = 0	'応援不可ﾌﾗｸﾞ
        End If

	    For xIdx2 = 0 To Ubound(rWorkData,2)
		    If CStr(rWorkData(P_CON_WK_SHAIN_CD,xIdx2)) = CStr(rShiftData(P_CON_IDX_SYAINCD,xShiftIdx*2)) And _
		       CStr(rWorkData(P_CON_WK_TENPO_CD,xIdx2)) = CStr(rShiftData(P_CON_IDX_TENPO,xShiftIdx*2)) And _
		       CStr(rWorkData(P_CON_WK_BUSHO_CD,xIdx2)) = CStr(rShiftData(P_CON_IDX_BUSYO,xShiftIdx*2)) Then
			    '社員CD・店舗CD・部署CDが一致した場合に項目セット
			    rShiftData(P_CON_IDX_TENPO_NM,xShiftIdx*2)   = rWorkData(P_CON_WK_TENPO_NM,xIdx2)	'店舗名称
			    rShiftData(P_CON_IDX_BUSYO_NM,xShiftIdx*2)   = rWorkData(P_CON_WK_BUSHO_NM,xIdx2)	'部署名称
			    rShiftData(P_CON_IDX_BIRTHDAY,xShiftIdx*2)   = rWorkData(P_CON_WK_BIRTH,xIdx2)		'年齢
			    rShiftData(P_CON_IDX_KANRI_1,xShiftIdx*2)    = rWorkData(P_CON_WK_KANRI_1,xIdx2)	'管理区分1
			    rShiftData(P_CON_IDX_KANRI_2,xShiftIdx*2)    = rWorkData(P_CON_WK_KANRI_2,xIdx2)	'管理区分2
			    rShiftData(P_CON_IDX_KANRI_3,xShiftIdx*2)    = rWorkData(P_CON_WK_KANRI_3,xIdx2)	'管理区分3
			    rShiftData(P_CON_IDX_RANK,xShiftIdx*2)       = rWorkData(P_CON_WK_RANK,xIdx2)		'ﾗﾝｸ
			    rShiftData(P_CON_IDX_HYOUKA,xShiftIdx*2)     = rWorkData(P_CON_WK_HYOUKA,xIdx2)		'評価
			    rShiftData(P_CON_IDX_SHINSEI,xShiftIdx*2)    = rWorkData(P_CON_WK_SHINSEI,xIdx2)	'申請
			    rShiftData(P_CON_IDX_SHINSEIFLG,xShiftIdx*2) = rWorkData(P_CON_WK_SHINSEI_FLG,xIdx2)'申請ﾌﾗｸﾞ
			    rShiftData(P_CON_IDX_KINMUNAME,xShiftIdx*2)  = rWorkData(P_CON_WK_KINMUNAME,xIdx2)	'勤務区分名称
			    rShiftData(P_CON_IDX_ADD_FLG,xShiftIdx*2)    = rWorkData(P_CON_WK_ADD_FLG,xIdx2)	'社員追加順
			    If IsNull(rShiftData(P_CON_IDX_KINMUKBN,xShiftIdx*2)) = True Then
				    rShiftData(P_CON_IDX_KINMUKBN,xShiftIdx*2)  = rWorkData(P_CON_WK_KINMUKUBUN,xIdx2)'勤務区分
			    End If
			    rShiftData(P_CON_IDX_OWNER_FLG,xShiftIdx*2)  = rWorkData(P_CON_WK_OWNER_FLG,xIdx2)	'FCｵｰﾅｰﾌﾗｸﾞ
			    rShiftData(P_CON_IDX_PATTERN,xShiftIdx*2)    = rWorkData(P_CON_WK_PATTERN_NM,xIdx2)	'ﾊﾟﾀｰﾝ略称
			    rShiftData(P_CON_IDX_SENTAKU,xShiftIdx*2)    = rWorkData(P_CON_WK_PATTERN_CD,xIdx2)	'ﾊﾟﾀｰﾝCD
			    rShiftData(P_CON_IDX_SHINSEITYPE,xShiftIdx*2) = rWorkData(P_CON_WK_SHINSEI_TYPE,xIdx2)	'申請種別
			    rShiftData(P_CON_IDX_SHINSEIKBN,xShiftIdx*2) = rWorkData(P_CON_WK_SHINSEI_KBN,xIdx2)	'申請区分
			    rShiftData(P_CON_IDX_TAISHOKUFLG,xShiftIdx*2) = rWorkData(P_CON_WK_TAISHOKU_FLG,xIdx2)	'退職者ﾌﾗｸﾞ
			    rShiftData(P_CON_IDX_FUKUSHAFLG,xShiftIdx*2) = rWorkData(P_CON_WK_FUKUSHA_FLG,xIdx2)	'複写ﾌﾗｸﾞ
			    rShiftData(P_CON_IDX_SHINSEI_KINMU,xShiftIdx*2) = rWorkData(P_CON_WK_SHINSEI_KINMU,xIdx2)	'申請_勤務区分

			    Exit For
		    End If
	    Next

        If vFlg <> 2 Then
            '複写元以外の場合
	        If apstrTblData(P_CON_S_STARTTIME,xIdx) <> "" _
		        And CStr(rShiftData(P_CON_IDX_TENPO,xShiftIdx*2)) = CStr(aplngSelTenpoCd) _
		        And (aplngSelBusyoCd = "NOSELECT" _
			        Or (aplngSelBusyoCd <> "NOSELECT" _
				        And CStr(rShiftData(P_CON_IDX_BUSYO,xShiftIdx*2)) = CStr(aplngSelBusyoCd) _
				        ) _
			        ) Then
		        '申請Fがない場合は出勤可能時間を設定
		        xColFrom = cfGetCol(apstrTblData(P_CON_S_STARTTIME,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
		        xColTo   = cfGetCol(apstrTblData(P_CON_S_ENDTIME,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
		        Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,"4",xShiftIdx*2,P_CON_IDX_LEFTTIME)
		        '休憩加味するかどうか
		        If apstrShiftRest = "1" Then
		        '休憩加味する
			        If apstrTblData(P_CON_S_REST_S1,xIdx) <> "" And apstrTblData(P_CON_S_REST_E1,xIdx) <> "" Then
			        'ﾀｲﾑﾃｰﾌﾞﾙに休憩時間の範囲をｸﾘｱする
				        xColFrom = cfGetCol(apstrTblData(P_CON_S_REST_S1,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
				        xColTo   = cfGetCol(apstrTblData(P_CON_S_REST_E1,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
				        Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,"0",xShiftIdx*2,P_CON_IDX_LEFTTIME)
			        End If
			        If apstrTblData(P_CON_S_REST_S2,xIdx) <> "" And apstrTblData(P_CON_S_REST_E2,xIdx) <> "" Then
			        'ﾀｲﾑﾃｰﾌﾞﾙに休憩時間2の範囲をｸﾘｱする
				        xColFrom = cfGetCol(apstrTblData(P_CON_S_REST_S2,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
				        xColTo   = cfGetCol(apstrTblData(P_CON_S_REST_E2,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
				        Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,"0",xShiftIdx*2,P_CON_IDX_LEFTTIME)
			        End If
			        If apstrTblData(P_CON_S_REST_S3,xIdx) <> "" And apstrTblData(P_CON_S_REST_E3,xIdx) <> "" Then
			        'ﾀｲﾑﾃｰﾌﾞﾙに休憩時間3の範囲をｸﾘｱする
				        xColFrom = cfGetCol(apstrTblData(P_CON_S_REST_S3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
				        xColTo   = cfGetCol(apstrTblData(P_CON_S_REST_E3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
				        Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,"0",xShiftIdx*2,P_CON_IDX_LEFTTIME)
			        End If
		        End If
	        End If
        End If
    Next

    'シフトフラグ設定
    Select Case vFlg
    Case 0, 1   'シフト作成or複写先
	    xIdx = 0
	    Do until xIdx > apstrHaichiCnt - 1
		    For xIdx2 = 0 To aplngDataCnt - 1
			    xShiftIdx = xIdx2 + xStartValue
			    '従業員CD比較
			    If CLng(rShiftData(P_CON_IDX_SYAINCD,xShiftIdx*2)) = CLng(apstrHaichiF(P_CON_IDX_SYAINCD,xIdx)) Then
				    xColFrom = cfGetCol(apstrHaichiF(3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'開始列
				    xColTo   = cfGetCol(apstrHaichiF(4,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'終了列
				    '選択部署チェック
				    If aplngSelBusyoCd = "NOSELECT" Then
					    '店舗CD比較
					    If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) Then
						    '部署CD比較
						    If CStr(apstrHaichiF(2,xIdx)) = CStr(rShiftData(P_CON_IDX_BUSYO,xShiftIdx*2)) Then
							    xValue = P_CON_FLG_JIBUSHO	'自部署
						    Else
							    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
						    End If
					    Else
						    xValue = P_CON_FLG_OUEN	'他店舗応援
					    End If
				    Else
					    '店舗CD・部署CD比較
					    If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) And _
					       CStr(apstrHaichiF(2,xIdx)) = CStr(aplngSelBusyoCd) Then
						    xValue = P_CON_FLG_JIBUSHO	'自部署
					    Else
						    If CStr(apstrHaichiF(1,xIdx))=CStr(aplngSelTenpoCd) Then
							    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
						    Else
							    xValue = P_CON_FLG_OUEN		'他店舗応援
						    End If
					    End If
				    End If
				    'ﾀｲﾑﾃｰﾌﾞﾙ設定
				    Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,xValue,xShiftIdx*2+apstrHaichiF(5,xIdx),P_CON_IDX_LEFTTIME)
				    Exit For
			    End If
		    Next
		    xIdx = xIdx + 1
	    Loop
    Case 2      '複写元
	    xIdx = 0
	    Do until xIdx > apstrHaichiCntCopyFrom - 1
		    For xIdx2 = 0 To aplngDataCnt - 1
			    xShiftIdx = xIdx2 + xStartValue
			    '従業員CD比較
			    If CLng(rShiftData(P_CON_IDX_SYAINCD,xShiftIdx*2)) = CLng(apstrHaichiFCopyFrom(P_CON_IDX_SYAINCD,xIdx)) Then
				    xColFrom = cfGetCol(apstrHaichiFCopyFrom(3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'開始列
				    xColTo   = cfGetCol(apstrHaichiFCopyFrom(4,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'終了列
				    '選択部署チェック
				    If aplngSelBusyoCd = "NOSELECT" Then
					    '店舗CD比較
					    If CStr(apstrHaichiFCopyFrom(1,xIdx)) = CStr(aplngSelTenpoCd) Then
						    '部署CD比較
						    If CStr(apstrHaichiFCopyFrom(2,xIdx)) = CStr(rShiftData(P_CON_IDX_BUSYO_COPY_TO,xShiftIdx*2)) Then
							    xValue = P_CON_FLG_JIBUSHO	'自部署
						    Else
							    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
						    End If
					    Else
						    xValue = P_CON_FLG_OUEN	'他店舗応援
					    End If
				    Else
					    '店舗CD・部署CD比較
					    If CStr(apstrHaichiFCopyFrom(1,xIdx)) = CStr(aplngSelTenpoCd) And _
					       CStr(apstrHaichiFCopyFrom(2,xIdx)) = CStr(aplngSelBusyoCd) Then
						    xValue = P_CON_FLG_JIBUSHO	'自部署
					    Else
						    If CStr(apstrHaichiFCopyFrom(1,xIdx))=CStr(aplngSelTenpoCd) Then
							    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
						    Else
							    xValue = P_CON_FLG_OUEN		'他店舗応援
						    End If
					    End If
				    End If
				    'ﾀｲﾑﾃｰﾌﾞﾙ設定
				    Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,xValue,xShiftIdx*2+apstrHaichiFCopyFrom(5,xIdx),P_CON_IDX_LEFTTIME)
				    Exit For
			    End If
		    Next
		    xIdx = xIdx + 1
	    Loop
    Case Else   '表示用
	    If CStr(apintPhase) = "" Then
		    '初期検索時
	        xIdx = 0
	        Do until xIdx > apstrHaichiCnt - 1
	    	    If CLng(apstrHaichiF(5,xIdx)) = 0 Then
	    		    '申請情報のみ取得
			        For xIdx2 = 0 To aplngDataCnt - 1
				        xShiftIdx = xIdx2 + xStartValue
				        '従業員CD比較
				        If CLng(rShiftData(P_CON_IDX_SYAINCD,xShiftIdx*2)) = CLng(apstrHaichiF(P_CON_IDX_SYAINCD,xIdx)) Then
					        xColFrom = cfGetCol(apstrHaichiF(3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'開始列
					        xColTo   = cfGetCol(apstrHaichiF(4,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'終了列
					        '選択部署チェック
					        If aplngSelBusyoCd = "NOSELECT" Then
						        '店舗CD比較
						        If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) Then
							        '部署CD比較
							        If CStr(apstrHaichiF(2,xIdx)) = CStr(rShiftData(P_CON_IDX_BUSYO,xShiftIdx*2)) Then
								        xValue = P_CON_FLG_JIBUSHO	'自部署
							        Else
								        xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
							        End If
						        Else
							        xValue = P_CON_FLG_OUEN	'他店舗応援
						        End If
					        Else
						        '店舗CD・部署CD比較
						        If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) And _
						           CStr(apstrHaichiF(2,xIdx)) = CStr(aplngSelBusyoCd) Then
							        xValue = P_CON_FLG_JIBUSHO	'自部署
						        Else
							        If CStr(apstrHaichiF(1,xIdx))=CStr(aplngSelTenpoCd) Then
								        xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
							        Else
								        xValue = P_CON_FLG_OUEN		'他店舗応援
							        End If
						        End If
					        End If
					        'ﾀｲﾑﾃｰﾌﾞﾙ設定
					        Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,xValue,xShiftIdx*2+apstrHaichiF(5,xIdx),P_CON_IDX_LEFTTIME)
					        Exit For
				        End If
			        Next
			    End If
		        xIdx = xIdx + 1
	        Loop

	        For xIdx2 = 0 To aplngDataCnt - 1
	            xIdx = 0
	            xShiftIdx = xIdx2 + xStartValue
	            If Left(rShiftData(P_CON_IDX_KINMUKBN,xShiftIdx*2), 1) = "I" or ISNULL(rShiftData(P_CON_IDX_KINMUKBN,xShiftIdx*2)) Then
	                '設定データがる場合のみ
	                If CLng(rShiftData(P_CON_IDX_FUKUSHAFLG,xShiftIdx*2)) = 0 Then
	                    '複写元データ
	                    Do until xIdx > apstrHaichiCntCopyFrom - 1
		                    '従業員CD比較
		                    If CLng(rShiftData(P_CON_IDX_SYAINCD,xShiftIdx*2)) = CLng(apstrHaichiFCopyFrom(P_CON_IDX_SYAINCD,xIdx)) Then
			                    xColFrom = cfGetCol(apstrHaichiFCopyFrom(3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'開始列
			                    xColTo   = cfGetCol(apstrHaichiFCopyFrom(4,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'終了列
			                    '選択部署チェック
			                    If aplngSelBusyoCd = "NOSELECT" Then
				                    '店舗CD比較
				                    If CStr(apstrHaichiFCopyFrom(1,xIdx)) = CStr(aplngSelTenpoCd) Then
					                    '部署CD比較
					                    If CStr(apstrHaichiFCopyFrom(2,xIdx)) = CStr(rShiftData(P_CON_IDX_BUSYO,xShiftIdx*2)) Then
						                    xValue = P_CON_FLG_JIBUSHO	'自部署
					                    Else
						                    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
					                    End If
				                    Else
					                    xValue = P_CON_FLG_OUEN	'他店舗応援
				                    End If
			                    Else
				                    '店舗CD・部署CD比較
				                    If CStr(apstrHaichiFCopyFrom(1,xIdx)) = CStr(aplngSelTenpoCd) And _
				                       CStr(apstrHaichiFCopyFrom(2,xIdx)) = CStr(aplngSelBusyoCd) Then
					                    xValue = P_CON_FLG_JIBUSHO	'自部署
				                    Else
					                    If CStr(apstrHaichiFCopyFrom(1,xIdx))=CStr(aplngSelTenpoCd) Then
						                    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
					                    Else
						                    xValue = P_CON_FLG_OUEN		'他店舗応援
					                    End If
				                    End If
			                    End If
			                    'ﾀｲﾑﾃｰﾌﾞﾙ設定
			                    Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,xValue,xShiftIdx*2+apstrHaichiFCopyFrom(5,xIdx),P_CON_IDX_LEFTTIME)
		                    End If
	                    xIdx = xIdx + 1
	                    Loop
	                Else
	                    If CLng(rShiftData(P_CON_IDX_SHINSEI_KINMU,xShiftIdx*2)) = -1 Then
	                        '複写先or通常データ
	                        Do until xIdx > apstrHaichiCnt - 1
	                	        If CLng(apstrHaichiF(5,xIdx)) = 1 Then
	                		        'ｼﾌﾄ情報のみ取得
			                        '従業員CD比較
			                        If CLng(rShiftData(P_CON_IDX_SYAINCD,xShiftIdx*2)) = CLng(apstrHaichiF(P_CON_IDX_SYAINCD,xIdx)) Then
				                        xColFrom = cfGetCol(apstrHaichiF(3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'開始列
				                        xColTo   = cfGetCol(apstrHaichiF(4,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'終了列
				                        '選択部署チェック
				                        If aplngSelBusyoCd = "NOSELECT" Then
					                        '店舗CD比較
					                        If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) Then
						                        '部署CD比較
						                        If CStr(apstrHaichiF(2,xIdx)) = CStr(rShiftData(P_CON_IDX_BUSYO,xShiftIdx*2)) Then
							                        xValue = P_CON_FLG_JIBUSHO	'自部署
						                        Else
							                        xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
						                        End If
					                        Else
						                        xValue = P_CON_FLG_OUEN	'他店舗応援
					                        End If
				                        Else
					                        '店舗CD・部署CD比較
					                        If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) And _
					                           CStr(apstrHaichiF(2,xIdx)) = CStr(aplngSelBusyoCd) Then
						                        xValue = P_CON_FLG_JIBUSHO	'自部署
					                        Else
						                        If CStr(apstrHaichiF(1,xIdx))=CStr(aplngSelTenpoCd) Then
							                        xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
						                        Else
							                        xValue = P_CON_FLG_OUEN		'他店舗応援
						                        End If
					                        End If
				                        End If
				                        'ﾀｲﾑﾃｰﾌﾞﾙ設定
				                        Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,xValue,xShiftIdx*2+apstrHaichiF(5,xIdx),P_CON_IDX_LEFTTIME)
			                        End If
			                    End If
		                        xIdx = xIdx + 1
	                        Loop
	                    Else
	                        '申請データ
	                        Do until xIdx > apstrHaichiCnt - 1
	                	        If CLng(apstrHaichiF(5,xIdx)) = 0 Then
	                		        '申請情報のみ取得
			                        '従業員CD比較
			                        If CLng(rShiftData(P_CON_IDX_SYAINCD,xShiftIdx*2)) = CLng(apstrHaichiF(P_CON_IDX_SYAINCD,xIdx)) Then
				                        xColFrom = cfGetCol(apstrHaichiF(3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'開始列
				                        xColTo   = cfGetCol(apstrHaichiF(4,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'終了列
				                        '選択部署チェック
				                        If aplngSelBusyoCd = "NOSELECT" Then
					                        '店舗CD比較
					                        If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) Then
						                        '部署CD比較
						                        If CStr(apstrHaichiF(2,xIdx)) = CStr(rShiftData(P_CON_IDX_BUSYO,xShiftIdx*2)) Then
							                        xValue = P_CON_FLG_JIBUSHO	'自部署
						                        Else
							                        xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
						                        End If
					                        Else
						                        xValue = P_CON_FLG_OUEN	'他店舗応援
					                        End If
				                        Else
					                        '店舗CD・部署CD比較
					                        If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) And _
					                           CStr(apstrHaichiF(2,xIdx)) = CStr(aplngSelBusyoCd) Then
						                        xValue = P_CON_FLG_JIBUSHO	'自部署
					                        Else
						                        If CStr(apstrHaichiF(1,xIdx))=CStr(aplngSelTenpoCd) Then
							                        xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
						                        Else
							                        xValue = P_CON_FLG_OUEN		'他店舗応援
						                        End If
					                        End If
				                        End If
				                        'ﾀｲﾑﾃｰﾌﾞﾙ設定
				                        Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,xValue,xShiftIdx*2+1,P_CON_IDX_LEFTTIME)
			                        End If
			                    End If
		                        xIdx = xIdx + 1
	                        Loop
	                    End If
	                End If
	            End If
	        Next
	    Else
	        '再計算時
	        xIdx = 0
	        Do until xIdx > apstrHaichiCnt - 1
		        For xIdx2 = 0 To aplngDataCnt - 1
			        xShiftIdx = xIdx2 + xStartValue
			        '従業員CD比較
			        If CLng(rShiftData(P_CON_IDX_SYAINCD,xShiftIdx*2)) = CLng(apstrHaichiF(P_CON_IDX_SYAINCD,xIdx)) Then
				        xColFrom = cfGetCol(apstrHaichiF(3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'開始列
				        xColTo   = cfGetCol(apstrHaichiF(4,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'終了列
				        '選択部署チェック
				        If aplngSelBusyoCd = "NOSELECT" Then
					        '店舗CD比較
					        If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) Then
						        '部署CD比較
						        If CStr(apstrHaichiF(2,xIdx)) = CStr(rShiftData(P_CON_IDX_BUSYO,xShiftIdx*2)) Then
							        xValue = P_CON_FLG_JIBUSHO	'自部署
						        Else
							        xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
						        End If
					        Else
						        xValue = P_CON_FLG_OUEN	'他店舗応援
					        End If
				        Else
					        '店舗CD・部署CD比較
					        If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) And _
					           CStr(apstrHaichiF(2,xIdx)) = CStr(aplngSelBusyoCd) Then
						        xValue = P_CON_FLG_JIBUSHO	'自部署
					        Else
						        If CStr(apstrHaichiF(1,xIdx))=CStr(aplngSelTenpoCd) Then
							        xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
						        Else
							        xValue = P_CON_FLG_OUEN		'他店舗応援
						        End If
					        End If
				        End If
				        'ﾀｲﾑﾃｰﾌﾞﾙ設定
				        Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,xValue,xShiftIdx*2+apstrHaichiF(5,xIdx),P_CON_IDX_LEFTTIME)
				        Exit For
			        End If
		        Next
		        xIdx = xIdx + 1
	        Loop
	    End If
    End Select
End Sub
%>

<%
Function afSetData_Jugyoin(vFlg)
'************************************************************************
'*  関数名　　: Function afSetData_Jugyoin() 
'*  機能概要　: データの作成(従業員別)
'*  引数　　　: vFlg:0→通常、複写元、複写先データ　1→複写時の表示用データ
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xIdx
Dim xRow
Dim xColFrom        '設定開始インデックス
Dim xColTo          '設定終了インデックス
Dim xValue          'インデックス設定値
Dim xTempDay        '対象開始年月日
Dim xTempEndDay     '対象終了年月日
Dim xTempDayCopy    '対象複写元開始年月日
Dim xSql
Dim xTemp
Dim xShainCode
Dim xTable
Dim xFcTenpoSql
Dim xSearchShainCD  '検索条件の社員CDor警告条件に該当する社員CD
Dim xShoriFlg       '警告条件に該当する社員がいるかどうか
Dim xWhere
Dim xWhereShift
	
	afSetData_Jugyoin = False	'初期化

    If CLng(apintKensakuJouken) = 1 Then    'シフト作成
	    xTempDay = apstrDateFrom
	    xTempEndDay = apstrDateTo
	    xTempDayCopy = ""
	Else    '複写時
	    xTempDay = apstrDateCopyS
	    xTempEndDay = apstrDateCopyE
	    xTempDayCopy = apstrDateFrom
	End If
	xRow     = 0
	'社員CDの設定
	xShainCode = aplngNaibuSyainCd

	Do 
	    xWhere = ""
	    xWhereShift = ""

        If CLng(apintKeikokusha) = 1 and CLng(apintKensakuJouken) = 1 then
            '警告者のみ表示かつｼﾌﾄ作成
            xShoriFlg = true
	        '警告条件に当てはまる社員CDを取得
	        If Not afGetDataShain_Alert(xTempDay, xShainCode, xSearchShainCD) Then Exit Function
            
            '警告条件に該当する社員がいない場合は処理中断
            If xSearchShainCD = "" Then 
                xShoriFlg = false
		    End If
	    Else
	        '上記以外
	        xSearchShainCD = xShainCode
            xShoriFlg = true
        End If

        If xShoriFlg = true then
		    '◆◆曜日・祝日を取得◆◆
		    xSql = "SELECT 年月日 FROM M_祝祭日 "
		    xSql = xSql & " WHERE 年月日 = '" & xTempDay & "'"
		    Select Case cfGetSearchData(xSql,xTemp,False)
			    Case SQL_SUCCESS
				    xTemp = 7
			    Case SQL_DATA_NONE
				    xTemp = Weekday(xTempDay) - 1
			    Case SQL_NG
				    Call csOutputLogTxt(err.number, "afSetData_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				    Call asMakeHtml_Error(99)
				    Exit Function
		    End Select

		    '◆◆対象社員取得◆◆

		    'テーブル設定
		    xTable = ""
		    If CStr(apintPhase) = "" Then
			    '初期検索時はE_人員配置Fから取得
		        If vFlg = 0 Then
    		        xTable = "E_人員配置F"

	                If CLng(apintKensakuJouken) = 2 Then
	                    '初期表示時かつ複写時
                        xWhere = "WHERE NOT( "
	                    xWhere = xWhere & "ISNULL("
                        xWhere = xWhere & "  CASE WHEN VM_勤怠基本勤務区分設定.種別 = 0 "
                        xWhere = xWhere & "       THEN 'I' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分) "
                        xWhere = xWhere & "       ELSE 'O' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分) END , '" & CON_KOUKYU & "') = '" & CON_KOUKYU & "' "
	                    xWhere = xWhere & "  AND ISNULL("
                        xWhere = xWhere & "  CASE WHEN VM_勤怠基本勤務区分設定_複写.種別 = 0 "
                        xWhere = xWhere & "       THEN 'I' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分_複写) "
                        xWhere = xWhere & "       ELSE 'O' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分_複写) END , '" & CON_KOUKYU & "') = '" & CON_KOUKYU & "' "
                        If CLng(apintCopyToDisplay) = 2 or CLng(apintCopyToDisplay) = 3 Then
                            '複写先申請情報（休暇のみ）を優先 or 複写先申請情報を優先
                            xWhere = xWhere & " AND TBL_ｼﾌﾄ.自申請勤務区分 IS NULL "
                            xWhere = xWhere & " AND TBL_ｼﾌﾄ.他申請勤務区分 IS NULL "
                        End If
                        xWhere = xWhere & ") "
	                End If
    	        Else
    	            '複写時で表示用データの場合はWE_ｼﾌﾄ入力から取得
		            xTable = "(SELECT DISTINCT 企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,出勤時間,退勤時間,労働時間,人件費 "
		            xTable = xTable & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		            xTable = xTable & " WHERE 作成日時 = '" & apstrCreateDate & "'"
		            xTable = xTable & "   AND SESSIONID = '" & apstrSessionId & "'"
                    xTable = xTable & "   AND サーバー名 = '" & cfGetServerName() & "'"
		            xTable = xTable & "   AND 年月日 = '" & xTempDay & "'"
		            xTable = xTable & "   AND 勤務区分 IS NOT NULL "
		            xTable = xTable & ") WE_ｼﾌﾄﾃﾞｰﾀ更新F"

	                If CLng(apintKensakuJouken) = 2 Then
	                    '初期表示時かつ複写時
                        xWhereShift = "AND EXISTS( "
	                    xWhereShift = xWhereShift & "SELECT * "
                        xWhereShift = xWhereShift & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
		                xWhereShift = xWhereShift & " WHERE 作成日時 = '" & apstrCreateDate & "'"
		                xWhereShift = xWhereShift & "   AND SESSIONID = '" & apstrSessionId & "'"
                        xWhereShift = xWhereShift & "   AND サーバー名 = '" & cfGetServerName() & "'"
		                xWhereShift = xWhereShift & "   AND 年月日 = '" & xTempDay & "'"
		                xWhereShift = xWhereShift & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = M_社員.企業CD "
		                xWhereShift = xWhereShift & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = M_社員.社員CD) "
	                End If
    	        End If

		    Else
			    '再計算の場合はWE_ｼﾌﾄ入力から取得
			    xTable = "(SELECT 企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,出勤時間,退勤時間,労働時間,人件費 "
			    xTable = xTable & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
			    xTable = xTable & " WHERE 作成日時 = '" & apstrCreateDate & "'"
			    xTable = xTable & "   AND SESSIONID = '" & apstrSessionId & "'"
        	    xTable = xTable & "   AND サーバー名 = '" & cfGetServerName() & "'"
			    xTable = xTable & "   AND 年月日 = '" & xTempDay & "'"
			    xTable = xTable & "   AND 勤務区分 IS NOT NULL "
			    xTable = xTable & " UNION SELECT 企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,出勤時間,退勤時間,労働時間,人件費 "
			    xTable = xTable & "  FROM E_人員配置F "
			    xTable = xTable & " WHERE 企業CD = " & aplngSelKigyoCd
			    xTable = xTable & "   AND 年月日 = '" & xTempDay & "'"
			    xTable = xTable & "   AND 社員CD NOT IN ("
			    xTable = xTable & "              SELECT 社員CD "
			    xTable = xTable & "                FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
			    xTable = xTable & "               WHERE 作成日時 = '" & apstrCreateDate & "'"
			    xTable = xTable & "                 AND SESSIONID = '" & apstrSessionId & "'"
        	    xTable = xTable & "                 AND サーバー名 = '" & cfGetServerName() & "'"
			    xTable = xTable & "                 AND 年月日 = '" & xTempDay & "')"
			    xTable = xTable & ") E_人員配置F "

                If CLng(apintKensakuJouken) = 2 Then
                    '複写時
                    xWhereShift = "AND EXISTS( "
                    xWhereShift = xWhereShift & "SELECT * "
                    xWhereShift = xWhereShift & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	                xWhereShift = xWhereShift & " WHERE 作成日時 = '" & apstrCreateDate & "'"
	                xWhereShift = xWhereShift & "   AND SESSIONID = '" & apstrSessionId & "'"
                    xWhereShift = xWhereShift & "   AND サーバー名 = '" & cfGetServerName() & "'"
	                xWhereShift = xWhereShift & "   AND 年月日 = '" & xTempDay & "'"
	                xWhereShift = xWhereShift & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = M_社員.企業CD "
	                xWhereShift = xWhereShift & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = M_社員.社員CD) "
                End If
		    End If

		    'FC店舗一覧SQLｻﾌﾞｸｴﾘ
		    xFcTenpoSql = ""
		    If CStr(apintFcMode) = "1" Then
			    'FCｼﾞｰ ﾛｸﾞｲﾝ時
			    '**ｻﾌﾞｸｴﾘの作成**
			    xFcTenpoSql = xFcTenpoSql & " SELECT 店舗CD "
			    xFcTenpoSql = xFcTenpoSql & "   FROM M_店舗 "
			    xFcTenpoSql = xFcTenpoSql & "  WHERE M_店舗.FCｵｰﾅｰ企業CD = " & Session("wk_ComCD")
		    End If
    		
		    xSql = " SELECT  TBL_ｼﾌﾄ.社員CD "
		    xSql = xSql & ", TBL_ｼﾌﾄ.氏名 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.区分 "
		    xSql = xSql & ", CASE WHEN VM_勤怠基本勤務区分設定.種別 = 0 "
		    xSql = xSql & "       THEN 'I' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分) "
		    xSql = xSql & "       ELSE 'O' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分) END AS 勤務区分 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.労時間 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.出勤 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.退勤 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.店舗 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.部署 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.休憩開始 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.休憩終了 "
		    xSql = xSql & ", 0 AS 自配置勤務区分 "      '年月日検索と項目数をあわせるためダミー
		    xSql = xSql & ", 0 AS 自申請勤務区分 "      '年月日検索と項目数をあわせるためダミー
		    xSql = xSql & ", 0 AS 社員M新店舗開始日 "   '年月日検索と項目数をあわせるためダミー
		    xSql = xSql & ", 0 AS 社員M新店舗CD "       '年月日検索と項目数をあわせるためダミー
		    xSql = xSql & ", 0 AS 社員M店舗CD "         '年月日検索と項目数をあわせるためダミー
		    xSql = xSql & ", 0 AS 社員M社員区分 "       '年月日検索と項目数をあわせるためダミー
		    xSql = xSql & ", 0 AS 社員M新部署CD "       '年月日検索と項目数をあわせるためダミー
		    xSql = xSql & ", 0 AS 社員M部署CD "         '年月日検索と項目数をあわせるためダミー
		    xSql = xSql & ", 0 AS 社員追加順 "          '年月日検索と項目数をあわせるためダミー
		    xSql = xSql & ", 0 AS 年月日 "              '年月日検索と項目数をあわせるためダミー
		    xSql = xSql & ", TBL_ｼﾌﾄ.休憩開始_2 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.休憩終了_2 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.休憩開始_3 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.休憩終了_3 "
	        xSql = xSql & ", TBL_ｼﾌﾄ.出勤ｼﾌﾄﾊﾟﾀｰﾝCD "
    	    xSql = xSql & ", TBL_ｼﾌﾄ.申請応援区分 "
            xSql = xSql & ", TBL_ｼﾌﾄ.表示用社員CD "
	        If CLng(apintKensakuJouken) = 2 Then
	            xSql = xSql & ", TBL_ｼﾌﾄ.労時間_複写 "
	            xSql = xSql & ", CASE WHEN VM_勤怠基本勤務区分設定_複写.種別 = 0 "
	            xSql = xSql & "       THEN 'I' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分_複写) "
	            xSql = xSql & "       ELSE 'O' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分_複写) END AS 勤務区分_複写 "
		        xSql = xSql & ", TBL_ｼﾌﾄ.複写元店舗 "
		        xSql = xSql & ", TBL_ｼﾌﾄ.複写元部署 "
        	    xSql = xSql & ", TBL_ｼﾌﾄ.応援不可ﾌﾗｸﾞ "
            End If
		    xSql = xSql & " FROM ("
		    xSql = xSql & "SELECT M_社員.社員CD"
		    xSql = xSql & ",氏名"
		    xSql = xSql & ",CASE WHEN 社員区分=0 THEN '社' ELSE CASE WHEN 社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END AS 区分"
		    xSql = xSql & ",CASE WHEN W_自配置.勤務区分 IS NULL THEN CASE WHEN W_他配置.勤務区分 IS NULL THEN NULL ELSE W_他配置.勤務区分 END ELSE W_自配置.勤務区分 END AS 勤務区分"
		    xSql = xSql & ",CASE WHEN 自労働=0 THEN NULL ELSE 自労働 END AS 労時間"
		    xSql = xSql & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間開始" & xTemp & " ELSE '' END AS 出勤"
		    xSql = xSql & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間終了" & xTemp & " ELSE '' END AS 退勤"
		    xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & xTempDay & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 店舗"
		    xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & xTempDay & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 部署"
		    xSql = xSql & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩開始時間" & xTemp & " ELSE '' END AS 休憩開始"
		    xSql = xSql & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩終了時間" & xTemp & " ELSE '' END AS 休憩終了"
		    xSql = xSql & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩開始時間" & xTemp & "_2 ELSE '' END AS 休憩開始_2"
		    xSql = xSql & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩終了時間" & xTemp & "_2 ELSE '' END AS 休憩終了_2"
		    xSql = xSql & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩開始時間" & xTemp & "_3 ELSE '' END AS 休憩開始_3"
		    xSql = xSql & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩終了時間" & xTemp & "_3 ELSE '' END AS 休憩終了_3"
	        xSql = xSql & ",CASE WHEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD IS NULL "
	        xSql = xSql & "     THEN 0 "
	        xSql = xSql & "     ELSE "
	        xSql = xSql & "         CASE WHEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " > 0 "
	        xSql = xSql & "             THEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " "
	        xSql = xSql & "             ELSE 0 "
	        xSql = xSql & "             END"
	        xSql = xSql & "     END AS 出勤ｼﾌﾄﾊﾟﾀｰﾝCD"
	        xSql = xSql & ",W_自申請.勤務区分 AS 自申請勤務区分 "
	        xSql = xSql & ",W_他申請.勤務区分 AS 他申請勤務区分 "
        	xSql = xSql & ",CASE WHEN W_自申請.勤務区分 IS NULL THEN CASE WHEN W_他申請.勤務区分 IS NULL THEN 0 ELSE 1 END ELSE 0 END AS 申請応援区分 "
            xSql = xSql & ", 表示用社員CD "
	        If CLng(apintKensakuJouken) = 2 Then
	            xSql = xSql & ",CASE WHEN 自労働_複写=0 THEN NULL ELSE 自労働_複写 END AS 労時間_複写 "
    	        xSql = xSql & ",W_自配置_複写.勤務区分 AS 勤務区分_複写 "
		        xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & xTempDayCopy & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 複写元店舗 "
		        xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & xTempDayCopy & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 複写元部署 "
                xSql = xSql & ",CASE WHEN '" & xTempDayCopy & "' < M_社員.新店舗開始日 AND M_社員.新店舗開始日 <= '" & xTempDay & "' THEN 1 ELSE 0 END 応援不可ﾌﾗｸﾞ"
            End If
            
		    'FROM
		    
            xSql = xSql & " FROM M_社員"

		    'JOIN(自配置)
		    xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 自労働,勤務区分"
		    xSql = xSql & "              FROM " & xTable
		    xSql = xSql & "             WHERE 年月日 = '" & xTempDay & "'"
		    xSql = xSql & "               AND 店舗CD = " & aplngSelTenpoCd
		    If aplngSelBusyoCd <> "NOSELECT" Then
			    xSql = xSql & "           AND 部署CD = " & aplngSelBusyoCd
		    End If
		    xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
		    xSql = xSql & "           ) W_自配置 "
		    xSql = xSql & "   ON M_社員.企業CD = W_自配置.企業CD"
		    xSql = xSql & "  AND M_社員.社員CD = W_自配置.社員CD"
		    'JOIN(他配置)
		    xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 他労働,勤務区分"
		    xSql = xSql & "              FROM " & xTable
		    xSql = xSql & "             WHERE 年月日 = '" & xTempDay & "'"
		    xSql = xSql & "               AND (店舗CD <> " & aplngSelTenpoCd
		    If aplngSelBusyoCd <> "NOSELECT" Then
			    xSql = xSql & "             OR 部署CD <> " & aplngSelBusyoCd
		    End If
		    xSql = xSql & "                   ) GROUP BY 企業CD,社員CD,勤務区分"
		    xSql = xSql & "           ) W_他配置 "
		    xSql = xSql & "   ON M_社員.企業CD = W_他配置.企業CD"
		    xSql = xSql & "  AND M_社員.社員CD = W_他配置.社員CD"
        	
    	    If CLng(apintKensakuJouken) = 2 Then
		        'JOIN(自配置_複写)
		        xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 自労働_複写,勤務区分"
		        xSql = xSql & "              FROM " & xTable
		        xSql = xSql & "             WHERE 年月日 = '" & xTempDayCopy & "'"
		        xSql = xSql & "               AND 店舗CD = " & aplngSelTenpoCd
		        If aplngSelBusyoCd <> "NOSELECT" Then
			        xSql = xSql & "           AND 部署CD = " & aplngSelBusyoCd
		        End If
		        xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
		        xSql = xSql & "           ) W_自配置_複写 "
		        xSql = xSql & "   ON M_社員.企業CD = W_自配置_複写.企業CD"
		        xSql = xSql & "  AND M_社員.社員CD = W_自配置_複写.社員CD"
	        End If
    		
		    'JOIN(自申請)
		    xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,勤務区分"
		    xSql = xSql & "              FROM E_ｼﾌﾄ申請F "
            xSql = xSql & "             WHERE 年月日 = '" & xTempDay & "'"
		    xSql = xSql & "               AND 店舗CD = " & aplngSelTenpoCd
		    If aplngSelBusyoCd <> "NOSELECT" Then
			    xSql = xSql & "           AND 部署CD = " & aplngSelBusyoCd
		    End If
		    xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
		    xSql = xSql & "           ) W_自申請 "
		    xSql = xSql & "   ON M_社員.企業CD = W_自申請.企業CD"
		    xSql = xSql & "  AND M_社員.社員CD = W_自申請.社員CD"
		    'JOIN(他申請)
		    xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,勤務区分"
		    xSql = xSql & "              FROM E_ｼﾌﾄ申請F "
            xSql = xSql & "             WHERE 年月日 = '" & xTempDay & "'"
		    xSql = xSql & "               AND (店舗CD <> " & aplngSelTenpoCd
		    If aplngSelBusyoCd <> "NOSELECT" Then
			    xSql = xSql & "             OR 部署CD <> " & aplngSelBusyoCd
		    End If
		    xSql = xSql & "                   )"
		    xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
		    xSql = xSql & "           ) W_他申請 "
		    xSql = xSql & "   ON M_社員.企業CD = W_他申請.企業CD"
		    xSql = xSql & "  AND M_社員.社員CD = W_他申請.社員CD "
		    'JOIN(応援先店舗)
		    xSql = xSql & " LEFT JOIN VM_従業員別応援先店舗 "
		    xSql = xSql & "   ON M_社員.企業CD = VM_従業員別応援先店舗.企業CD "
		    xSql = xSql & "  AND M_社員.社員CD = VM_従業員別応援先店舗.社員CD "
	        xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ "
	        xSql = xSql & "    ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_社員.企業CD "
	        xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " "
	        xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 0 "
		    'WHERE
		    xSql = xSql & "WHERE M_社員.企業CD = " & aplngSelKigyoCd
	        xSql = xSql & "  AND 入社年月日 <= '" & xTempDay & "'"
	        xSql = xSql & "  AND 退社年月日 >= '" & xTempDay & "'"
		    xSql = xSql & "  AND ((CASE WHEN M_社員.新店舗開始日 <= '" & xTempDay & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd
		    If aplngSelBusyoCd <> "NOSELECT" Then
			    xSql = xSql & "    AND CASE WHEN M_社員.新店舗開始日 <= '" & xTempDay & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aplngSelBusyoCd
		    End If
		    xSql = xSql & "       )"
		    xSql = xSql & "     OR (M_社員.応援区分 = 1"
		    xSql = xSql & "         AND "
		    xSql = xSql & "         VM_従業員別応援先店舗.応援先店舗CD = " & aplngSelTenpoCd
		    xSql = xSql & "        )"
		    xSql = xSql & "      )"
		    xSql = xSql & "  AND M_社員.社員CD = " & xSearchShainCD
	        '社員区分
		    Select Case CLng(aplngSyainKbn)
		    Case 0
	    	    '社員
		        xSql = xSql & "AND M_社員.社員区分 = 0 "
		    Case 1
        	    'PA
	    	    xSql = xSql & "AND M_社員.社員区分 IN (1, 2) "
		    End Select
    		
		    If IsArray(apstrKanriKubun) = True Then
			    For xIdx = 0 To Ubound(apstrKanriKubun)
				    xSql = xSql & "  AND (管理区分  = " & Trim(apstrKanriKubun(xIdx))
				    xSql = xSql & "    OR 管理区分2 = " & Trim(apstrKanriKubun(xIdx))
				    xSql = xSql & "    OR 管理区分3 = " & Trim(apstrKanriKubun(xIdx)) & ")"
			    Next
		    End If
		    If CStr(apstrBirthDay) <> "3" Then
			    '18歳未満・18歳以上の場合
			    xSql = xSql & "  AND CASE WHEN M_社員.生年月日 = '9999/99/99' THEN 0"
			    xSql = xSql & "           ELSE CASE WHEN CONVERT(VARCHAR,DATEADD(year,18,M_社員.生年月日),111) <= '" & xTempDay & "' THEN 2"
			    xSql = xSql & "                     ELSE 1 "
			    xSql = xSql & "                END"
			    xSql = xSql & "      END = " & CLng(apstrBirthDay)
		    End If
		    'FCｼﾞｰ ﾛｸﾞｲﾝ時
		    If CStr(xFcTenpoSql) <> "" Then
			    '紐づく店舗のみ画面表示できる
			    xSql = xSql & "  AND CASE WHEN M_社員.新店舗開始日 <= '" & xTempDay & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END IN (" & xFcTenpoSql & ")"
		    End If
		    If CStr(apintPhase) <> "" and CLng(apintKensakuJouken) = 2 and vFlg = 0 Then
		        '初期表示以外 and 複写時 and 複写元・先データ時のみ
    		    xSql = xSql & "  AND W_自配置.企業CD IS NOT NULL "
		    End If

        	xSql = xSql & xWhereShift
		    
		    xSql = xSql & " ) TBL_ｼﾌﾄ "
		    xSql = xSql & " LEFT JOIN VM_勤怠基本勤務区分設定 "
		    xSql = xSql & "   ON VM_勤怠基本勤務区分設定.企業CD = " & aplngSelKigyoCd
		    xSql = xSql & "  AND TBL_ｼﾌﾄ.店舗 = VM_勤怠基本勤務区分設定.店舗CD "
		    xSql = xSql & "  AND TBL_ｼﾌﾄ.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
            If CLng(apintKensakuJouken) = 2 Then
	            xSql = xSql & " LEFT JOIN VM_勤怠基本勤務区分設定 AS VM_勤怠基本勤務区分設定_複写 "
	            xSql = xSql & "   ON VM_勤怠基本勤務区分設定_複写.企業CD = " & aplngSelKigyoCd
	            xSql = xSql & "  AND TBL_ｼﾌﾄ.店舗 = VM_勤怠基本勤務区分設定_複写.店舗CD "
	            xSql = xSql & "  AND TBL_ｼﾌﾄ.勤務区分_複写 = VM_勤怠基本勤務区分設定_複写.区分 "
            End If
            xSql = xSql & xWhere
            
            If CLng(apintKensakuJouken) = 2 and vFlg = 0 Then
                '複写時かつ複写元・先データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写から取得
                xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
            End If

		    '検索データの取得
		    Select Case cfMkArraySearchData(xSql,aplngDataCnt,apstrTblData,False)
		    Case SQL_DATA_NONE,SQL_DATA_DEL
		    'データ無し処理
		    Case SQL_NG
		    'エラー時
			    Call csOutputLogTxt(err.number, "afSetData_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			    Call asMakeHtml_Error(99)
			    Exit Function
		    Case SQL_SUCCESS

                If vFlg = 0 Then
			        '◆◆ﾜｰｸ登録処理◆◆
			        If Not afInsertWorkTable(xSearchShainCD, xTempDay, xTemp, xTempDayCopy) Then Exit Function

			        '◆◆表示順設定◆◆
			        If Not afUpdateWorkDisplayOrder(xSearchShainCD, xTempDay) Then Exit Function

	                '◆◆複写元データ登録処理◆◆
	                If CLng(apintKensakuJouken) = 2 Then
		                '◆◆曜日・祝日を取得◆◆
		                xSql = "SELECT 年月日 FROM M_祝祭日 "
		                xSql = xSql & " WHERE 年月日 = '" & xTempDayCopy & "'"
		                Select Case cfGetSearchData(xSql,xTemp,False)
			                Case SQL_SUCCESS
				                xTemp = 7
			                Case SQL_DATA_NONE
				                xTemp = Weekday(xTempDay) - 1
			                Case SQL_NG
				                Call csOutputLogTxt(err.number, "afSetData_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				                Call asMakeHtml_Error(99)
				                Exit Function
		                End Select

    			        '◆◆ﾜｰｸ登録処理◆◆
	    		        If Not afInsertWorkTable(xSearchShainCD , xTempDayCopy, xTemp, xTempDayCopy) Then Exit Function

			            '◆◆表示順設定◆◆
			            If Not afUpdateWorkDisplayOrder(xSearchShainCD, xTempDayCopy) Then Exit Function
			        End If
        			

	                If CLng(apintKensakuJouken) = 2 Then    '複写時
    			        Redim Preserve apstrShiftDataCopyTo(P_CON_IDX_LASTCOL,xRow*2 + 1)
    			    Else
    			        Redim Preserve apstrShiftData(P_CON_IDX_LASTCOL,xRow*2 + 1)
    			    End If
			        '◆◆人員配置・ｼﾌﾄ申請ﾃﾞｰﾀ取得◆◆
			        xSql = ""
			        xSql = xSql & " SELECT 社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD,部署CD,出勤時間,退勤時間,1,勤務区分"
			        xSql = xSql & "  FROM (SELECT * FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
			        xSql = xSql & "         WHERE 作成日時 = '" & apstrCreateDate & "'"
			        xSql = xSql & "           AND SESSIONID = '" & apstrSessionId & "'"
                    xSql = xSql & "           AND サーバー名 = '" & cfGetServerName() & "') WE_ｼﾌﾄﾃﾞｰﾀ更新F"
			        xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
			        xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
			        xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
			        xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
			        xSql = xSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & aplngSelKigyoCd
			        xSql = xSql & "   AND 社員CD IN (" & xSearchShainCD & ")"
			        xSql = xSql & "   AND 年月日 = '" & xTempDay & "'"
			        xSql = xSql & "   AND VM_勤怠基本勤務区分設定.種別 = 0 "
			        xSql = xSql & "  UNION"
			        xSql = xSql & " SELECT E_ｼﾌﾄ申請F.社員CD,E_ｼﾌﾄ申請F.店舗CD,E_ｼﾌﾄ申請F.部署CD,E_ｼﾌﾄ申請F.出勤時間,E_ｼﾌﾄ申請F.退勤時間,0,勤務区分"
			        xSql = xSql & "  FROM E_ｼﾌﾄ申請F"
			        xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
			        xSql = xSql & "    ON E_ｼﾌﾄ申請F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
			        xSql = xSql & "   AND E_ｼﾌﾄ申請F.応援元店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
			        xSql = xSql & "   AND E_ｼﾌﾄ申請F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
			        xSql = xSql & " WHERE E_ｼﾌﾄ申請F.企業CD = " & aplngSelKigyoCd
			        xSql = xSql & "   AND E_ｼﾌﾄ申請F.社員CD IN (" & xSearchShainCD & ")"
			        xSql = xSql & "   AND E_ｼﾌﾄ申請F.年月日 = '" & xTempDay & "'"
			        xSql = xSql & "   AND VM_勤怠基本勤務区分設定.種別 = 0 "
			        xSql = xSql & " ORDER BY 社員CD"

	                If CLng(apintKensakuJouken) = 2Then
	                    '複写時かつ複写元・先データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写から取得
	                    xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
	                End If

			        '検索データの取得
			        Select Case cfMkArraySearchData(xSql,apstrHaichiCnt,apstrHaichiF,False)
			        Case SQL_NG
			        'エラー時
				        Call csOutputLogTxt(err.number, "afSetData_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				        Call asMakeHtml_Error(99)
				        Exit Function	
			        End Select

	                If CLng(apintKensakuJouken) = 2 Then    '複写時
			            Redim Preserve apstrShiftDataCopyFrom(P_CON_IDX_LASTCOL,xRow*2 + 1)
			            '◆◆複写元人員配置ﾃﾞｰﾀ取得◆◆
			            xSql = ""
			            xSql = xSql & " SELECT 社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.店舗CD,部署CD,出勤時間,退勤時間,1,勤務区分"
			            xSql = xSql & "  FROM (SELECT * FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写"
			            xSql = xSql & "         WHERE 作成日時 = '" & apstrCreateDate & "'"
			            xSql = xSql & "           AND SESSIONID = '" & apstrSessionId & "'"
                        xSql = xSql & "           AND サーバー名 = '" & cfGetServerName() & "') WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写"
			            xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
			            xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.企業CD = VM_勤怠基本勤務区分設定.企業CD "
			            xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.所属店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
			            xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
			            xSql = xSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.企業CD = " & aplngSelKigyoCd
			            xSql = xSql & "   AND 社員CD IN (" & xSearchShainCD & ")"
			            xSql = xSql & "   AND 年月日 = '" & xTempDayCopy & "'"
			            xSql = xSql & "   AND VM_勤怠基本勤務区分設定.種別 = 0 "
			            xSql = xSql & " ORDER BY 社員CD"
			            '検索データの取得
			            Select Case cfMkArraySearchData(xSql,apstrHaichiCntCopyFrom,apstrHaichiFCopyFrom,False)
			            Case SQL_NG
			            'エラー時
				            Call csOutputLogTxt(err.number, "afSetData_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				            Call asMakeHtml_Error(99)
				            Exit Function	
			            End Select
	                End If

	                If CLng(apintKensakuJouken) = 2 Then    '複写時
			            '◆◆ワークデータ取得(複写先)◆◆
			            If Not afGetWorkData(xTempDay, xSearchShainCD, 1) Then Exit Function
	                    '◆◆ワークデータ取得(複写元)◆◆
                        If Not afGetWorkData(xTempDayCopy, xSearchShainCD, 2) Then Exit Function
                        
		                'データ配列セット(複写先)
		                Call asSetArray_Jugyoin(1, xTempDay, xRow, apstrShiftDataCopyTo, apstrWorkDataCopyTo)
		                'データ配列セット(複写元)
		                Call asSetArray_Jugyoin(2, xTempDayCopy, xRow, apstrShiftDataCopyFrom, apstrWorkDataCopyFrom)
        		        
    			        '◆◆ﾜｰｸ登録処理◆◆
	    		        If Not afInsertWorkTable_Copy_Jugyoin(xTempDay, xTempDayCopy, xRow) Then Exit Function
        		        
                    Else
			            '◆◆ワークデータ取得◆◆
			            If Not afGetWorkData(xTempDay, xSearchShainCD, 0) Then Exit Function
		                'データ配列セット
		                Call asSetArray_Jugyoin(0, xTempDay, xRow, apstrShiftData, apstrWorkData)
                    End If
                Else

			        Redim Preserve apstrShiftData(P_CON_IDX_LASTCOL,xRow*2 + 1)

			        '◆◆人員配置・ｼﾌﾄ申請ﾃﾞｰﾀ取得◆◆
			        xSql = ""
			        xSql = xSql & " SELECT 社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD,部署CD,出勤時間,退勤時間,1,勤務区分"
			        xSql = xSql & "  FROM (SELECT * FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
			        xSql = xSql & "         WHERE 作成日時 = '" & apstrCreateDate & "'"
			        xSql = xSql & "           AND SESSIONID = '" & apstrSessionId & "'"
                    xSql = xSql & "           AND サーバー名 = '" & cfGetServerName() & "') WE_ｼﾌﾄﾃﾞｰﾀ更新F"
			        xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
			        xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
			        xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
			        xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
			        xSql = xSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & aplngSelKigyoCd
			        xSql = xSql & "   AND 社員CD IN (" & xSearchShainCD & ")"
			        xSql = xSql & "   AND 年月日 = '" & xTempDay & "'"
			        xSql = xSql & "   AND VM_勤怠基本勤務区分設定.種別 = 0 "
			        xSql = xSql & "  UNION"
			        xSql = xSql & " SELECT E_ｼﾌﾄ申請F.社員CD,E_ｼﾌﾄ申請F.店舗CD,E_ｼﾌﾄ申請F.部署CD,E_ｼﾌﾄ申請F.出勤時間,E_ｼﾌﾄ申請F.退勤時間,0,勤務区分"
			        xSql = xSql & "  FROM E_ｼﾌﾄ申請F"
			        xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
			        xSql = xSql & "    ON E_ｼﾌﾄ申請F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
			        xSql = xSql & "   AND E_ｼﾌﾄ申請F.応援元店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
			        xSql = xSql & "   AND E_ｼﾌﾄ申請F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
			        xSql = xSql & " WHERE E_ｼﾌﾄ申請F.企業CD = " & aplngSelKigyoCd
			        xSql = xSql & "   AND E_ｼﾌﾄ申請F.社員CD IN (" & xSearchShainCD & ")"
			        xSql = xSql & "   AND E_ｼﾌﾄ申請F.年月日 = '" & xTempDay & "'"
			        xSql = xSql & "   AND VM_勤怠基本勤務区分設定.種別 = 0 "
			        xSql = xSql & " ORDER BY 社員CD"

	                If CLng(apintKensakuJouken) = 2 Then
	                    '複写時かつ複写元・先データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写から取得
	                    xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
	                End If

			        '検索データの取得
			        Select Case cfMkArraySearchData(xSql,apstrHaichiCnt,apstrHaichiF,False)
			        Case SQL_NG
			        'エラー時
				        Call csOutputLogTxt(err.number, "afSetData_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				        Call asMakeHtml_Error(99)
				        Exit Function	
			        End Select

		            '◆◆複写元人員配置ﾃﾞｰﾀ取得◆◆
		            xSql = ""
		            xSql = xSql & " SELECT 社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.店舗CD,部署CD,出勤時間,退勤時間,1,勤務区分"
		            xSql = xSql & "  FROM (SELECT * FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写"
		            xSql = xSql & "         WHERE 作成日時 = '" & apstrCreateDate & "'"
		            xSql = xSql & "           AND SESSIONID = '" & apstrSessionId & "'"
                    xSql = xSql & "           AND サーバー名 = '" & cfGetServerName() & "') WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写"
		            xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
		            xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.企業CD = VM_勤怠基本勤務区分設定.企業CD "
		            xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.所属店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
		            xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
		            xSql = xSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.企業CD = " & aplngSelKigyoCd
		            xSql = xSql & "   AND 社員CD IN (" & xSearchShainCD & ")"
		            xSql = xSql & "   AND 年月日 = '" & xTempDayCopy & "'"
		            xSql = xSql & "   AND VM_勤怠基本勤務区分設定.種別 = 0 "
		            xSql = xSql & " ORDER BY 社員CD"
		            '検索データの取得
		            Select Case cfMkArraySearchData(xSql,apstrHaichiCntCopyFrom,apstrHaichiFCopyFrom,False)
		            Case SQL_NG
		            'エラー時
			            Call csOutputLogTxt(err.number, "afSetData_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			            Call asMakeHtml_Error(99)
			            Exit Function	
		            End Select

		            '◆◆ワークデータ取得◆◆
		            If Not afGetWorkData(xTempDay, xSearchShainCD, 0) Then Exit Function
	                'データ配列セット
	                Call asSetArray_Jugyoin(3, xTempDay, xRow, apstrShiftData, apstrWorkData)
                End If
			    xRow = xRow + 1
			    '▲▲▲▲▲▲▲▲
		    End Select
        End If
        
		xTempDay = Format(dateadd("d", 1, xTempDay), "yyyy/mm/dd")
		If CLng(apintKensakuJouken) = 2 Then    '複写時
    		xTempDayCopy = Format(dateadd("d", 1, xTempDayCopy), "yyyy/mm/dd")
		End If
	Loop while xTempDay <= xTempEndDay
	
	If xRow = 0 Then
        If CLng(apintKeikokusha) = 1 and CLng(apintKensakuJouken) = 1 then
    		'警告条件に該当するレコード無し
    		Call asMakeHtml_Error(16)
        Else
            '検索条件に該当するレコード無し
    		Call asMakeHtml_Error(12)
	    End If
		Exit Function
	End If

    If CLng(apintKensakuJouken) = 2 Then    '複写時
	    '人件費計算処理
	    Select Case cfUpdateKintaiJinkenhi(apstrSessionId, apstrCreateDate, apstrLogonUserId, aplngSelKigyoCd, apstrDateCopyS, apstrDateCopyE)
		    Case SQL_NG, G_CON_TB_RETURN_VAL_DB_ERROR, G_CON_TB_RETURN_VAL_OTHER_ERROR, G_CON_TB_RETURN_VAL_SHIFT_OVERLAP
		    'DBエラー, 勤怠共通関数DBエラー, 勤怠共通関数その他エラー, シフト重複
			    Call asMakeHtml_Error(99)
			    Exit Function
		    Case G_CON_TB_RETURN_VAL_NODATA, G_CON_TB_RETURN_VAL_SUCCESS
		    '対象データ無し, 処理成功
	    End Select
    End If

	afSetData_Jugyoin = True

End Function
%>

<%
Sub asSetArray_Jugyoin(ByVal vFlg, ByVal vDate, ByVal vRow, ByRef rShiftData(), ByRef rWorkData())
'************************************************************************
'*  関数名　　: Sub asSetArray_Jugyoin() 
'*  機能概要　: 取得ﾃﾞｰﾀ配列化処理
'*  引数　　　: vFlg：0→通常　1→複写先　2→複写元　3→表示用
'*  　　　    : vDate：年月日
'*  　　　    : vRow：現在の行数
'*  　　　    : rShiftData：値設定先配列(apstrShiftData, apstrShiftDataCopyTo, apstrShiftDataCopyFrom)
'*  　　　    : rWorkData：値設定元配列(apstrWorkData, apstrWorkDataCopyTo, apstrWorkDataCopyFrom)
'*  備考　　　: 
'*  更新履歴　: Rev 14.9.22 新規作成 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xShiftIdx
Dim xIdx
Dim xIdx2
Dim xColFrom
Dim xColTo
Dim xValue
Dim xStartValue

	'▼▼取得ﾃﾞｰﾀ配列化処理▼▼
	rShiftData(P_CON_IDX_SYAINCD,vRow*2)   = apstrTblData(P_CON_S_SYAIN_CD,0)	'従業員CD
	rShiftData(P_CON_IDX_SYAINNM,vRow*2)   = apstrTblData(P_CON_S_SYAIN_NM,0)	'氏名
	rShiftData(P_CON_IDX_SYAINKBN,vRow*2)  = apstrTblData(P_CON_S_SYAIN_KBN,0)	'従業員区分
    rShiftData(P_CON_IDX_HYOJISYAINCD,vRow*2)   = apstrTblData(P_CON_S_HYOJISYAIN_CD,0)	'従業員CD
    If vFlg = 2 Then
        '複写元の場合
	    rShiftData(P_CON_IDX_KINMUKBN,vRow*2)  = apstrTblData(P_CON_S_KINMU_KBN_COPY,0)	'勤務区分
	    rShiftData(P_CON_IDX_ROUDOTIME,vRow*2) = apstrTblData(P_CON_S_ROUDOTIME_COPY,0) '労働時間
        rShiftData(P_CON_IDX_TENPO,xShiftIdx*2) = apstrTblData(P_CON_S_TENPO_CD_COPY,0)	'店舗CD(所属)
        rShiftData(P_CON_IDX_BUSYO,xShiftIdx*2) = apstrTblData(P_CON_S_BUSYO_CD_COPY,0)	'部署CD(所属)
        rShiftData(P_CON_IDX_TENPO_COPY_TO,xShiftIdx*2)     = apstrTblData(P_CON_S_TENPO_CD,xIdx)	'複写先店舗CD(所属)
        rShiftData(P_CON_IDX_BUSYO_COPY_TO,xShiftIdx*2)     = apstrTblData(P_CON_S_BUSYO_CD,xIdx)	'複写先部署CD(所属)
    Else
	    rShiftData(P_CON_IDX_KINMUKBN,vRow*2)  = apstrTblData(P_CON_S_KINMU_KBN,0)	'勤務区分
	    rShiftData(P_CON_IDX_ROUDOTIME,vRow*2) = apstrTblData(P_CON_S_ROUDOTIME,0)  '労働時間
	    rShiftData(P_CON_IDX_TENPO,vRow*2)     = apstrTblData(P_CON_S_TENPO_CD,0)	'店舗CD(所属)
	    rShiftData(P_CON_IDX_BUSYO,vRow*2)     = apstrTblData(P_CON_S_BUSYO_CD,0)	'部署CD(所属)
    End If
	rShiftData(P_CON_IDX_DATE,vRow*2)      = vDate							    '日付
	rShiftData(P_CON_IDX_KINMU_SHIFT_PT,vRow*2) = apstrTblData(P_CON_S_PATTERN_CD,0)	'ｼﾌﾄﾊﾟﾀｰﾝCD(勤務設定)
    rShiftData(P_CON_IDX_SHINSEI_OUEN_KBN,vRow*2) = apstrTblData(P_CON_S_SHINSEI_OUEN_KBN,0)	'申請応援区分
    If CLng(apintKensakuJouken) = 2 Then
        rShiftData(P_CON_IDX_OUEN_NG,xShiftIdx*2) = apstrTblData(P_CON_S_OUEN_NG,0)	'応援不可ﾌﾗｸﾞ
    Else
        rShiftData(P_CON_IDX_OUEN_NG,xShiftIdx*2) = 0	'応援不可ﾌﾗｸﾞ
    End If

	rShiftData(P_CON_IDX_TENPO_NM,vRow*2)   = rWorkData(P_CON_WK_TENPO_NM,0)	'店舗名称
	rShiftData(P_CON_IDX_BUSYO_NM,vRow*2)   = rWorkData(P_CON_WK_BUSHO_NM,0)	'部署名称
	rShiftData(P_CON_IDX_BIRTHDAY,vRow*2)   = rWorkData(P_CON_WK_BIRTH,0)		'年齢
	rShiftData(P_CON_IDX_KANRI_1,vRow*2)    = rWorkData(P_CON_WK_KANRI_1,0)		'管理区分1
	rShiftData(P_CON_IDX_KANRI_2,vRow*2)    = rWorkData(P_CON_WK_KANRI_2,0)		'管理区分2
	rShiftData(P_CON_IDX_KANRI_3,vRow*2)    = rWorkData(P_CON_WK_KANRI_3,0)		'管理区分3
	rShiftData(P_CON_IDX_RANK,vRow*2)       = rWorkData(P_CON_WK_RANK,0)		'ﾗﾝｸ
	rShiftData(P_CON_IDX_HYOUKA,vRow*2)     = rWorkData(P_CON_WK_HYOUKA,0)		'評価
	rShiftData(P_CON_IDX_SHINSEI,vRow*2)    = rWorkData(P_CON_WK_SHINSEI,0)		'申請
	rShiftData(P_CON_IDX_SHINSEIFLG,vRow*2) = rWorkData(P_CON_WK_SHINSEI_FLG,0)	'申請ﾌﾗｸﾞ
	rShiftData(P_CON_IDX_KINMUNAME,vRow*2)  = rWorkData(P_CON_WK_KINMUNAME,0)	'勤務区分名称
	rShiftData(P_CON_IDX_ADD_FLG,vRow*2)    = rWorkData(P_CON_WK_ADD_FLG,0)	'社員追加順
	If IsNull(rShiftData(P_CON_IDX_KINMUKBN,vRow*2)) = True Then
		rShiftData(P_CON_IDX_KINMUKBN,vRow*2)  = rWorkData(P_CON_WK_KINMUKUBUN,0)'勤務区分
	End If
	rShiftData(P_CON_IDX_OWNER_FLG,vRow*2)  = rWorkData(P_CON_WK_OWNER_FLG,0)   'FCｵｰﾅｰﾌﾗｸﾞ
    rShiftData(P_CON_IDX_PATTERN,vRow*2)    = rWorkData(P_CON_WK_PATTERN_NM,0)	'ﾊﾟﾀｰﾝ略称
    rShiftData(P_CON_IDX_SENTAKU,vRow*2) = rWorkData(P_CON_WK_PATTERN_CD,0)	    'ﾊﾟﾀｰﾝCD
    rShiftData(P_CON_IDX_SHINSEITYPE,vRow*2) = rWorkData(P_CON_WK_SHINSEI_TYPE,0)	'申請種別
    rShiftData(P_CON_IDX_SHINSEIKBN,vRow*2) = rWorkData(P_CON_WK_SHINSEI_KBN,0)	    '申請区分
    rShiftData(P_CON_IDX_TAISHOKUFLG,vRow*2) = rWorkData(P_CON_WK_TAISHOKU_FLG,0)   '退職者ﾌﾗｸﾞ
    rShiftData(P_CON_IDX_FUKUSHAFLG,vRow*2) = rWorkData(P_CON_WK_FUKUSHA_FLG,xIdx2)	'複写ﾌﾗｸﾞ
    rShiftData(P_CON_IDX_SHINSEI_KINMU,vRow*2) = rWorkData(P_CON_WK_SHINSEI_KINMU,xIdx2)	'申請_勤務区分

    If vFlg <> 2 Then
        '複写元以外
		If apstrTblData(P_CON_S_STARTTIME,0) <> "" Then
			'申請Fがない場合は出勤可能時間を設定
			xColFrom = cfGetCol(apstrTblData(P_CON_S_STARTTIME,0),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
			xColTo   = cfGetCol(apstrTblData(P_CON_S_ENDTIME,0),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
			Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,"4",vRow*2,P_CON_IDX_LEFTTIME)
			'休憩加味するかどうか
			If apstrShiftRest = "1" Then
				'休憩加味する
				If apstrTblData(P_CON_S_REST_S1,0) <> "" And apstrTblData(P_CON_S_REST_E1,0) <> "" Then
					'ﾀｲﾑﾃｰﾌﾞﾙに休憩時間の範囲をｸﾘｱする
					xColFrom = cfGetCol(apstrTblData(P_CON_S_REST_S1,0),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
					xColTo   = cfGetCol(apstrTblData(P_CON_S_REST_E1,0),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
					Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,"0",vRow*2,P_CON_IDX_LEFTTIME)
				End If
				If apstrTblData(P_CON_S_REST_S2,0) <> "" And apstrTblData(P_CON_S_REST_E2,0) <> "" Then
					'ﾀｲﾑﾃｰﾌﾞﾙに休憩時間2の範囲をｸﾘｱする
					xColFrom = cfGetCol(apstrTblData(P_CON_S_REST_S2,0),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
					xColTo   = cfGetCol(apstrTblData(P_CON_S_REST_E2,0),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
					Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,"0",vRow*2,P_CON_IDX_LEFTTIME)
				End If
				If apstrTblData(P_CON_S_REST_S3,0) <> "" And apstrTblData(P_CON_S_REST_E3,0) <> "" Then
					'ﾀｲﾑﾃｰﾌﾞﾙに休憩時間3の範囲をｸﾘｱする
					xColFrom = cfGetCol(apstrTblData(P_CON_S_REST_S3,0),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
					xColTo   = cfGetCol(apstrTblData(P_CON_S_REST_E3,0),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)
					Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,"0",vRow*2,P_CON_IDX_LEFTTIME)
				End If
			End If
		End If
	End If

	'シフトフラグ設定
    Select Case vFlg
    Case 0, 1   'シフト作成or複写先
		xIdx = 0
		Do until xIdx > apstrHaichiCnt - 1
			xColFrom  = cfGetCol(apstrHaichiF(3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'開始列
			xColTo    = cfGetCol(apstrHaichiF(4,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'終了列
			'選択部署チェック
			If aplngSelBusyoCd = "NOSELECT" Then
				'店舗CD比較
				If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) Then
					'部署CD比較
					If CStr(apstrHaichiF(2,xIdx)) = CStr(rShiftData(P_CON_IDX_BUSYO,vRow*2)) Then
						xValue = P_CON_FLG_JIBUSHO	'自部署
					Else
						xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
					End If
				Else
					xValue = P_CON_FLG_OUEN	'他店舗応援
				End If
			Else
				'店舗CD・部署CD比較
				If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) And _
				   CStr(apstrHaichiF(2,xIdx)) = CStr(aplngSelBusyoCd) Then
					xValue = P_CON_FLG_JIBUSHO	'自部署
				Else
					If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) Then
						xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
					Else
						xValue = P_CON_FLG_OUEN		'他店舗応援
					End If
				End If
			End If
			'ﾀｲﾑﾃｰﾌﾞﾙ設定
			Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,xValue,vRow*2+apstrHaichiF(5,xIdx),P_CON_IDX_LEFTTIME)
			xIdx = xIdx + 1
		Loop
    Case 2      '複写元
	    xIdx = 0
	    Do until xIdx > apstrHaichiCntCopyFrom - 1
		    xColFrom  = cfGetCol(apstrHaichiFCopyFrom(3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'開始列
		    xColTo    = cfGetCol(apstrHaichiFCopyFrom(4,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'終了列
		    '選択部署チェック
		    If aplngSelBusyoCd = "NOSELECT" Then
			    '店舗CD比較
			    If CStr(apstrHaichiFCopyFrom(1,xIdx)) = CStr(aplngSelTenpoCd) Then
				    '部署CD比較
				    If CStr(apstrHaichiFCopyFrom(2,xIdx)) = CStr(rShiftData(P_CON_IDX_BUSYO_COPY_TO,vRow*2)) Then
					    xValue = P_CON_FLG_JIBUSHO	'自部署
				    Else
					    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
				    End If
			    Else
				    xValue = P_CON_FLG_OUEN	'他店舗応援
			    End If
		    Else
			    '店舗CD・部署CD比較
			    If CStr(apstrHaichiFCopyFrom(1,xIdx)) = CStr(aplngSelTenpoCd) And _
			       CStr(apstrHaichiFCopyFrom(2,xIdx)) = CStr(aplngSelBusyoCd) Then
				    xValue = P_CON_FLG_JIBUSHO	'自部署
			    Else
				    If CStr(apstrHaichiFCopyFrom(1,xIdx)) = CStr(aplngSelTenpoCd) Then
					    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
				    Else
					    xValue = P_CON_FLG_OUEN		'他店舗応援
				    End If
			    End If
		    End If
		    'ﾀｲﾑﾃｰﾌﾞﾙ設定
		    Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,xValue,vRow*2+apstrHaichiFCopyFrom(5,xIdx),P_CON_IDX_LEFTTIME)
		    xIdx = xIdx + 1
	    Loop
	Case Else   '表示用
	    xIdx = 0
	    Do until xIdx > apstrHaichiCnt - 1
	    	If CLng(apstrHaichiF(5,xIdx)) = 0 Then
	    		'申請情報のみ取得
			    xColFrom = cfGetCol(apstrHaichiF(3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'開始列
			    xColTo   = cfGetCol(apstrHaichiF(4,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'終了列
			    '選択部署チェック
			    If aplngSelBusyoCd = "NOSELECT" Then
				    '店舗CD比較
				    If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) Then
					    '部署CD比較
					    If CStr(apstrHaichiF(2,xIdx)) = CStr(rShiftData(P_CON_IDX_BUSYO,vRow*2)) Then
						    xValue = P_CON_FLG_JIBUSHO	'自部署
					    Else
						    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
					    End If
				    Else
					    xValue = P_CON_FLG_OUEN	'他店舗応援
				    End If
			    Else
				    '店舗CD・部署CD比較
				    If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) And _
				       CStr(apstrHaichiF(2,xIdx)) = CStr(aplngSelBusyoCd) Then
					    xValue = P_CON_FLG_JIBUSHO	'自部署
				    Else
					    If CStr(apstrHaichiF(1,xIdx))=CStr(aplngSelTenpoCd) Then
						    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
					    Else
						    xValue = P_CON_FLG_OUEN		'他店舗応援
					    End If
				    End If
			    End If
			    'ﾀｲﾑﾃｰﾌﾞﾙ設定
			    Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,xValue,vRow*2+apstrHaichiF(5,xIdx),P_CON_IDX_LEFTTIME)
			End If
		    xIdx = xIdx + 1
	    Loop

        xIdx = 0
        If Left(rShiftData(P_CON_IDX_KINMUKBN,vRow*2), 1) = "I" or ISNULL(rShiftData(P_CON_IDX_KINMUKBN,vRow*2)) Then
            '設定データがる場合のみ
            If CLng(rShiftData(P_CON_IDX_FUKUSHAFLG,vRow*2)) = 0 Then
                '複写元データ
                Do until xIdx > apstrHaichiCntCopyFrom - 1
	                '従業員CD比較
	                xColFrom = cfGetCol(apstrHaichiFCopyFrom(3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'開始列
	                xColTo   = cfGetCol(apstrHaichiFCopyFrom(4,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'終了列
	                '選択部署チェック
	                If aplngSelBusyoCd = "NOSELECT" Then
		                '店舗CD比較
		                If CStr(apstrHaichiFCopyFrom(1,xIdx)) = CStr(aplngSelTenpoCd) Then
			                '部署CD比較
			                If CStr(apstrHaichiFCopyFrom(2,xIdx)) = CStr(rShiftData(P_CON_IDX_BUSYO,vRow*2)) Then
				                xValue = P_CON_FLG_JIBUSHO	'自部署
			                Else
				                xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
			                End If
		                Else
			                xValue = P_CON_FLG_OUEN	'他店舗応援
		                End If
	                Else
		                '店舗CD・部署CD比較
		                If CStr(apstrHaichiFCopyFrom(1,xIdx)) = CStr(aplngSelTenpoCd) And _
		                   CStr(apstrHaichiFCopyFrom(2,xIdx)) = CStr(aplngSelBusyoCd) Then
			                xValue = P_CON_FLG_JIBUSHO	'自部署
		                Else
			                If CStr(apstrHaichiFCopyFrom(1,xIdx))=CStr(aplngSelTenpoCd) Then
				                xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
			                Else
				                xValue = P_CON_FLG_OUEN		'他店舗応援
			                End If
		                End If
	                End If
	                'ﾀｲﾑﾃｰﾌﾞﾙ設定
	                Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,xValue,vRow*2+apstrHaichiFCopyFrom(5,xIdx),P_CON_IDX_LEFTTIME)
                    
                    xIdx = xIdx + 1
                Loop
            Else
                If CLng(rShiftData(P_CON_IDX_SHINSEI_KINMU,vRow*2)) = -1 Then
                    '複写先or通常データ
                    Do until xIdx > apstrHaichiCnt - 1
                	    If CLng(apstrHaichiF(5,xIdx)) = 1 Then
                		    'ｼﾌﾄ情報のみ取得
		                    xColFrom = cfGetCol(apstrHaichiF(3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'開始列
		                    xColTo   = cfGetCol(apstrHaichiF(4,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'終了列
		                    '選択部署チェック
		                    If aplngSelBusyoCd = "NOSELECT" Then
			                    '店舗CD比較
			                    If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) Then
				                    '部署CD比較
				                    If CStr(apstrHaichiF(2,xIdx)) = CStr(rShiftData(P_CON_IDX_BUSYO,vRow*2)) Then
					                    xValue = P_CON_FLG_JIBUSHO	'自部署
				                    Else
					                    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
				                    End If
			                    Else
				                    xValue = P_CON_FLG_OUEN	'他店舗応援
			                    End If
		                    Else
			                    '店舗CD・部署CD比較
			                    If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) And _
			                       CStr(apstrHaichiF(2,xIdx)) = CStr(aplngSelBusyoCd) Then
				                    xValue = P_CON_FLG_JIBUSHO	'自部署
			                    Else
				                    If CStr(apstrHaichiF(1,xIdx))=CStr(aplngSelTenpoCd) Then
					                    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
				                    Else
					                    xValue = P_CON_FLG_OUEN		'他店舗応援
				                    End If
			                    End If
		                    End If
		                    'ﾀｲﾑﾃｰﾌﾞﾙ設定
		                    Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,xValue,vRow*2+apstrHaichiF(5,xIdx),P_CON_IDX_LEFTTIME)
		                End If
	                    xIdx = xIdx + 1
                    Loop
                Else
                    '申請データ
                    Do until xIdx > apstrHaichiCnt - 1
                	    If CLng(apstrHaichiF(5,xIdx)) = 0 Then
                		    '申請情報のみ取得
		                    xColFrom = cfGetCol(apstrHaichiF(3,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'開始列
		                    xColTo   = cfGetCol(apstrHaichiF(4,xIdx),afTime(apstrKaisiTime),P_CON_IDX_LEFTTIME)	'終了列
		                    '選択部署チェック
		                    If aplngSelBusyoCd = "NOSELECT" Then
			                    '店舗CD比較
			                    If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) Then
				                    '部署CD比較
				                    If CStr(apstrHaichiF(2,xIdx)) = CStr(rShiftData(P_CON_IDX_BUSYO,vRow*2)) Then
					                    xValue = P_CON_FLG_JIBUSHO	'自部署
				                    Else
					                    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
				                    End If
			                    Else
				                    xValue = P_CON_FLG_OUEN	'他店舗応援
			                    End If
		                    Else
			                    '店舗CD・部署CD比較
			                    If CStr(apstrHaichiF(1,xIdx)) = CStr(aplngSelTenpoCd) And _
			                       CStr(apstrHaichiF(2,xIdx)) = CStr(aplngSelBusyoCd) Then
				                    xValue = P_CON_FLG_JIBUSHO	'自部署
			                    Else
				                    If CStr(apstrHaichiF(1,xIdx))=CStr(aplngSelTenpoCd) Then
					                    xValue = P_CON_FLG_JITENPO	'他部署応援(自店舗)
				                    Else
					                    xValue = P_CON_FLG_OUEN		'他店舗応援
				                    End If
			                    End If
		                    End If
		                    'ﾀｲﾑﾃｰﾌﾞﾙ設定
		                    Call cfSetTimeTbl2(xColFrom,xColTo,rShiftData,xValue,vRow*2+1,P_CON_IDX_LEFTTIME)
		                End If
	                    xIdx = xIdx + 1
                    Loop
                End If
            End If
        End If
    End Select

End Sub
%>

<%
Function afInsertWorkTable_Copy_Jugyoin(vDate, vDate2, vRow)
'************************************************************************
'*  関数名　　: Function afInsertWorkTable_Copy_Jugyoin() 
'*  機能概要　: ﾜｰｸ登録処理(複写時の表示・登録用データ)
'*  引数　　　: vDate    : 複写先年月日
'*      　　　: vDate2   : 複写元年月日
'*      　　　: vRow     : 行番号
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 14.9.22  新規作成 by 内田
'*  　　　　　: Rev 15.8.24  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 20.6.15  No.159 シフト入力で2桁の勤務区分を対応（s-1068） by 吉村み
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************
Dim xSql
Dim xCount
Dim xTable
Dim xShiftTime
Dim xRestArray()
Dim xRestShainCd
Dim xRestTime
Dim xIdx
Dim xBackShainCd
Dim xBackTime
Dim xCopyFromFlg    'True:シフトを作成or複写で複写元を表示　False:複写先

Dim xRow
Dim xYusenFlg
Dim xShiftNo
Dim xDataKbn        '0:複写元 1:複写先 2:申請(休暇) 3:申請
Dim xOtherKinmuKubun    '応援データ勤務区分

Const CON_MOTO      = 0
Const CON_SAKI      = 1
Const CON_KYUKA     = 2
Const CON_SHINSEI   = 3

Const CON_SHAIN = 0
Const CON_DATE  = 1
Const CON_IN    = 2
Const CON_OUT   = 3
Const CON_FLG   = 4

On Error Resume Next

	afInsertWorkTable_Copy_Jugyoin = False
	
    If CStr(apintPhase) = "" Then
	    'ﾜｰｸ削除処理
	    xSql = ""
	    xSql = xSql & "DELETE FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
	    xSql = xSql & "  WHERE 作成日時  = '" & apstrCreateDate & "'"
	    xSql = xSql & "    AND SESSIONID = '" & apstrSessionId & "'"
        xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
	    xSql = xSql & "    AND 年月日 = '" & vDate & "'"

	    'SQL実行
	    objConn.EXECUTE xSql,xCount
	    If err <> 0 Then
		    'ｴﾗｰ
		    Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		    Call asMakeHtml_Error(99)
		    Exit Function
	    End If

	    xOtherKinmuKubun = ""
	    If Not afGetOtherData(aplngSelKigyoCd, apstrShiftDataCopyTo(P_CON_IDX_SYAINCD, xRow*2), _
	                apstrShiftDataCopyTo(P_CON_IDX_DATE, xRow*2), aplngSelTenpoCd, Request("selBusyo"), xOtherKinmuKubun) Then
	        Call asMakeHtml_Error(99)
	        Exit Function
	    End If

        If xOtherKinmuKubun <> "" Then
            '複写先に応援データが存在する場合は複写先表示
            xDataKbn = CON_SAKI
        Else
	        'ﾜｰｸ登録処理
            Select Case CLng(apintCopyToDisplay)
            Case 0  '複写元表示情報
                xDataKbn = CON_MOTO
            Case Else   '複写先優先表示・申請(休暇)優先・申請優先
                xYusenFlg = false
                
                If CLng(apintCopyToDisplay) = 2 Then
                    '申請(休暇)優先
                    If CLng(apstrShiftDataCopyTo(P_CON_IDX_SHINSEITYPE, vRow*2)) = 1 Then
                        '休暇申請あり
                        xDataKbn = CON_KYUKA
                        xYusenFlg = True
                    End If
                ElseIf CLng(apintCopyToDisplay) = 3 Then
                    '申請優先
                    If CStr(apstrShiftDataCopyTo(P_CON_IDX_SHINSEIKBN, vRow*2)) <> "0" Then
                        If CLng(apstrShiftDataCopyTo(P_CON_IDX_SHINSEITYPE, vRow*2)) = 1 Then
                            '休暇申請
                            xDataKbn = CON_KYUKA
                        Else
                            xDataKbn = CON_SHINSEI
                        End If
                        xYusenFlg = True
                    End If
                End If
                
                If xYusenFlg = false Then
                    If (IsNull(apstrShiftDataCopyTo(P_CON_IDX_ROUDOTIME,vRow*2)) Or apstrShiftDataCopyTo(P_CON_IDX_ROUDOTIME,vRow*2) = "") and apstrShiftDataCopyTo(P_CON_IDX_KINMUKBN, vRow*2) = CON_KOUKYU Then
                        '複写先にデータなし
                        If (IsNull(apstrShiftDataCopyFrom(P_CON_IDX_ROUDOTIME,vRow*2)) Or apstrShiftDataCopyFrom(P_CON_IDX_ROUDOTIME,vRow*2) = "") and apstrShiftDataCopyFrom(P_CON_IDX_KINMUKBN, vRow*2) = CON_KOUKYU Then
                            '複写元にもデータなしがない場合は複写先として表示
                            xDataKbn = CON_SAKI
                        Else
                            '複写元
                            xDataKbn = CON_MOTO
                        End If
                    Else
                        '複写先
                        xDataKbn = CON_SAKI
                    End If
                End If
            End Select
        End If

        If xDataKbn <> CON_SHINSEI Then
            xSql = "INSERT INTO WE_ｼﾌﾄﾃﾞｰﾀ更新F("
            xSql = xSql & " 作成日時 "
            xSql = xSql & ",SESSIONID "
            xSql = xSql & ",サーバー名 "
            xSql = xSql & ",企業CD "
            xSql = xSql & ",社員CD "
            xSql = xSql & ",年月日 "
            xSql = xSql & ",店舗CD "
            xSql = xSql & ",部署CD "
            xSql = xSql & ",勤務区分 "
            xSql = xSql & ",出勤時間 "
            xSql = xSql & ",退勤時間 "
            xSql = xSql & ",労働時間 "
            xSql = xSql & ",人件費 "
            xSql = xSql & ",所属店舗CD "
            xSql = xSql & ",所属店舗名称 "
            xSql = xSql & ",所属部署CD "
            xSql = xSql & ",所属部署名称 "
            xSql = xSql & ",社員区分 "
            xSql = xSql & ",氏名 "
            xSql = xSql & ",生年月日ﾌﾗｸﾞ "
            xSql = xSql & ",ﾗﾝｸ "
            xSql = xSql & ",評価 "
            xSql = xSql & ",管理区分名称1 "
            xSql = xSql & ",管理区分名称2 "
            xSql = xSql & ",管理区分名称3 "
            xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝ略称 "
            xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝCD "
            xSql = xSql & ",ｺﾒﾝﾄ "
            xSql = xSql & ",ｺﾒﾝﾄﾌﾗｸﾞ "
            xSql = xSql & ",ｼﾌﾄ順 "
            xSql = xSql & ",時間指定ﾌﾗｸﾞ "
            xSql = xSql & ",労働時間ﾌﾗｸﾞ "
            xSql = xSql & ",休憩時間ﾌﾗｸﾞ "
            xSql = xSql & ",社員追加順 "
            xSql = xSql & ",表示順 "
            xSql = xSql & ",対象ﾌﾗｸﾞ "
            xSql = xSql & ",複写元年月日 "
            xSql = xSql & ",複写ﾌﾗｸﾞ "
            xSql = xSql & ",表示用社員CD "
            xSql = xSql & ")"
            xSql = xSql & " SELECT "
            Select Case xDataKbn
            Case CON_MOTO   '複写元
                xSql = xSql & " 複写元.作成日時 "
                xSql = xSql & ",複写元.SESSIONID "
                xSql = xSql & ",複写元.サーバー名 "
                xSql = xSql & ",複写元.企業CD "
                xSql = xSql & ",複写元.社員CD "
                xSql = xSql & ",'" & vDate & "' AS 年月日 "
                xSql = xSql & ",複写元.店舗CD "
                xSql = xSql & ",複写元.部署CD "
                xSql = xSql & ",複写元.勤務区分 "
                xSql = xSql & ",複写元.出勤時間 "
                xSql = xSql & ",複写元.退勤時間 "
                xSql = xSql & ",複写元.労働時間 "
                xSql = xSql & ",複写元.人件費 "
                xSql = xSql & ",複写先.所属店舗CD "
                xSql = xSql & ",複写先.所属店舗名称 "
                xSql = xSql & ",複写先.所属部署CD "
                xSql = xSql & ",複写先.所属部署名称 "
                xSql = xSql & ",複写元.社員区分 "
                xSql = xSql & ",複写元.氏名"
                xSql = xSql & ",複写先.生年月日ﾌﾗｸﾞ "
                xSql = xSql & ",複写先.ランク "
                xSql = xSql & ",複写先.評価 "
                xSql = xSql & ",複写先.管理区分名称1 "
                xSql = xSql & ",複写先.管理区分名称2 "
                xSql = xSql & ",複写先.管理区分名称3 "
                xSql = xSql & ",複写元.ｼﾌﾄﾊﾟﾀｰﾝ略称 "
                xSql = xSql & ",複写元.ｼﾌﾄﾊﾟﾀｰﾝCD "
                xSql = xSql & ",複写元.ｺﾒﾝﾄ "
                xSql = xSql & ",複写元.ｺﾒﾝﾄﾌﾗｸﾞ "
                xSql = xSql & ",ROW_NUMBER() OVER (PARTITION BY 複写元.企業CD,複写元.社員CD,複写元.年月日"
                xSql = xSql & "                    ORDER BY 複写元.企業CD,複写元.社員CD,複写元.年月日,複写元.出勤時間) AS ｼﾌﾄ順 "
                xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ "
                xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ "
                xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ "
                xSql = xSql & ",0 AS 社員追加順 "
                xSql = xSql & ",複写元.表示順 "
                xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ "
                xSql = xSql & ",'"  & vDate2 & "' AS 複写元年月日"
                xSql = xSql & ",0 AS 複写ﾌﾗｸﾞ "
                xSql = xSql & ",複写元.表示用社員CD "
                xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写 AS 複写元 "
                xSql = xSql & "  LEFT JOIN WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写 AS 複写先 "
                xSql = xSql & "    ON 複写元.SESSIONID = 複写先.SESSIONID "
                xSql = xSql & "   AND 複写元.作成日時 = 複写先.作成日時 "
                xSql = xSql & "   AND 複写元.サーバー名 = 複写先.サーバー名 "
                xSql = xSql & "   AND 複写元.社員CD = 複写先.社員CD "
                xSql = xSql & "   AND 複写元.年月日 = 複写先.複写元年月日 "
                xSql = xSql & "   AND 複写先.年月日 = '" & vDate & "' "
                xSql = xSql & " WHERE 複写元.作成日時 = '" & apstrCreateDate & "'"
                xSql = xSql & "   AND 複写元.SESSIONID = '" & apstrSessionId & "'"
                xSql = xSql & "   AND 複写元.サーバー名 = '" & cfGetServerName() & "'"
                xSql = xSql & "   AND 複写元.社員CD = " & apstrShiftDataCopyTo(P_CON_IDX_SYAINCD,vRow*2)
                xSql = xSql & "   AND 複写元.年月日 = '"  & vDate2 & "'"

            Case CON_SAKI   '複写先
                xSql = xSql & " 作成日時 "
                xSql = xSql & ",SESSIONID "
                xSql = xSql & ",サーバー名 "
                xSql = xSql & ",企業CD "
                xSql = xSql & ",社員CD "
                xSql = xSql & ",'" & vDate & "' AS 年月日 "
                xSql = xSql & ",店舗CD "
                xSql = xSql & ",部署CD "
                xSql = xSql & ",勤務区分 "
                xSql = xSql & ",出勤時間 "
                xSql = xSql & ",退勤時間 "
                xSql = xSql & ",労働時間 "
                xSql = xSql & ",人件費 "
                xSql = xSql & ",所属店舗CD "
                xSql = xSql & ",所属店舗名称 "
                xSql = xSql & ",所属部署CD "
                xSql = xSql & ",所属部署名称 "
                xSql = xSql & ",社員区分 "
                xSql = xSql & ",氏名"
                xSql = xSql & ",生年月日ﾌﾗｸﾞ "
                xSql = xSql & ",ﾗﾝｸ "
                xSql = xSql & ",評価 "
                xSql = xSql & ",管理区分名称1 "
                xSql = xSql & ",管理区分名称2 "
                xSql = xSql & ",管理区分名称3 "
                xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝ略称 "
                xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝCD "
                xSql = xSql & ",ｺﾒﾝﾄ "
                xSql = xSql & ",ｺﾒﾝﾄﾌﾗｸﾞ "
                xSql = xSql & ",ROW_NUMBER() OVER (PARTITION BY 企業CD,社員CD,年月日"
                xSql = xSql & "                    ORDER BY 企業CD,社員CD,年月日,出勤時間) AS ｼﾌﾄ順 "
                xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ "
                xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ "
                xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ "
                xSql = xSql & ",0 AS 社員追加順 "
                xSql = xSql & ",表示順 "
                xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ "
                xSql = xSql & ",'"  & vDate2 & "' AS 複写元年月日"
                xSql = xSql & ",1 AS 複写ﾌﾗｸﾞ "
                xSql = xSql & ",表示用社員CD "
                xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写 "
                xSql = xSql & " WHERE 作成日時 = '" & apstrCreateDate & "'"
                xSql = xSql & "   AND SESSIONID = '" & apstrSessionId & "'"
                xSql = xSql & "   AND サーバー名 = '" & cfGetServerName() & "'"
                xSql = xSql & "   AND 社員CD = " & apstrShiftDataCopyTo(P_CON_IDX_SYAINCD,vRow*2)
                xSql = xSql & "   AND 年月日 = '"  & vDate & "'"

            Case CON_KYUKA
                xSql = xSql & " 作成日時 "
                xSql = xSql & ",SESSIONID "
                xSql = xSql & ",サーバー名 "
                xSql = xSql & ",企業CD "
                xSql = xSql & ",社員CD "
                xSql = xSql & ",'" & vDate & "' AS 年月日 "
                xSql = xSql & ",店舗CD "
                xSql = xSql & ",部署CD "
                xSql = xSql & "," 
                If Len(apstrShiftDataCopyTo(P_CON_IDX_SHINSEIKBN, vRow*2)) < 3 Then
                    '勤務区分が1桁の場合、IN/OUTの頭文字＋勤務区分（勤務区分がNULLの場合は'0'のみ）となる（例：'(OUTの頭文字→)O2'）
                    xSql = xSql & Right(apstrShiftDataCopyTo(P_CON_IDX_SHINSEIKBN, vRow*2), 1)
                Else
                    '勤務区分が2桁の場合、IN/OUTの頭文字＋勤務区分（例：'(OUTの頭文字→)O10'）
                    xSql = xSql & Right(apstrShiftDataCopyTo(P_CON_IDX_SHINSEIKBN, vRow*2), 2)
                End If
                xSql = xSql & " AS 勤務区分 "
                xSql = xSql & ",'' AS 出勤時間 "
                xSql = xSql & ",'' AS 退勤時間 "
                xSql = xSql & ",0 AS 労働時間 "
                xSql = xSql & ",0 AS 人件費 "
                xSql = xSql & ",所属店舗CD "
                xSql = xSql & ",所属店舗名称 "
                xSql = xSql & ",所属部署CD "
                xSql = xSql & ",所属部署名称 "
                xSql = xSql & ",社員区分 "
                xSql = xSql & ",氏名"
                xSql = xSql & ",生年月日ﾌﾗｸﾞ "
                xSql = xSql & ",ﾗﾝｸ "
                xSql = xSql & ",評価 "
                xSql = xSql & ",管理区分名称1 "
                xSql = xSql & ",管理区分名称2 "
                xSql = xSql & ",管理区分名称3 "
                xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝ略称 "
                xSql = xSql & ",0 AS ｼﾌﾄﾊﾟﾀｰﾝCD "
                xSql = xSql & ",ｺﾒﾝﾄ "
                xSql = xSql & ",ｺﾒﾝﾄﾌﾗｸﾞ "
                xSql = xSql & ",ROW_NUMBER() OVER (PARTITION BY 企業CD,社員CD,年月日"
                xSql = xSql & "                    ORDER BY 企業CD,社員CD,年月日,出勤時間) AS ｼﾌﾄ順 "
                xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ "
                xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ "
                xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ "
                xSql = xSql & ",0 AS 社員追加順 "
                xSql = xSql & ",表示順 "
                xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ "
                xSql = xSql & ",'"  & vDate2 & "' AS 複写元年月日"
                xSql = xSql & ",1 AS 複写ﾌﾗｸﾞ "
                xSql = xSql & ",表示用社員CD "
                xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写 "
                xSql = xSql & " WHERE 作成日時 = '" & apstrCreateDate & "'"
                xSql = xSql & "   AND SESSIONID = '" & apstrSessionId & "'"
                xSql = xSql & "   AND サーバー名 = '" & cfGetServerName() & "'"
                xSql = xSql & "   AND 社員CD = " & apstrShiftDataCopyTo(P_CON_IDX_SYAINCD,vRow*2)
                xSql = xSql & "   AND 年月日 = '"  & vDate & "'"
            End Select
            
            'SQL実行　
            objConn.EXECUTE xSql,xCount
            If err <> 0 Then
	            'ｴﾗｰ
	            Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
	            Call asMakeHtml_Error(99)
	            Exit Function
            End If
        Else
            '申請情報
            xIdx = 0
            xShiftNo = 1
            Do until xIdx > apstrHaichiCnt - 1
                If CLng(apstrHaichiF(5,xIdx)) = 0 Then
                    '申請データのみ
                    '従業員CD比較
                    If CLng(apstrShiftDataCopyTo(P_CON_IDX_SYAINCD,vRow*2)) = CLng(apstrHaichiF(P_CON_IDX_SYAINCD,xIdx)) Then
                        
                        xSql = "INSERT INTO WE_ｼﾌﾄﾃﾞｰﾀ更新F("
                        xSql = xSql & " 作成日時 "
                        xSql = xSql & ",SESSIONID "
                        xSql = xSql & ",サーバー名 "
                        xSql = xSql & ",企業CD "
                        xSql = xSql & ",社員CD "
                        xSql = xSql & ",年月日 "
                        xSql = xSql & ",店舗CD "
                        xSql = xSql & ",部署CD "
                        xSql = xSql & ",勤務区分 "
                        xSql = xSql & ",出勤時間 "
                        xSql = xSql & ",退勤時間 "
                        xSql = xSql & ",労働時間 "
                        xSql = xSql & ",人件費 "
                        xSql = xSql & ",所属店舗CD "
                        xSql = xSql & ",所属店舗名称 "
                        xSql = xSql & ",所属部署CD "
                        xSql = xSql & ",所属部署名称 "
                        xSql = xSql & ",社員区分 "
                        xSql = xSql & ",氏名 "
                        xSql = xSql & ",生年月日ﾌﾗｸﾞ "
                        xSql = xSql & ",ﾗﾝｸ "
                        xSql = xSql & ",評価 "
                        xSql = xSql & ",管理区分名称1 "
                        xSql = xSql & ",管理区分名称2 "
                        xSql = xSql & ",管理区分名称3 "
                        xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝ略称 "
                        xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝCD "
                        xSql = xSql & ",ｺﾒﾝﾄ "
                        xSql = xSql & ",ｺﾒﾝﾄﾌﾗｸﾞ "
                        xSql = xSql & ",ｼﾌﾄ順 "
                        xSql = xSql & ",時間指定ﾌﾗｸﾞ "
                        xSql = xSql & ",労働時間ﾌﾗｸﾞ "
                        xSql = xSql & ",休憩時間ﾌﾗｸﾞ "
                        xSql = xSql & ",社員追加順 "
                        xSql = xSql & ",表示順 "
                        xSql = xSql & ",対象ﾌﾗｸﾞ "
                        xSql = xSql & ",複写元年月日 "
                        xSql = xSql & ",複写ﾌﾗｸﾞ "
                        xSql = xSql & ",申請_勤務区分 "
                        xSql = xSql & ",表示用社員CD "
                        xSql = xSql & ")"
                        xSql = xSql & " SELECT DISTINCT"
                        xSql = xSql & " 作成日時 "
                        xSql = xSql & ",SESSIONID "
                        xSql = xSql & ",サーバー名 "
                        xSql = xSql & ",企業CD "
                        xSql = xSql & ",社員CD "
                        xSql = xSql & ",'" & vDate & "' AS 年月日 "
                        xSql = xSql & ",店舗CD "
                        xSql = xSql & ",部署CD "
                        xSql = xSql & "," & CLng(apstrHaichiF(6,xIdx)) & " AS 勤務区分 "
                        xSql = xSql & ",'" & apstrHaichiF(3,xIdx) & "' AS 出勤時間 "
                        xSql = xSql & ",'" & apstrHaichiF(4,xIdx) & "' AS 退勤時間 "
                        xSql = xSql & "," & cfGetHourDeltaFromTime(apstrHaichiF(3,xIdx),apstrHaichiF(4,xIdx)) & " AS 労働時間 "
                        xSql = xSql & ",0 AS 人件費 "
                        xSql = xSql & ",所属店舗CD "
                        xSql = xSql & ",所属店舗名称 "
                        xSql = xSql & ",所属部署CD "
                        xSql = xSql & ",所属部署名称 "
                        xSql = xSql & ",社員区分 "
                        xSql = xSql & ",氏名"
                        xSql = xSql & ",生年月日ﾌﾗｸﾞ "
                        xSql = xSql & ",ﾗﾝｸ "
                        xSql = xSql & ",評価 "
                        xSql = xSql & ",管理区分名称1 "
                        xSql = xSql & ",管理区分名称2 "
                        xSql = xSql & ",管理区分名称3 "
                        xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝ略称 "
                        xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝCD "
                        xSql = xSql & ",ｺﾒﾝﾄ "
                        xSql = xSql & ",ｺﾒﾝﾄﾌﾗｸﾞ "
                        xSql = xSql & "," & xShiftNo & " "
                        xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ "
                        xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ "
                        xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ "
                        xSql = xSql & ",0 AS 社員追加順 "
                        xSql = xSql & ",表示順 "
                        xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ "
                        xSql = xSql & ",'"  & vDate2 & "' AS 複写元年月日"
                        xSql = xSql & ",1 AS 複写ﾌﾗｸﾞ "
                        xSql = xSql & "," & CLng(apstrHaichiF(6,xIdx)) & " AS 勤務区分 "
                        xSql = xSql & ",表示用社員CD "
                        xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写 "
                        xSql = xSql & " WHERE 作成日時 = '" & apstrCreateDate & "'"
                        xSql = xSql & "   AND SESSIONID = '" & apstrSessionId & "'"
                        xSql = xSql & "   AND サーバー名 = '" & cfGetServerName() & "'"
                        xSql = xSql & "   AND 社員CD = '" & apstrShiftDataCopyTo(P_CON_IDX_SYAINCD,vRow*2) & "'"
                        xSql = xSql & "   AND 年月日 = '"  & vDate & "'"

                        'SQL実行　
                        objConn.EXECUTE xSql,xCount
                        If err <> 0 Then
	                        'ｴﾗｰ
	                        Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
	                        Call asMakeHtml_Error(99)
	                        Exit Function
                        End If
                        xShiftNo = xShiftNo + 1
                    End If
                End If
            xIdx = xIdx + 1
            Loop
        End If
    End If

	'◆◆◆◆警告条件情報のﾌﾗｸﾞを立てる◆◆◆◆
	'** 時間指定が入力された場合 **
	If apstrTimeFrom <> "" Or apstrTimeTo <> "" Then
		xShiftTime = Cstr(apstrKaisiTime) & ":00"
		xSql = ""
		xSql = xSql & " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "    SET 時間指定ﾌﾗｸﾞ = 1"
		xSql = xSql & "  WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "    AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"
		xSql = xSql & "    AND ISNULL(勤務区分,2) <> 2 "
		If apstrTimeFrom <> "" Then
			'Fromが入力されている場合
			xSql = xSql & "    AND (CASE WHEN '" & apstrTimeFrom & "' >= '00:00' AND '" & apstrTimeFrom & "' < '" & xShiftTime & "'"
			xSql = xSql & "              THEN '" & Cstr(CLng(Left(apstrTimeFrom,2)) + 24) & ":" & Right(apstrTimeFrom,2) & "'"
			xSql = xSql & "              ELSE '" & apstrTimeFrom & "'"
			xSql = xSql & "         END <= CASE WHEN 出勤時間 >= '00:00' AND 出勤時間 < '" & xShiftTime & "'"
			xSql = xSql & "                     THEN CONVERT(varchar ,LEFT(出勤時間,2)*1 + 24) + ':' + RIGHT(出勤時間,2)"
			xSql = xSql & "                     ELSE 出勤時間"
			xSql = xSql & "                END"
			xSql = xSql & "      OR CASE WHEN '" & apstrTimeFrom & "' >= '00:00' AND '" & apstrTimeFrom & "' < '" & xShiftTime & "'"
			xSql = xSql & "              THEN '" & Cstr(CLng(Left(apstrTimeFrom,2)) + 24) & ":" & Right(apstrTimeFrom,2) & "'"
			xSql = xSql & "              ELSE '" & apstrTimeFrom & "'"
			xSql = xSql & "         END < CASE WHEN 退勤時間 >= '00:00' AND 退勤時間 <= '" & xShiftTime & "'"
			xSql = xSql & "                    THEN CONVERT(varchar ,LEFT(退勤時間,2)*1 + 24) + ':' + RIGHT(退勤時間,2)"
			xSql = xSql & "                    ELSE 退勤時間"
			xSql = xSql & "               END"
			xSql = xSql & "        )"
		End If
		If apstrTimeTo <> "" Then
			'Toが入力されている場合
			xSql = xSql & "    AND (CASE WHEN 退勤時間 >= '00:00' AND 退勤時間 <= '" & xShiftTime & "'"
			xSql = xSql & "              THEN CONVERT(varchar ,LEFT(退勤時間,2)*1 + 24) + ':' + RIGHT(退勤時間,2)"
			xSql = xSql & "              ELSE 退勤時間"
			xSql = xSql & "         END <= CASE WHEN '" & apstrTimeTo & "' >= '00:00' AND '" & apstrTimeTo & "' <= '" & xShiftTime & "'"
			xSql = xSql & "                    THEN '" & Cstr(CLng(Left(apstrTimeTo,2)) + 24) & ":" & Right(apstrTimeTo,2) & "'"
			xSql = xSql & "                    ELSE '" & apstrTimeTo & "'"
			xSql = xSql & "               END"
			xSql = xSql & "      OR CASE WHEN 出勤時間 >= '00:00' AND 出勤時間 < '" & xShiftTime & "'"
			xSql = xSql & "              THEN CONVERT(varchar ,LEFT(出勤時間,2)*1 + 24) + ':' + RIGHT(出勤時間,2)"
			xSql = xSql & "              ELSE 出勤時間"
			xSql = xSql & "         END < CASE WHEN '" & apstrTimeTo & "' >= '00:00' AND '" & apstrTimeTo & "' <= '" & xShiftTime & "'"
			xSql = xSql & "                     THEN '" & Cstr(CLng(Left(apstrTimeTo,2)) + 24) & ":" & Right(apstrTimeTo,2) & "'"
			xSql = xSql & "                     ELSE '" & apstrTimeTo & "'"
			xSql = xSql & "                END"
			xSql = xSql & "        )"
		End If

		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		End If
	End If
	
	'** 労働時間が入力された場合 **
	'** ※労働時間は、検索部の店舗・部署を見るようにする※ **
	If apstrWorkTimeFrom <> "" Or apstrWorkTimeTo <> "" Then
		xSql = ""
		xSql = xSql & " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "    SET 労働時間ﾌﾗｸﾞ = 1"
		xSql = xSql & "  WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "    AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"
		xSql = xSql & "    AND 社員CD IN (SELECT 社員CD"
		xSql = xSql & "                     FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "                    WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "                      AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "                      AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "                      AND 年月日 = '" & vDate & "'"
		xSql = xSql & "                      AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & aplngSelKigyoCd
		xSql = xSql & "                    GROUP BY 社員CD"
		xSql = xSql & "                   HAVING"
		If apstrWorkTimeFrom <> "" Then
			xSql = xSql & "                          SUM(労働時間) > " & apstrWorkTimeFrom
			If apstrWorkTimeTo <> "" Then
				xSql = xSql & "                      AND SUM(労働時間) <= " & apstrWorkTimeTo
			End If
		Else
			xSql = xSql & "                          SUM(労働時間) <= " & apstrWorkTimeTo
		End If
		xSql = xSql & "                  )"

		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		End If
	End If
	
	'** 休憩時間が入力された場合 **
	If apstrRestTime <> "" Then
		'ｼﾌﾄ開始時間のｾｯﾄ
		xShiftTime = Cstr(apstrKaisiTime) & ":00"
		'休憩がある対象ﾃﾞｰﾀを取得
		xSql = ""
		xSql = xSql & " SELECT 社員CD,年月日"
		xSql = xSql & "       ,CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 出勤時間"
		xSql = xSql & "             ELSE CONVERT(varchar,CONVERT(int,LEFT(出勤時間,2))+24) + RIGHT(出勤時間,3) END AS 出勤時間"
		xSql = xSql & "       ,CASE WHEN 退勤時間 = '00:00' THEN '24:00'"
		xSql = xSql & "             ELSE"
		xSql = xSql & "                  CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 退勤時間"
		xSql = xSql & "                       ELSE CONVERT(varchar,CONVERT(int,LEFT(退勤時間,2))+24) + RIGHT(退勤時間,3) END"
		xSql = xSql & "        END AS 退勤時間"
		xSql = xSql & "       ,CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 0 ELSE 1 END AS 当日ﾌﾗｸﾞ"
		xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "  WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "    AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"
		xSql = xSql & "    AND 社員CD IN (SELECT 社員CD FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "                    WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "                      AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "                      AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "                      AND 年月日 = '" & vDate & "'"
		xSql = xSql & "                      AND ISNULL(勤務区分,2) <> 2"
		xSql = xSql & "                    GROUP BY 社員CD)"
		xSql = xSql & "ORDER BY 社員CD,年月日,当日ﾌﾗｸﾞ,出勤時間"

		'検索データの取得
		Select Case cfMkArraySearchData(xSql,xCount,xRestArray,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		Case SQL_DATA_NONE
		'データ無し
		Case SQL_SUCCESS
		'データ有り
			'初期化
			xRestShainCd = ""
			xRestTime    = 0
			xBackShainCd = 0
			'社員CDでﾙｰﾌﾟ
			For xIdx = 0 To Ubound(xRestArray,2)
				If Clng(xRestArray(CON_SHAIN,xIdx)) = Clng(xBackShainCd) Then
				'社員CDが同じ
					'休憩時間を求める
					xRestTime = xRestTime + afSetTimeToRestMinute(xBackTime,xRestArray(CON_IN,xIdx))
				Else
					If xIdx <> 0 And Clng(xRestTime) < Clng(apstrRestTime) Then
					'休憩時間が指定した休憩時間未満の場合
						'社員CDをｾｯﾄ
						If xRestShainCd = "" Then
							xRestShainCd = Cstr(xBackShainCd)
						Else
							xRestShainCd = Cstr(xRestShainCd) & "," & Cstr(xBackShainCd)
						End If
					End If
					xRestTime = 0
				End If
				xBackShainCd = xRestArray(CON_SHAIN,xIdx)
				xBackTime    = xRestArray(CON_OUT,xIdx)
				'最終行
				If xIdx = Ubound(xRestArray,2) And Clng(xRestTime) < Clng(apstrRestTime) Then
				'休憩時間が指定した休憩時間未満の場合
					'ｷｰCDをｾｯﾄ
					If xRestShainCd = "" Then
						xRestShainCd = Cstr(xBackShainCd)
					Else
						xRestShainCd = Cstr(xRestShainCd) & "," & Cstr(xBackShainCd)
					End If
				End If
			Next

			'ﾌﾗｸﾞを立てる処理
			If xRestShainCd <> "" Then
				'指定した休憩時間未満のﾃﾞｰﾀが存在した場合
				xSql = ""
				xSql = xSql & " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F"
				xSql = xSql & "    SET 休憩時間ﾌﾗｸﾞ = 1"
				xSql = xSql & "  WHERE 作成日時 = '"  & apstrCreateDate & "'"
				xSql = xSql & "    AND SESSIONID = '"  & apstrSessionId & "'"
                xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
				xSql = xSql & "    AND 年月日 = '" & vDate & "'"
				xSql = xSql & "    AND 社員CD IN (" & xRestShainCd & ")"

				'SQL実行
				objConn.EXECUTE xSql,xCount
				If err <> 0 Then
					'ｴﾗｰ
					Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
					Call asMakeHtml_Error(99)
					Exit Function
				End If
			End If
		End Select
	End If

	afInsertWorkTable_Copy_Jugyoin = True

End Function
%>

<%
Function afGetData_ShiftSF(vDate, vDate2, vFlg)
'************************************************************************
'*  関数名　　: Function afGetData_ShiftSF(vDate, vDate2) 
'*  機能概要　: データ取得
'*  引数　　　: vDate   :(開始)年月日
'*  　　　    : vDate2  :終了年月日
'*  　　　    : vFlg    :true→通常、複写先データ  false→複写時の表示用データ
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*  　　　　　: Rev 15.8.24 部署管理単位が店舗単位の場合のSQLバグ修正 by 藤本
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql	'SQL
Dim xTemp	'Temp
Dim xIdx	'ﾙｰﾌﾟｶｳﾝﾀ
Dim xSyain	'検索社員
Dim xCount	'登録件数
Dim xTable	'取得ﾃｰﾌﾞﾙ名(E_人員配置F or WE_ｼﾌﾄ入力)
Dim xAddTable'取得ﾃｰﾌﾞﾙ名(E_人員配置F or WE_ｼﾌﾄ入力)※社員追加時用
Dim xSearchShainCD '検索条件の社員CDor警告条件に該当する社員CD
Dim xWhere
Dim xWhereShift

Dim xPtTable

	afGetData_ShiftSF = False

    If CLng(apintKeikokusha) = 1 and CLng(apintKensakuJouken) = 1 then
        '警告者のみ表示かつｼﾌﾄ作成
	    '警告条件に当てはまる社員CDを取得
	    If Not afGetDataShain_Alert(vDate, aplngNaibuSyainCd, xSearchShainCD) Then Exit Function
        
        '警告条件に該当する社員がいない場合は処理中断
        If xSearchShainCD = "" Then 
			Call asMakeHtml_Error(13)
			Exit Function
		End If
	Else
	    '上記以外
	    xSearchShainCD = aplngNaibuSyainCd
    End If

	'◆◆曜日・祝日を取得◆◆
	xSql = "SELECT 年月日 FROM M_祝祭日 "
	xSql = xSql & " WHERE 年月日 = '" & vDate & "'"
	Select Case cfGetSearchData(xSql,xTemp,False)
		Case SQL_SUCCESS
			xTemp = 7
		Case SQL_DATA_NONE
			xTemp = Weekday(vDate) - 1
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetData_ShiftSF(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
	End Select

    xWhere = ""
    xWhereShift = ""

	'◆◆対象社員取得◆◆
	If CStr(apintPhase) = "" Then
		'初期検索時はE_人員配置Fから取得
		If vFlg Then
    		xTable = "E_人員配置F"

            'ｼﾌﾄﾊﾟﾀｰﾝ表示順を取得
            xPtTable = "LEFT JOIN "
		    xPtTable = xPtTable & "(SELECT E_勤怠F.企業CD,E_勤怠F.社員CD,E_勤怠F.ｼﾌﾄﾊﾟﾀｰﾝCD,ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示順 "
		    xPtTable = xPtTable & "  FROM E_勤怠F "
		    xPtTable = xPtTable & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ AS ｼﾌﾄﾊﾟﾀｰﾝ_勤怠 "
		    xPtTable = xPtTable & "    ON ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.企業CD = E_勤怠F.企業CD "
		    xPtTable = xPtTable & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.ﾊﾟﾀｰﾝCD = E_勤怠F.ｼﾌﾄﾊﾟﾀｰﾝCD "
		    xPtTable = xPtTable & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示制御区分 = 0 "
		    xPtTable = xPtTable & " WHERE E_勤怠F.年月日 = '" & vDate & "' "
		    xPtTable = xPtTable & "   AND E_勤怠F.店舗CD = " & aplngSelTenpoCd
		    xPtTable = xPtTable & " ) AS 勤務シフト "
		    xPtTable = xPtTable & " ON 勤務シフト.企業CD = M_社員.企業CD "
		    xPtTable = xPtTable & " AND 勤務シフト.社員CD = M_社員.社員CD "

	        If CLng(apintKensakuJouken) = 2 Then
	            '初期表示時かつ複写時
                xWhere = "WHERE NOT( "
	            xWhere = xWhere & "ISNULL("
                xWhere = xWhere & "  CASE WHEN VM_勤怠基本勤務区分設定.種別 = 0 "
                xWhere = xWhere & "       THEN 'I' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分) "
                xWhere = xWhere & "       ELSE 'O' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分) END , '" & CON_KOUKYU & "') = '" & CON_KOUKYU & "' "
	            xWhere = xWhere & "  AND ISNULL("
                xWhere = xWhere & "  CASE WHEN VM_勤怠基本勤務区分設定_複写.種別 = 0 "
                xWhere = xWhere & "       THEN 'I' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分_複写) "
                xWhere = xWhere & "       ELSE 'O' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分_複写) END , '" & CON_KOUKYU & "') = '" & CON_KOUKYU & "' "
                If CLng(apintCopyToDisplay) = 2 or CLng(apintCopyToDisplay) = 3 Then
                    '複写先申請情報（休暇のみ）を優先 or 複写先申請情報を優先
                    xWhere = xWhere & " AND TBL_ｼﾌﾄ.自申請勤務区分 IS NULL "
                    xWhere = xWhere & " AND TBL_ｼﾌﾄ.他申請勤務区分 IS NULL "
                End If
                xWhere = xWhere & ") "
	        End If
		    
    	Else
    	    '複写時で表示用データの場合はWE_ｼﾌﾄ入力から取得
		    xTable = "(SELECT DISTINCT 企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,出勤時間,退勤時間,労働時間,人件費 "
		    xTable = xTable & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		    xTable = xTable & " WHERE 作成日時 = '" & apstrCreateDate & "'"
		    xTable = xTable & "   AND SESSIONID = '" & apstrSessionId & "'"
            xTable = xTable & "   AND サーバー名 = '" & cfGetServerName() & "'"
		    xTable = xTable & "   AND 年月日 = '" & vDate & "'"
		    xTable = xTable & "   AND 勤務区分 IS NOT NULL "
		    xTable = xTable & ") WE_ｼﾌﾄﾃﾞｰﾀ更新F"

            'ｼﾌﾄﾊﾟﾀｰﾝ表示順を取得
            xPtTable = "LEFT JOIN "                                             
	        xPtTable = xPtTable & "(SELECT WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝCD,ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示順 "
	        xPtTable = xPtTable & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	        xPtTable = xPtTable & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ AS ｼﾌﾄﾊﾟﾀｰﾝ_勤怠 "
	        xPtTable = xPtTable & "    ON ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.企業CD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD "
	        xPtTable = xPtTable & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.ﾊﾟﾀｰﾝCD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝCD "
		    xPtTable = xPtTable & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示制御区分 = 0 "
	        xPtTable = xPtTable & " WHERE 作成日時 = '" & apstrCreateDate & "' " 
	        xPtTable = xPtTable & "   AND SESSIONID = '" & apstrSessionId & "' "
	        xPtTable = xPtTable & "   AND サーバー名 = '" & cfGetServerName() & "'"
		    xPtTable = xPtTable & "   AND 年月日 = '" & vDate & "' "           
	        xPtTable = xPtTable & " GROUP BY WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝCD,ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示順 "
	        xPtTable = xPtTable & " ) AS 勤務シフト "
	        xPtTable = xPtTable & " ON 勤務シフト.企業CD = M_社員.企業CD "
	        xPtTable = xPtTable & " AND 勤務シフト.社員CD = M_社員.社員CD "

	        If CLng(apintKensakuJouken) = 2 Then
	            '初期表示時かつ複写時
                xWhereShift = "AND EXISTS( "
	            xWhereShift = xWhereShift & "SELECT * "
                xWhereShift = xWhereShift & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
		        xWhereShift = xWhereShift & " WHERE 作成日時 = '" & apstrCreateDate & "'"
		        xWhereShift = xWhereShift & "   AND SESSIONID = '" & apstrSessionId & "'"
                xWhereShift = xWhereShift & "   AND サーバー名 = '" & cfGetServerName() & "'"
		        xWhereShift = xWhereShift & "   AND 年月日 = '" & vDate & "'"
		        xWhereShift = xWhereShift & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = M_社員.企業CD "
		        xWhereShift = xWhereShift & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = M_社員.社員CD) "
	        End If
    	End If
	Else
		'再計算の場合はWE_ｼﾌﾄﾃﾞｰﾀ更新から取得
		xTable = "(SELECT 企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,出勤時間,退勤時間,労働時間,人件費 "
		xTable = xTable & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xTable = xTable & " WHERE 作成日時 = '" & apstrCreateDate & "'"
		xTable = xTable & "   AND SESSIONID = '" & apstrSessionId & "'"
        xTable = xTable & "   AND サーバー名 = '" & cfGetServerName() & "'"
        If CLng(apintKensakuJouken) = 1 or vFlg = false Then
		    xTable = xTable & "   AND 年月日 = '" & vDate & "'"
	    Else
		    xTable = xTable & "   AND 年月日 IN ('" & vDate & "', '" & vDate2 & "')"
        End If
		xTable = xTable & "   AND (勤務区分 IS NOT NULL OR ｼﾌﾄ順 = 0) "     '従業員入替後のPA・応援者も表示する
		xTable = xTable & "   AND 社員追加順 = 0 "
		xTable = xTable & " UNION SELECT 企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,出勤時間,退勤時間,労働時間,人件費 "
		xTable = xTable & "  FROM E_人員配置F "
		xTable = xTable & " WHERE 企業CD = " & aplngSelKigyoCd
        If CLng(apintKensakuJouken) = 1 or vFlg = false Then
			xTable = xTable & "   AND 年月日 = '" & vDate & "'"
	    Else
		    xTable = xTable & "   AND 年月日 IN ('" & vDate & "', '" & vDate2 & "')"
        End If
		xTable = xTable & "   AND 社員CD NOT IN ("
		xTable = xTable & "              SELECT 社員CD "
		xTable = xTable & "                FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
		xTable = xTable & "               WHERE 作成日時 = '" & apstrCreateDate & "'"
		xTable = xTable & "                 AND SESSIONID = '" & apstrSessionId & "'"
	    xTable = xTable & "                 AND サーバー名 = '" & cfGetServerName() & "'"
        If CLng(apintKensakuJouken) = 1 or vFlg = false Then
			xTable = xTable & "                 AND 年月日 = '" & vDate & "')"
	    Else
		    xTable = xTable & "                 AND 年月日 IN ('" & vDate & "', '" & vDate2 & "'))"
        End If
		xTable = xTable & ") WE_ｼﾌﾄﾃﾞｰﾀ更新F"
	
		xAddTable = Replace(xTable, "社員追加順 = 0","社員追加順 <> 0")

        'ｼﾌﾄﾊﾟﾀｰﾝ表示順を取得
        xPtTable = "LEFT JOIN "
	    xPtTable = xPtTable & "(SELECT WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝCD,ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示順 "
	    xPtTable = xPtTable & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	    xPtTable = xPtTable & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ AS ｼﾌﾄﾊﾟﾀｰﾝ_勤怠 "
	    xPtTable = xPtTable & "    ON ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.企業CD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD "
	    xPtTable = xPtTable & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.ﾊﾟﾀｰﾝCD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝCD "
		xPtTable = xPtTable & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示制御区分 = 0 "
	    xPtTable = xPtTable & " WHERE 作成日時 = '" & apstrCreateDate & "' "
	    xPtTable = xPtTable & "   AND SESSIONID = '" & apstrSessionId & "' "
	    xPtTable = xPtTable & "   AND サーバー名 = '" & cfGetServerName() & "'"
		xPtTable = xPtTable & "   AND 年月日 = '" & vDate & "' "
	    xPtTable = xPtTable & " GROUP BY WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝCD,ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示順 "
	    xPtTable = xPtTable & " ) AS 勤務シフト "
	    xPtTable = xPtTable & " ON 勤務シフト.企業CD = M_社員.企業CD "
	    xPtTable = xPtTable & " AND 勤務シフト.社員CD = M_社員.社員CD "
	End If
	
	xSql = " SELECT  TBL_ｼﾌﾄ.社員CD "
	xSql = xSql & ", TBL_ｼﾌﾄ.氏名 "
	xSql = xSql & ", TBL_ｼﾌﾄ.区分 "
	xSql = xSql & ", CASE WHEN VM_勤怠基本勤務区分設定.種別 = 0 "
	xSql = xSql & "       THEN 'I' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分) "
	xSql = xSql & "       ELSE 'O' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分) END AS 勤務区分 "
	xSql = xSql & ", TBL_ｼﾌﾄ.労時間 "
	xSql = xSql & ", TBL_ｼﾌﾄ.出勤 "
	xSql = xSql & ", TBL_ｼﾌﾄ.退勤 "
	xSql = xSql & ", TBL_ｼﾌﾄ.店舗 "
	xSql = xSql & ", TBL_ｼﾌﾄ.部署 "
	xSql = xSql & ", TBL_ｼﾌﾄ.休憩開始 "
	xSql = xSql & ", TBL_ｼﾌﾄ.休憩終了 "
	xSql = xSql & ", TBL_ｼﾌﾄ.自配置勤務区分 "
	xSql = xSql & ", TBL_ｼﾌﾄ.自申請勤務区分 "
	xSql = xSql & ", TBL_ｼﾌﾄ.社員M新店舗開始日 "
	xSql = xSql & ", TBL_ｼﾌﾄ.社員M新店舗CD "
	xSql = xSql & ", TBL_ｼﾌﾄ.社員M店舗CD "
	xSql = xSql & ", TBL_ｼﾌﾄ.社員M社員区分 "
	xSql = xSql & ", TBL_ｼﾌﾄ.社員M新部署CD "
	xSql = xSql & ", TBL_ｼﾌﾄ.社員M部署CD "
	xSql = xSql & ", TBL_ｼﾌﾄ.社員追加順 "
	xSql = xSql & ", 0 AS 年月日 "
	xSql = xSql & ", TBL_ｼﾌﾄ.休憩開始_2 "
	xSql = xSql & ", TBL_ｼﾌﾄ.休憩終了_2 "
	xSql = xSql & ", TBL_ｼﾌﾄ.休憩開始_3 "
	xSql = xSql & ", TBL_ｼﾌﾄ.休憩終了_3 "
	xSql = xSql & ", TBL_ｼﾌﾄ.出勤ｼﾌﾄﾊﾟﾀｰﾝCD "
    xSql = xSql & ", TBL_ｼﾌﾄ.申請応援区分 "
    xSql = xSql & ", TBL_ｼﾌﾄ.表示用社員CD " 
	If CLng(apintKensakuJouken) = 2 Then
	    '複写時
	    xSql = xSql & ", TBL_ｼﾌﾄ.労時間_複写"
	    xSql = xSql & ", CASE WHEN VM_勤怠基本勤務区分設定_複写.種別 = 0 "
	    xSql = xSql & "       THEN 'I' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分_複写) "
	    xSql = xSql & "       ELSE 'O' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分_複写) END AS 勤務区分_複写 "
	    xSql = xSql & ", TBL_ｼﾌﾄ.複写元店舗 "
	    xSql = xSql & ", TBL_ｼﾌﾄ.複写元部署 "
	    xSql = xSql & ", TBL_ｼﾌﾄ.応援不可ﾌﾗｸﾞ "
    End If
	xSql = xSql & " FROM ( "
	xSql = xSql & "SELECT M_社員.社員CD"
	xSql = xSql & "     , 氏名"
	xSql = xSql & "     , CASE WHEN 社員区分=0 THEN '社' ELSE CASE WHEN 社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END AS 区分"
	xSql = xSql & "     , CASE WHEN W_自配置.勤務区分 IS NULL THEN CASE WHEN W_他配置.勤務区分 IS NULL THEN NULL ELSE W_他配置.勤務区分 END ELSE W_自配置.勤務区分 END AS 勤務区分"
	xSql = xSql & "     , CASE WHEN 自労働=0 THEN NULL ELSE 自労働 END AS 労時間"
	xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間開始" & xTemp & " ELSE '' END AS 出勤"
	xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間終了" & xTemp & " ELSE '' END AS 退勤"
	xSql = xSql & "     , CASE WHEN 新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 店舗"
	xSql = xSql & "     , CASE WHEN 新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 部署"
	xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩開始時間" & xTemp & " ELSE '' END AS 休憩開始"
	xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩終了時間" & xTemp & " ELSE '' END AS 休憩終了"
	xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩開始時間" & xTemp & "_2 ELSE '' END AS 休憩開始_2"
	xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩終了時間" & xTemp & "_2 ELSE '' END AS 休憩終了_2"
	xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩開始時間" & xTemp & "_3 ELSE '' END AS 休憩開始_3"
	xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩終了時間" & xTemp & "_3 ELSE '' END AS 休憩終了_3"
	xSql = xSql & "     , W_自配置.勤務区分 AS 自配置勤務区分"
	xSql = xSql & "     , W_自申請.勤務区分 AS 自申請勤務区分"
	xSql = xSql & "     , W_他申請.勤務区分 AS 他申請勤務区分"
	xSql = xSql & "     , M_社員.新店舗開始日 AS 社員M新店舗開始日"
	xSql = xSql & "     , M_社員.新店舗CD AS 社員M新店舗CD"
	xSql = xSql & "     , M_社員.店舗CD AS 社員M店舗CD"
	xSql = xSql & "     , M_社員.社員区分 AS 社員M社員区分"
	xSql = xSql & "     , M_社員.新部署CD AS 社員M新部署CD"
	xSql = xSql & "     , M_社員.部署CD AS 社員M部署CD"
	xSql = xSql & "     , 0 AS 社員追加順"
	xSql = xSql & "     , CASE WHEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD IS NULL "
	xSql = xSql & "         THEN 0 "
	xSql = xSql & "         ELSE "
	xSql = xSql & "             CASE WHEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " > 0 "
	xSql = xSql & "                 THEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " "
	xSql = xSql & "                 ELSE 0 "
	xSql = xSql & "                 END"
	xSql = xSql & "         END AS 出勤ｼﾌﾄﾊﾟﾀｰﾝCD"
	xSql = xSql & "     , CASE WHEN ISNULL(勤務シフト.ｼﾌﾄﾊﾟﾀｰﾝCD, 0) > 0 "
	xSql = xSql & "         THEN ISNULL(勤務シフト.表示順,9999) "
	xSql = xSql & "         ELSE "
	xSql = xSql & "             CASE WHEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD IS NULL "
	xSql = xSql & "                 THEN 0 "
	xSql = xSql & "                 ELSE "
	xSql = xSql & "                     CASE WHEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " > 0"
	xSql = xSql & "                         THEN ISNULL(M_ｼﾌﾄﾊﾟﾀｰﾝ.表示順,9999) "
	xSql = xSql & "                         ELSE 9999 "
	xSql = xSql & "                         END "
	xSql = xSql & "                 END "
	xSql = xSql & "         END AS ｼﾌﾄﾊﾟﾀｰﾝ表示順 "
	xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL THEN CASE WHEN W_他申請.勤務区分 IS NULL THEN 0 ELSE 1 END ELSE 0 END AS 申請応援区分"
	xSql = xSql & "     , M_社員.表示用社員CD"
	If CLng(apintKensakuJouken) = 2 Then
	    xSql = xSql & "     , CASE WHEN 自労働_複写=0 THEN NULL ELSE 自労働_複写 END AS 労時間_複写"
    	xSql = xSql & "     , W_自配置_複写.勤務区分 AS 勤務区分_複写"
	    xSql = xSql & "     , CASE WHEN 新店舗開始日 <= '" & vDate2 & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 複写元店舗"
	    xSql = xSql & "     , CASE WHEN 新店舗開始日 <= '" & vDate2 & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 複写元部署"
        xSql = xSql & "     , CASE WHEN '" & vDate2 & "' < 新店舗開始日 AND 新店舗開始日 <= '" & vDate & "' THEN 1 ELSE 0 END 応援不可ﾌﾗｸﾞ"
    End If

    'M_勤怠基本.部署管理単位：店舗単位の場合のみ 
    If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	     xSql = xSql & "     , ISNULL(M_店舗部署設定.部署表示順,9999) AS 部署表示順"
    End If

	'FROM
	xSql = xSql & " FROM M_社員"

    'M_勤怠基本.部署管理単位：店舗単位の場合のみ
    If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	    xSql = xSql & "  LEFT JOIN M_店舗部署設定 "
	    xSql = xSql & "   ON M_社員.企業CD = M_店舗部署設定.企業CD"
	    xSql = xSql & "  AND (CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)= M_店舗部署設定.店舗CD"
	    xSql = xSql & "  AND (CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END)= M_店舗部署設定.部署CD"
    End If


	'JOIN(W_自配置)
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 自労働,勤務区分"
	xSql = xSql & "              FROM " & xTable
	xSql = xSql & "             WHERE 年月日 = '" & vDate & "'"
	xSql = xSql & "               AND 店舗CD = " & aplngSelTenpoCd
	If aplngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & "           AND 部署CD = " & aplngSelBusyoCd & " " 
	End If
	xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
	xSql = xSql & "           ) W_自配置 "		 
	xSql = xSql & "   ON M_社員.企業CD = W_自配置.企業CD"
	xSql = xSql & "  AND M_社員.社員CD = W_自配置.社員CD"
	'JOIN(W_他配置)
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 他労働,勤務区分"
	xSql = xSql & "              FROM " & xTable
	xSql = xSql & "             WHERE 年月日 = '" & vDate & "'"
	xSql = xSql & "               AND (店舗CD <> " & aplngSelTenpoCd
	If aplngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & "             OR 部署CD <> " & aplngSelBusyoCd
	End If
	xSql = xSql & "                   )"
	xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
	xSql = xSql & "           ) W_他配置 "		 
	xSql = xSql & "   ON M_社員.企業CD = W_他配置.企業CD"
	xSql = xSql & "  AND M_社員.社員CD = W_他配置.社員CD"
	'JOIN(W_自申請)
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,勤務区分"
	xSql = xSql & "              FROM E_ｼﾌﾄ申請F "
    xSql = xSql & "             WHERE 年月日 = '" & vDate & "'"
	xSql = xSql & "               AND 店舗CD = " & aplngSelTenpoCd
	If aplngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & "           AND 部署CD = " & aplngSelBusyoCd
	End If
	xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
	xSql = xSql & "           ) W_自申請 "		 
	xSql = xSql & "   ON M_社員.企業CD = W_自申請.企業CD"
	xSql = xSql & "  AND M_社員.社員CD = W_自申請.社員CD"
	'JOIN(W_他申請)
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,勤務区分"
	xSql = xSql & "              FROM E_ｼﾌﾄ申請F "
    xSql = xSql & "             WHERE 年月日 = '" & vDate & "'"
	xSql = xSql & "               AND (店舗CD <> " & aplngSelTenpoCd
	If aplngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & "             OR 部署CD <> " & aplngSelBusyoCd
	End If
	xSql = xSql & "                   )"
	xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
	xSql = xSql & "           ) W_他申請 "
	xSql = xSql & "   ON M_社員.企業CD = W_他申請.企業CD"
	xSql = xSql & "  AND M_社員.社員CD = W_他申請.社員CD "
	If CLng(apintKensakuJouken) = 2 Then
	    'JOIN(W_自配置_複写)
	    xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 自労働_複写,勤務区分"
	    xSql = xSql & "              FROM " & xTable
	    xSql = xSql & "             WHERE 年月日 = '" & vDate2 & "'"
	    xSql = xSql & "               AND 店舗CD = " & aplngSelTenpoCd
	    If aplngSelBusyoCd <> "NOSELECT" Then
		    xSql = xSql & "           AND 部署CD = " & aplngSelBusyoCd & " " 
	    End If
	    xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
	    xSql = xSql & "           ) W_自配置_複写 "		 
	    xSql = xSql & "   ON M_社員.企業CD = W_自配置_複写.企業CD"
	    xSql = xSql & "  AND M_社員.社員CD = W_自配置_複写.社員CD"

	    'JOIN(W_自申請_複写)
	    xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,勤務区分"
	    xSql = xSql & "              FROM E_ｼﾌﾄ申請F "
        xSql = xSql & "             WHERE 年月日 = '" & vDate2 & "'"
	    xSql = xSql & "               AND 店舗CD = " & aplngSelTenpoCd
	    If aplngSelBusyoCd <> "NOSELECT" Then
		    xSql = xSql & "           AND 部署CD = " & aplngSelBusyoCd
	    End If
	    xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
	    xSql = xSql & "           ) W_自申請_複写 "		 
	    xSql = xSql & "   ON M_社員.企業CD = W_自申請_複写.企業CD"
	    xSql = xSql & "  AND M_社員.社員CD = W_自申請_複写.社員CD"
	End If
	
	xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ "
	xSql = xSql & "    ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " "
	xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 0 "
	xSql = xSql & xPtTable
	'WHERE
	'  ①企業CD = 選択企業CD
	xSql = xSql & "WHERE M_社員.企業CD = " & aplngSelKigyoCd
	'  ②(
		'②-1. 所属店舗の社員
	'        (    店舗CD = 検索部の店舗CD
	'         AND 社員区分 = 0 )
		'②-2. 所属店舗のP/A
	'     OR (    店舗CD = 検索部の店舗CD
	'         AND 部署CD = 検索部の部署CD
	'         AND 社員区分 <> 0
	'         AND (出勤区分 = 0 Or 自申請 Not Null Or 自配置 Not Null Or 他申請 Not Null Or 他配置 Not Null) )
		'②-3. 所属以外の従業員
	'     OR (    店舗CD <> 検索部の店舗CD
	'         AND 部署CD <> 検索部の部署CD
	'         AND (自申請 Not Null Or 自配置 Not Null) )
	'    )
	If vFlg Then
    	'表示用データ以外の時のみ
	    xSql = xSql & "  AND ( "
	    If CLng(apintKensakuJouken) = 2 Then
    	    xSql = xSql & "  ( "
        End If
					    '②-1. 所属店舗の社員
	    xSql = xSql & "          (    CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd
	    If aplngSelBusyoCd <> "NOSELECT" Then
	        '部署選択時は所属部署の社員か応援可能社員を表示
	        xSql = xSql & "           AND (CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aplngSelBusyoCd
    	    xSql = xSql & "                 OR M_社員.応援区分 = 1 )"
	    End If
	    xSql = xSql & "           AND M_社員.社員区分 = 0 )"
					    '②-2. 所属店舗のP/A
	    xSql = xSql & "       OR (    CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd
	    If aplngSelBusyoCd <> "NOSELECT" Then
	        xSql = xSql & "           AND CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aplngSelBusyoCd
	    End If
	    xSql = xSql & "           AND M_社員.社員区分 <> 0"
	    xSql = xSql & "           AND (出勤区分" & xTemp & " = 0 Or  W_自配置.社員CD Is Not Null OR W_自申請.社員CD Is Not Null OR W_他配置.社員CD Is Not Null OR W_他申請.社員CD Is Not Null) )"
					    '②-3. 所属以外の従業員
	    xSql = xSql & "       OR (    NOT ( "
	    xSql = xSql & "                        CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd
	    If aplngSelBusyoCd <> "NOSELECT" Then
	        xSql = xSql & "                    AND CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aplngSelBusyoCd
	    End If
	    xSql = xSql & "                   ) "
	    xSql = xSql & "           AND (W_自配置.社員CD Is Not Null OR W_自申請.社員CD Is Not Null)"
        xSql = xSql & "           AND M_社員.応援区分 = 1 )"
	    xSql = xSql & "      )"

	    If CLng(apintKensakuJouken) = 2 Then
    	    xSql = xSql & "  OR ( "
					    '②-1. 所属店舗の社員
	        xSql = xSql & "          (    CASE WHEN M_社員.新店舗開始日 <= '" & vDate2 & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd
	        If aplngSelBusyoCd <> "NOSELECT" Then
	            '部署選択時は所属部署の社員か応援可能社員を表示
	            xSql = xSql & "           AND (CASE WHEN M_社員.新店舗開始日 <= '" & vDate2 & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aplngSelBusyoCd
    	        xSql = xSql & "                 OR M_社員.応援区分 = 1 )"
	        End If
	        xSql = xSql & "           AND M_社員.社員区分 = 0 )"
					        '②-2. 所属店舗のP/A
	        xSql = xSql & "       OR (    CASE WHEN M_社員.新店舗開始日 <= '" & vDate2 & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd
	        If aplngSelBusyoCd <> "NOSELECT" Then
	            xSql = xSql & "           AND CASE WHEN M_社員.新店舗開始日 <= '" & vDate2 & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aplngSelBusyoCd
	        End If
	        xSql = xSql & "           AND M_社員.社員区分 <> 0"
	        xSql = xSql & "           AND (出勤区分" & xTemp & " = 0 Or  W_自配置_複写.社員CD Is Not Null OR W_自申請_複写.社員CD Is Not Null) )"
					        '②-3. 所属以外の従業員
	        xSql = xSql & "       OR (    NOT ( "
	        xSql = xSql & "                        CASE WHEN M_社員.新店舗開始日 <= '" & vDate2 & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd
	        If aplngSelBusyoCd <> "NOSELECT" Then
	            xSql = xSql & "                    AND CASE WHEN M_社員.新店舗開始日 <= '" & vDate2 & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aplngSelBusyoCd
	        End If
	        xSql = xSql & "                   ) "
	        xSql = xSql & "           AND (W_自配置_複写.社員CD Is Not Null OR W_自申請_複写.社員CD Is Not Null)"
            xSql = xSql & "           AND M_社員.応援区分 = 1 )"
	        xSql = xSql & "      ))"
        End If
    End If

	'  ③社員CD = 検索部の社員CD
	If xSearchShainCD <> "" Then
		xSql = xSql & "AND M_社員.社員CD IN (" & xSearchShainCD & ") "
	End If
	'社員区分
	Select Case CLng(aplngSyainKbn)
	Case 0
	    '社員
	    xSql = xSql & "AND M_社員.社員区分 = 0 "
	Case 1
        'PA
	    xSql = xSql & "AND M_社員.社員区分 IN (1, 2) "
	End Select
	'  ④検索部の年月日From <= 入社年月日
	'    退社年月日 <= 検索部の年月日To
	If CLng(apintKensakuJouken) = 2 Then
	    xSql = xSql & "  AND ((入社年月日 <= '" & vDate & "' AND 退社年月日 >= '" & vDate & "') "
	    xSql = xSql & "       OR (入社年月日 <= '" & vDate2 & "' AND 退社年月日 >= '" & vDate2 & "')) "
	Else
	    xSql = xSql & "  AND 入社年月日 <= '" & vDate & "'"
	    xSql = xSql & "  AND 退社年月日 >= '" & vDate & "' "
	End If
	'  ⑤管理区分 = 検索部の管理区分
	If IsArray(apstrKanriKubun) = True Then
		For xIdx = 0 To Ubound(apstrKanriKubun)
			xSql = xSql & "  AND (管理区分  = " & Trim(apstrKanriKubun(xIdx))
			xSql = xSql & "    OR 管理区分2 = " & Trim(apstrKanriKubun(xIdx))
			xSql = xSql & "    OR 管理区分3 = " & Trim(apstrKanriKubun(xIdx)) & ")"
		Next
	End If
	'  ⑥年齢
	If CStr(apstrBirthDay) <> "3" Then
		'18歳未満・18歳以上の場合
		xSql = xSql & "  AND CASE WHEN M_社員.生年月日 = '9999/99/99' THEN 0"
		xSql = xSql & "           ELSE CASE WHEN CONVERT(VARCHAR,DATEADD(year,18,M_社員.生年月日),111) <= '" & vDate & "' THEN 2"
		xSql = xSql & "                     ELSE 1 "
		xSql = xSql & "                END"
		xSql = xSql & "      END = " & CLng(apstrBirthDay)
	End If
	
	xSql = xSql & xWhereShift
	
	'UNION
	If CStr(apintPhase) <> "" Then
		If CLng(apintKensakuJouken) = 2 Then
    		'再計算and複写時
	        xSql = xSql & "  AND EXISTS(SELECT * "
		    xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		    xSql = xSql & " WHERE 作成日時 = '" & apstrCreateDate & "'"
		    xSql = xSql & "   AND SESSIONID = '" & apstrSessionId & "'"
            xSql = xSql & "   AND サーバー名 = '" & cfGetServerName() & "'"
            xSql = xSql & "   AND 社員追加順 = 0"
            If vFlg = false Then
		        xSql = xSql & "   AND 年月日 = '" & vDate & "'"
	        Else
		        xSql = xSql & "   AND 年月日 IN ('" & vDate & "', '" & vDate2 & "')"
            End If
	        xSql = xSql & "  AND M_社員.企業CD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD"
	        xSql = xSql & "  AND M_社員.社員CD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD)"
            
    	End If

		'再計算の場合はWE_ｼﾌﾄﾃﾞｰﾀ更新Fから取得(追加従業員分)
		xSql = xSql & " UNION "
		xSql = xSql & "SELECT M_社員.社員CD "
		xSql = xSql & "     , M_社員.氏名 "
		xSql = xSql & "     , CASE WHEN M_社員.社員区分=0 THEN '社' ELSE CASE WHEN M_社員.社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END AS 区分 "
		xSql = xSql & "     , CASE WHEN W_自配置.勤務区分 IS NULL THEN CASE WHEN W_他配置.勤務区分 IS NULL THEN NULL ELSE W_他配置.勤務区分 END ELSE W_自配置.勤務区分 END AS 勤務区分 "
		xSql = xSql & "     , CASE WHEN 自労働=0 THEN NULL ELSE 自労働 END AS 労時間 "
		xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN M_社員.出勤時間開始" & xTemp & " ELSE '' END AS 出勤 "
		xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN M_社員.出勤時間終了" & xTemp & " ELSE '' END AS 退勤 "
		xSql = xSql & "     , CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 店舗 "
		xSql = xSql & "     , CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 部署 "
		xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN M_社員.休憩開始時間" & xTemp & " ELSE '' END AS 休憩開始 "
		xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN M_社員.休憩終了時間" & xTemp & " ELSE '' END AS 休憩終了 "
		xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN M_社員.休憩開始時間" & xTemp & "_2 ELSE '' END AS 休憩開始_2 "
		xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN M_社員.休憩終了時間" & xTemp & "_2 ELSE '' END AS 休憩終了_2 "
		xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN M_社員.休憩開始時間" & xTemp & "_3 ELSE '' END AS 休憩開始_3 "
		xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN M_社員.休憩終了時間" & xTemp & "_3 ELSE '' END AS 休憩終了_3 "
		xSql = xSql & "     , W_自配置.勤務区分 AS 自配置勤務区分 "
		xSql = xSql & "     , W_自申請.勤務区分 AS 自申請勤務区分 "
		xSql = xSql & "     , W_他申請.勤務区分 AS 他申請勤務区分 "
		xSql = xSql & "     , M_社員.新店舗開始日 AS 社員M新店舗開始日 "
		xSql = xSql & "     , M_社員.新店舗CD AS 社員M新店舗CD "
		xSql = xSql & "     , M_社員.店舗CD AS 社員M店舗CD "
		xSql = xSql & "     , M_社員.社員区分 AS 社員M社員区分 "
		xSql = xSql & "     , M_社員.新部署CD AS 社員M新部署CD "
		xSql = xSql & "     , M_社員.部署CD AS 社員M部署CD "
		xSql = xSql & "     , WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員追加順 "
	    xSql = xSql & "     , CASE WHEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD IS NULL "
	    xSql = xSql & "         THEN 0 "
	    xSql = xSql & "         ELSE "
	    xSql = xSql & "             CASE WHEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " > 0 "
	    xSql = xSql & "                 THEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " "
	    xSql = xSql & "                 ELSE 0 "
	    xSql = xSql & "                 END"
	    xSql = xSql & "         END AS 出勤ｼﾌﾄﾊﾟﾀｰﾝCD"
	    xSql = xSql & "     , CASE WHEN ISNULL(勤務シフト.ｼﾌﾄﾊﾟﾀｰﾝCD, 0) > 0 "
	    xSql = xSql & "         THEN ISNULL(勤務シフト.表示順,9999) "
	    xSql = xSql & "         ELSE "
	    xSql = xSql & "             CASE WHEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD IS NULL "
	    xSql = xSql & "                 THEN 0 "
	    xSql = xSql & "                 ELSE "
	    xSql = xSql & "                     CASE WHEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " > 0"
	    xSql = xSql & "                         THEN ISNULL(M_ｼﾌﾄﾊﾟﾀｰﾝ.表示順,9999) "
	    xSql = xSql & "                         ELSE 9999 "
	    xSql = xSql & "                         END "
	    xSql = xSql & "                 END "
	    xSql = xSql & "         END AS ｼﾌﾄﾊﾟﾀｰﾝ表示順 "
    	xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL THEN CASE WHEN W_他申請.勤務区分 IS NULL THEN 0 ELSE 1 END ELSE 0 END AS 申請応援区分"
        xSql = xSql & "     , 表示用社員CD "
	    If CLng(apintKensakuJouken) = 2 Then
	        xSql = xSql & "     , CASE WHEN 自労働_複写=0 THEN NULL ELSE 自労働_複写 END AS 労時間_複写"
		    xSql = xSql & "     , CASE WHEN W_自配置_複写.勤務区分 IS NULL THEN CASE WHEN W_他配置_複写.勤務区分 IS NULL THEN NULL ELSE W_他配置_複写.勤務区分 END ELSE W_自配置_複写.勤務区分 END AS 勤務区分_複写 "
	        xSql = xSql & "     , CASE WHEN 新店舗開始日 <= '" & vDate2 & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 複写元店舗"
	        xSql = xSql & "     , CASE WHEN 新店舗開始日 <= '" & vDate2 & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 複写元部署"
	        xSql = xSql & "     , CASE WHEN '" & vDate2 & "' < 新店舗開始日 AND 新店舗開始日 <= '" & vDate & "' THEN 1 ELSE 0 END 応援不可ﾌﾗｸﾞ"
        End If
        

        'M_勤怠基本.部署管理単位：店舗単位の場合のみ
        If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	            xSql = xSql & "     , ISNULL(M_店舗部署設定.部署表示順,9999) AS 部署表示順"
        End If

		xSql = xSql & "  FROM M_社員"

        'M_勤怠基本.部署管理単位：店舗単位の場合のみ
        If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	        xSql = xSql & "  LEFT JOIN M_店舗部署設定 "
	        xSql = xSql & "   ON M_社員.企業CD = M_店舗部署設定.企業CD"
	        xSql = xSql & "  AND (CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)= M_店舗部署設定.店舗CD"
	        xSql = xSql & "  AND (CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END)= M_店舗部署設定.部署CD"
        End If

		xSql = xSql & " INNER JOIN (SELECT 企業CD,社員CD,MAX(社員追加順) AS 社員追加順"
		xSql = xSql & "               FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "              WHERE 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "                AND SESSIONID = '" & apstrSessionId & "'"
        xSql = xSql & "                AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "                AND 社員追加順 <> 0"
		xSql = xSql & "              GROUP BY 企業CD,社員CD) WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "    ON M_社員.企業CD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD"
		xSql = xSql & "   AND M_社員.社員CD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD"
		'JOIN(W_自配置)
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 自労働,勤務区分"
		xSql = xSql & "              FROM " & xAddTable
		xSql = xSql & "             WHERE 年月日 = '" & vDate & "'"
		xSql = xSql & "               AND 店舗CD = " & aplngSelTenpoCd
		If aplngSelBusyoCd <> "NOSELECT" Then
			xSql = xSql & "           AND 部署CD = " & aplngSelBusyoCd & " " 
		End If
		xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
		xSql = xSql & "           ) W_自配置 "		 
		xSql = xSql & "   ON M_社員.企業CD = W_自配置.企業CD"
		xSql = xSql & "  AND M_社員.社員CD = W_自配置.社員CD"
		'JOIN(W_他配置)
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 他労働,勤務区分"
		xSql = xSql & "              FROM " & xAddTable
		xSql = xSql & "             WHERE 年月日 = '" & vDate & "'"
		xSql = xSql & "               AND (店舗CD <> " & aplngSelTenpoCd
		If aplngSelBusyoCd <> "NOSELECT" Then
			xSql = xSql & "             OR 部署CD <> " & aplngSelBusyoCd
		End If
		xSql = xSql & "                   )"
		xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
		xSql = xSql & "           ) W_他配置 "		 
		xSql = xSql & "   ON M_社員.企業CD = W_他配置.企業CD"
		xSql = xSql & "  AND M_社員.社員CD = W_他配置.社員CD"
	
	    If CLng(apintKensakuJouken) = 2 Then
        'JOIN(W_自配置_複写)
            xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 自労働_複写,勤務区分"
            xSql = xSql & "              FROM " & xAddTable
            xSql = xSql & "             WHERE 年月日 = '" & vDate2 & "'"
            xSql = xSql & "               AND 店舗CD = " & aplngSelTenpoCd
            If aplngSelBusyoCd <> "NOSELECT" Then
	            xSql = xSql & "           AND 部署CD = " & aplngSelBusyoCd & " " 
            End If
            xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
            xSql = xSql & "           ) W_自配置_複写 "		 
            xSql = xSql & "   ON M_社員.企業CD = W_自配置_複写.企業CD"
            xSql = xSql & "  AND M_社員.社員CD = W_自配置_複写.社員CD"
		    'JOIN(W_他配置_複写)
		    xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 他労働_複写,勤務区分"
		    xSql = xSql & "              FROM " & xAddTable
		    xSql = xSql & "             WHERE 年月日 = '" & vDate2 & "'"
		    xSql = xSql & "               AND (店舗CD <> " & aplngSelTenpoCd
		    If aplngSelBusyoCd <> "NOSELECT" Then
			    xSql = xSql & "             OR 部署CD <> " & aplngSelBusyoCd
		    End If
		    xSql = xSql & "                   )"
		    xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
		    xSql = xSql & "           ) W_他配置_複写 "		 
		    xSql = xSql & "   ON M_社員.企業CD = W_他配置_複写.企業CD"
		    xSql = xSql & "  AND M_社員.社員CD = W_他配置_複写.社員CD"
        End If
	
		'JOIN(W_自申請)
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,勤務区分"
		xSql = xSql & "              FROM E_ｼﾌﾄ申請F "
		If CLng(apintKensakuJouken) = 1 Then
		    xSql = xSql & "             WHERE 年月日 = '" & vDate & "'"
        Else
            xSql = xSql & "             WHERE 年月日 IN ('" & vDate & "', '" & vDate2 & "')"
        End If
		xSql = xSql & "               AND 店舗CD = " & aplngSelTenpoCd
		If aplngSelBusyoCd <> "NOSELECT" Then
			xSql = xSql & "           AND 部署CD = " & aplngSelBusyoCd
		End If
		xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
		xSql = xSql & "           ) W_自申請 "		 
		xSql = xSql & "   ON M_社員.企業CD = W_自申請.企業CD"
		xSql = xSql & "  AND M_社員.社員CD = W_自申請.社員CD"
		'JOIN(W_他申請)
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,勤務区分"
		xSql = xSql & "              FROM E_ｼﾌﾄ申請F "
		If CLng(apintKensakuJouken) = 1 Then
		    xSql = xSql & "             WHERE 年月日 = '" & vDate & "'"
        Else
            xSql = xSql & "             WHERE 年月日 IN ('" & vDate & "', '" & vDate2 & "')"
        End If
		xSql = xSql & "               AND (店舗CD <> " & aplngSelTenpoCd
		If aplngSelBusyoCd <> "NOSELECT" Then
			xSql = xSql & "             OR 部署CD <> " & aplngSelBusyoCd
		End If
		xSql = xSql & "                   )"
		xSql = xSql & "             GROUP BY 企業CD,社員CD,勤務区分"
		xSql = xSql & "           ) W_他申請 "
		xSql = xSql & "   ON M_社員.企業CD = W_他申請.企業CD"
		xSql = xSql & "  AND M_社員.社員CD = W_他申請.社員CD "
	    xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ "
	    xSql = xSql & "    ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_社員.企業CD "
	    xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " "
	    xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 0 "
    	xSql = xSql & xPtTable
	End If
	xSql = xSql & ") TBL_ｼﾌﾄ "
	xSql = xSql & " LEFT JOIN VM_勤怠基本勤務区分設定 "
	xSql = xSql & "   ON VM_勤怠基本勤務区分設定.企業CD = " & aplngSelKigyoCd
	xSql = xSql & "  AND TBL_ｼﾌﾄ.店舗 = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "  AND TBL_ｼﾌﾄ.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
    If CLng(apintKensakuJouken) = 2 Then
	    xSql = xSql & " LEFT JOIN VM_勤怠基本勤務区分設定 AS VM_勤怠基本勤務区分設定_複写 "
	    xSql = xSql & "   ON VM_勤怠基本勤務区分設定_複写.企業CD = " & aplngSelKigyoCd
	    xSql = xSql & "  AND TBL_ｼﾌﾄ.店舗 = VM_勤怠基本勤務区分設定_複写.店舗CD "
	    xSql = xSql & "  AND TBL_ｼﾌﾄ.勤務区分_複写 = VM_勤怠基本勤務区分設定_複写.区分 "
    End If
    xSql = xSql & xWhere
    
	'ORDER BY
	xSql = xSql & "ORDER BY 社員追加順"
	If CStr(apintSort) = "0" Then
	    'ｼﾌﾄﾊﾟﾀｰﾝ順(自由設定は最後尾)
	    xSql = xSql & "        ,CASE WHEN ｼﾌﾄﾊﾟﾀｰﾝ表示順 = 0 THEN 99999 ELSE ｼﾌﾄﾊﾟﾀｰﾝ表示順 END "
	ElseIf CStr(apintSort) = "1" Then
		'入力順
		'  自配置⇒自申請⇒(店舗CD)⇒(部署CD)⇒社員区分⇒社員CD
		xSql = xSql & "       , CASE WHEN ISNULL(自配置勤務区分,2) <> 2 THEN 0 ELSE 1 END "
		xSql = xSql & "       , CASE WHEN 自申請勤務区分 IS NOT NULL THEN 0 ELSE 1 END "
		If CStr(apintShokuzaiTanni_Tenpo) = "1" And CStr(apintShokuzaiTanni_Busho) = "1" Then
			'所属店舗単位:■店舗 ■部署
			xSql = xSql & "       , CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & vDate & "' THEN 社員M新店舗CD ELSE 社員M店舗CD END = " & aplngSelTenpoCd & " THEN 0 ELSE 1 END "
            'M_勤怠基本.部署管理単位：店舗単位の場合のみ 
            If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	            xSql = xSql & "        ,部署表示順 "
            End If

			If aplngSelBusyoCd <> "NOSELECT" Then
				'選択部署を優先
				xSql = xSql & "        ,CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & vDate & "' THEN 社員M新部署CD ELSE 社員M部署CD END = " & aplngSelBusyoCd & " THEN 0 ELSE 1 END "
			Else
				'部署CD順に
				xSql = xSql & "        ,CASE WHEN 社員M新店舗開始日 <= '" & vDate & "' THEN 社員M新部署CD ELSE 社員M部署CD END "
			End If
		ElseIf CStr(apintShokuzaiTanni_Tenpo) <> "1" And CStr(apintShokuzaiTanni_Busho) = "1" Then
			'所属店舗単位:□店舗 ■部署
            'M_勤怠基本.部署管理単位：店舗単位の場合のみ  
            If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	            xSql = xSql & "        ,部署表示順 "
            End If
			If aplngSelBusyoCd <> "NOSELECT" Then
				'選択部署を優先
				xSql = xSql & "        ,CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & vDate & "' THEN 社員M新部署CD ELSE 社員M部署CD END = " & aplngSelBusyoCd & " THEN 0 ELSE 1 END "
			Else
				'部署CD順に
				xSql = xSql & "        ,CASE WHEN 社員M新店舗開始日 <= '" & vDate & "' THEN 社員M新部署CD ELSE 社員M部署CD END "
			End If
		Else
			'所属店舗単位:上記以外
			xSql = xSql & "       , CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & vDate & "' THEN 社員M新店舗CD ELSE 社員M店舗CD END = " & aplngSelTenpoCd & " THEN 0 ELSE 1 END "
		End If
	Else
		'部署順
		'  部署CD⇒(店舗CD)⇒社員区分⇒社員CD

        'M_勤怠基本.部署管理単位：店舗単位の場合のみ   
        If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	        xSql = xSql & "        ,部署表示順 "
        End If

		If aplngSelBusyoCd <> "NOSELECT" Then
			'選択部署を優先
			xSql = xSql & "        ,CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & vDate & "' THEN 社員M新部署CD ELSE 社員M部署CD END = " & aplngSelBusyoCd & " THEN 0 ELSE 1 END "
		Else
			'部署CD順に
			xSql = xSql & "        ,CASE WHEN 社員M新店舗開始日 <= '" & vDate & "' THEN 社員M新部署CD ELSE 社員M部署CD END "
		End If
		If CStr(apintShokuzaiTanni_Tenpo) = "1" And CStr(apintShokuzaiTanni_Busho) = "1" Then
			'所属店舗単位:■店舗 ■部署
			xSql = xSql & "       , CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & vDate & "' THEN 社員M新店舗CD ELSE 社員M店舗CD END = " & aplngSelTenpoCd & " THEN 0 ELSE 1 END "
		End If
	End If
	xSql = xSql & "        ,社員M社員区分"
	xSql = xSql & "        ,表示用社員CD"
	
	If CLng(apintKensakuJouken) = 2 and vFlg = True Then
	    '複写時かつ複写元・先データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写から取得(再計算)
	    xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
	End If
	
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,aplngDataCnt,apstrTblData,False)
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			Call asMakeHtml_Error(12)
			Exit Function
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetData_ShiftSF(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
	End Select
	
	'◆◆検索社員◆◆
	For xIdx = 0 To aplngDataCnt - 1
		If xIdx = 0 Then
			xSyain = apstrTblData(P_CON_S_SYAIN_CD,xIdx)
		Else
			xSyain = xSyain & "," & apstrTblData(P_CON_S_SYAIN_CD,xIdx)
		End If
	Next

    If vFlg Then
	    '◆◆ﾜｰｸ登録処理◆◆
	    If Not afInsertWorkTable(xSyain , vDate, xTemp, vDate2) Then Exit Function

        '◆◆表示順設定◆◆
        If Not afUpdateWorkDisplayOrder(xSyain, vDate) Then Exit Function

	    '◆◆複写元データ登録処理◆◆
	    If CLng(apintKensakuJouken) = 2 Then
	        '◆◆曜日・祝日を取得◆◆
	        xSql = "SELECT 年月日 FROM M_祝祭日 "
	        xSql = xSql & " WHERE 年月日 = '" & vDate2 & "'"
	        Select Case cfGetSearchData(xSql,xTemp,False)
		        Case SQL_SUCCESS
			        xTemp = 7
		        Case SQL_DATA_NONE
			        xTemp = Weekday(vDate) - 1
		        Case SQL_NG
			        Call csOutputLogTxt(err.number, "afGetData_ShiftSF(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			        Call asMakeHtml_Error(99)
			        Exit Function
	        End Select

	        '◆◆ﾜｰｸ登録処理◆◆
	        If Not afInsertWorkTable(xSyain , vDate2, xTemp, vDate2) Then Exit Function

            '◆◆表示順設定◆◆
            If Not afUpdateWorkDisplayOrder(xSyain, vDate2) Then Exit Function

	    End If

	    '◆◆人員配置・ｼﾌﾄ申請ﾃﾞｰﾀ取得◆◆
	    xSql = ""
	    xSql = xSql & "SELECT 社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD,部署CD,出勤時間,退勤時間,1,勤務区分 "
	    xSql = xSql & " FROM (SELECT * FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
	    xSql = xSql & "        WHERE 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "          AND SESSIONID = '" & apstrSessionId & "'"
        xSql = xSql & "          AND サーバー名 = '" & cfGetServerName() & "') WE_ｼﾌﾄﾃﾞｰﾀ更新F"
	    xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
	    xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	    xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
	    xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	    xSql = xSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & aplngSelKigyoCd
	    xSql = xSql & "   AND 社員CD IN (" & xSyain & ") "
	    xSql = xSql & "   AND 年月日 = '" & vDate & "' "
	    xSql = xSql & "   AND VM_勤怠基本勤務区分設定.種別 = 0 "
	    xSql = xSql & " UNION "
	    xSql = xSql & "SELECT E_ｼﾌﾄ申請F.社員CD,E_ｼﾌﾄ申請F.店舗CD,E_ｼﾌﾄ申請F.部署CD,E_ｼﾌﾄ申請F.出勤時間,E_ｼﾌﾄ申請F.退勤時間,0,勤務区分 "
	    xSql = xSql & "  FROM E_ｼﾌﾄ申請F "
	    xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
	    xSql = xSql & "    ON E_ｼﾌﾄ申請F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	    xSql = xSql & "   AND E_ｼﾌﾄ申請F.応援元店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
	    xSql = xSql & "   AND E_ｼﾌﾄ申請F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	    xSql = xSql & " WHERE E_ｼﾌﾄ申請F.企業CD = " & aplngSelKigyoCd
	    xSql = xSql & "   AND E_ｼﾌﾄ申請F.社員CD IN (" & xSyain & ") "
	    xSql = xSql & "   AND E_ｼﾌﾄ申請F.年月日 = '" & vDate & "' "
	    xSql = xSql & "   AND VM_勤怠基本勤務区分設定.種別 = 0 "
	    xSql = xSql & " ORDER BY 社員CD "

	    If CLng(apintKensakuJouken) = 2Then
	        '複写時かつ複写元・先データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写から取得
	        xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
	    End If

	    '検索データの取得
	    Select Case cfMkArraySearchData(xSql,apstrHaichiCnt,apstrHaichiF,False)
		    Case SQL_NG
			    'エラー時
			    Call csOutputLogTxt(err.number, "afGetData_ShiftSF(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			    Call asMakeHtml_Error(99)
			    Exit Function
	    End Select

	    '複写時
	    If CLng(apintKensakuJouken) = 2 Then
	        xSql = ""
	        xSql = xSql & "SELECT 社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.店舗CD,部署CD,出勤時間,退勤時間,1,勤務区分 "
	        xSql = xSql & " FROM (SELECT * FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写"
	        xSql = xSql & "        WHERE 作成日時 = '" & apstrCreateDate & "'"
	        xSql = xSql & "          AND SESSIONID = '" & apstrSessionId & "'"
            xSql = xSql & "          AND サーバー名 = '" & cfGetServerName() & "') WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写"
	        xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
	        xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	        xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.所属店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
	        xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	        xSql = xSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.企業CD = " & aplngSelKigyoCd
	        xSql = xSql & "   AND 社員CD IN (" & xSyain & ") "
	        xSql = xSql & "   AND 年月日 = '" & vDate2 & "' "
	        xSql = xSql & "   AND VM_勤怠基本勤務区分設定.種別 = 0 "
	        xSql = xSql & " ORDER BY 社員CD "
	        '検索データの取得
	        Select Case cfMkArraySearchData(xSql,apstrHaichiCntCopyFrom,apstrHaichiFCopyFrom,False)
		        Case SQL_NG
			        'エラー時
			        Call csOutputLogTxt(err.number, "afGetData_ShiftSF(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			        Call asMakeHtml_Error(99)
			        Exit Function
	        End Select
        End If
        
	    '◆◆時間別の必要人員を取得◆◆
	    xSql = "SELECT 時間 AS 時間COL"
	    xSql = xSql & " ,MAX(人数) AS 人数"
	    xSql = xSql & "  FROM E_日別時間別人員F "
	    xSql = xSql & " WHERE 企業CD = " & aplngSelKigyoCd
	    xSql = xSql & "   AND 店舗CD = " & aplngSelTenpoCd
	    xSql = xSql & "   AND 年月日 = '" & vDate & "'"
	    If aplngSelBusyoCd <> "NOSELECT" Then
		    xSql = xSql & "   AND 部署CD = " & aplngSelBusyoCd
	    End If
	    xSql = xSql & " GROUP BY 時間"
	    '検索データの取得
	    Select Case cfMkArraySearchData(xSql,apintJininCnt,apstrJinin,False)
		    Case SQL_NG
		    'エラー時
			    Call csOutputLogTxt(err.number, "afGetData_ShiftSF(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			    Call asMakeHtml_Error(99)
			    Exit Function
	    End Select
	Else

        '◆◆表示順設定◆◆
        If Not afUpdateWorkDisplayOrder(xSyain, vDate) Then Exit Function

	    '◆◆人員配置・ｼﾌﾄ申請ﾃﾞｰﾀ取得◆◆
	    xSql = ""
	    xSql = xSql & "SELECT 社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD,部署CD,出勤時間,退勤時間,1,勤務区分 "
	    xSql = xSql & " FROM (SELECT * FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
	    xSql = xSql & "        WHERE 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "          AND SESSIONID = '" & apstrSessionId & "'"
        xSql = xSql & "          AND サーバー名 = '" & cfGetServerName() & "') WE_ｼﾌﾄﾃﾞｰﾀ更新F"
	    xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
	    xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	    xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
	    xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	    xSql = xSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & aplngSelKigyoCd
	    xSql = xSql & "   AND 社員CD IN (" & xSyain & ") "
	    xSql = xSql & "   AND 年月日 = '" & vDate & "' "
	    xSql = xSql & "   AND VM_勤怠基本勤務区分設定.種別 = 0 "
	    xSql = xSql & " UNION "
	    xSql = xSql & "SELECT E_ｼﾌﾄ申請F.社員CD,E_ｼﾌﾄ申請F.店舗CD,E_ｼﾌﾄ申請F.部署CD,E_ｼﾌﾄ申請F.出勤時間,E_ｼﾌﾄ申請F.退勤時間,0,勤務区分 "
	    xSql = xSql & "  FROM E_ｼﾌﾄ申請F "
	    xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
	    xSql = xSql & "    ON E_ｼﾌﾄ申請F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	    xSql = xSql & "   AND E_ｼﾌﾄ申請F.応援元店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
	    xSql = xSql & "   AND E_ｼﾌﾄ申請F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	    xSql = xSql & " WHERE E_ｼﾌﾄ申請F.企業CD = " & aplngSelKigyoCd
	    xSql = xSql & "   AND E_ｼﾌﾄ申請F.社員CD IN (" & xSyain & ") "
	    xSql = xSql & "   AND E_ｼﾌﾄ申請F.年月日 = '" & vDate & "' "
	    xSql = xSql & "   AND VM_勤怠基本勤務区分設定.種別 = 0 "
	    xSql = xSql & " ORDER BY 社員CD "

	    '検索データの取得
	    Select Case cfMkArraySearchData(xSql,apstrHaichiCnt,apstrHaichiF,False)
		    Case SQL_NG
			    'エラー時
			    Call csOutputLogTxt(err.number, "afGetData_ShiftSF(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			    Call asMakeHtml_Error(99)
			    Exit Function
	    End Select

	    '複写時の表示用データの場合は退職者ﾌﾗｸﾞ更新
        '◆◆退職者ﾌﾗｸﾞ更新◆◆
	    xSql = ""
	    xSql = xSql & " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	    xSql = xSql & "    SET WE_ｼﾌﾄﾃﾞｰﾀ更新F.退職者ﾌﾗｸﾞ = 1 "
	    xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	    xSql = xSql & "  INNER JOIN M_社員 "
	    xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = M_社員.企業CD "
	    xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = M_社員.社員CD "
	    xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "'"
	    xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionId & "'"
        xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
	    xSql = xSql & "    AND NOT(M_社員.入社年月日 <= '" & vDate & "' and '" & vDate & "' <= M_社員.退社年月日)"
	    'SQL実行
	    objConn.EXECUTE xSql,xCount
	    If err <> 0 Then
		    'ｴﾗｰ
		    Call csOutputLogTxt(err.number, "afGetData_ShiftSF(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		    Call asMakeHtml_Error(99)
		    Exit Function
	    End If
    End If
	afGetData_ShiftSF = True

End Function
%>

<%
Function afGetData_Alert()
'************************************************************************
'*  関数名　　: Function afGetData_Alert() 
'*  機能概要　: 「警告」検索時データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xKensakuDate    '対象年月日
Dim xShainCd        '対象社員CD
Dim xTotalShainCd   '全対象社員CD(対象件数判定用)
Dim xSql
Dim xTemp
Dim xTable

Dim xPtTable

	afGetData_Alert = False

	'初期設定
	xKensakuDate  = apstrDateFrom
	xTotalShainCd = ""
	aplngDataTotalCnt = 0

	Do Until xKensakuDate > apstrDateTo

		'Ⅰ.警告条件に当てはまる社員CDを取得
		If Not afGetDataShain_Alert(xKensakuDate, aplngNaibuSyainCd, xShainCd) Then Exit Function

		'Ⅱ.社員CDを集計
		If xTotalShainCd <> "" Then
			xTotalShainCd = xTotalShainCd & ","
		End If
		xTotalShainCd = xTotalShainCd & xShainCd

		'Ⅲ
		If xShainCd <> "" Then
		'警告条件に当てはまる社員が存在する場合
			'Ⅲ-1.ﾏｽﾀ情報取得
			'◆◆曜日・祝日を取得◆◆
			xSql = "SELECT 年月日 FROM M_祝祭日 "
			xSql = xSql & " WHERE 年月日 = '" & xKensakuDate & "'"
			Select Case cfGetSearchData(xSql,xTemp,False)
				Case SQL_SUCCESS
					xTemp = 7
				Case SQL_DATA_NONE
					xTemp = Weekday(xKensakuDate) - 1
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afGetData_Alert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
					Call asMakeHtml_Error(99)
					Exit Function
			End Select

			'◆◆対象社員取得◆◆
			If CStr(apintPhase) = "" Then
				'初期検索時はE_人員配置Fから取得
				xTable = "E_人員配置F"

                'ｼﾌﾄﾊﾟﾀｰﾝ表示順を取得
                xPtTable = "LEFT JOIN "
		        xPtTable = xPtTable & "(SELECT E_勤怠F.企業CD,E_勤怠F.社員CD,E_勤怠F.ｼﾌﾄﾊﾟﾀｰﾝCD,ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示順 "
		        xPtTable = xPtTable & "  FROM E_勤怠F "
		        xPtTable = xPtTable & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ AS ｼﾌﾄﾊﾟﾀｰﾝ_勤怠 "
		        xPtTable = xPtTable & "    ON ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.企業CD = E_勤怠F.企業CD "
		        xPtTable = xPtTable & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.ﾊﾟﾀｰﾝCD = E_勤怠F.ｼﾌﾄﾊﾟﾀｰﾝCD "
        		xPtTable = xPtTable & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示制御区分 = 0 "
		        xPtTable = xPtTable & " WHERE E_勤怠F.年月日 = '" & xKensakuDate & "' "
		        xPtTable = xPtTable & "   AND E_勤怠F.店舗CD = " & aplngSelTenpoCd
		        xPtTable = xPtTable & " ) AS 勤務シフト "
		        xPtTable = xPtTable & " ON 勤務シフト.企業CD = M_社員.企業CD "
		        xPtTable = xPtTable & " AND 勤務シフト.社員CD = M_社員.社員CD "
			Else
				'再計算の場合はWE_ｼﾌﾄ入力から取得
				xTable = "(SELECT * FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
				xTable = xTable & " WHERE 作成日時 = '" & apstrCreateDate & "'"
				xTable = xTable & "   AND SESSIONID = '" & apstrSessionId & "'"
                xTable = xTable & "   AND サーバー名 = '" & cfGetServerName() & "'"
				xTable = xTable & "   AND 社員追加順 = 0) WE_ｼﾌﾄﾃﾞｰﾀ更新F"

                'ｼﾌﾄﾊﾟﾀｰﾝ表示順を取得
                xPtTable = "LEFT JOIN "
	            xPtTable = xPtTable & "(SELECT WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝCD,ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示順 "
	            xPtTable = xPtTable & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	            xPtTable = xPtTable & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ AS ｼﾌﾄﾊﾟﾀｰﾝ_勤怠 "
	            xPtTable = xPtTable & "    ON ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.企業CD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD "
	            xPtTable = xPtTable & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.ﾊﾟﾀｰﾝCD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝCD "
		        xPtTable = xPtTable & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示制御区分 = 0 "
	            xPtTable = xPtTable & " WHERE 作成日時 = '" & apstrCreateDate & "' "
	            xPtTable = xPtTable & "   AND SESSIONID = '" & apstrSessionId & "' "
	            xPtTable = xPtTable & "   AND サーバー名 = '" & cfGetServerName() & "'"
		        xPtTable = xPtTable & "   AND 年月日 = '" & xKensakuDate & "' "
	            xPtTable = xPtTable & " GROUP BY WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝCD,ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示順 "
	            xPtTable = xPtTable & " ) AS 勤務シフト "
	            xPtTable = xPtTable & " ON 勤務シフト.企業CD = M_社員.企業CD "
	            xPtTable = xPtTable & " AND 勤務シフト.社員CD = M_社員.社員CD "
			End If
			xSql = " SELECT  TBL_ｼﾌﾄ.社員CD "
			xSql = xSql & ", TBL_ｼﾌﾄ.氏名 "
			xSql = xSql & ", TBL_ｼﾌﾄ.区分 "
			xSql = xSql & ", CASE WHEN VM_勤怠基本勤務区分設定.種別 = 0 "
			xSql = xSql & "       THEN 'I' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分) "
			xSql = xSql & "       ELSE 'O' + CONVERT(VARCHAR,TBL_ｼﾌﾄ.勤務区分) END AS 勤務区分 "
			xSql = xSql & ", TBL_ｼﾌﾄ.労時間 "
			xSql = xSql & ", TBL_ｼﾌﾄ.出勤 "
			xSql = xSql & ", TBL_ｼﾌﾄ.退勤 "
			xSql = xSql & ", TBL_ｼﾌﾄ.店舗 "
			xSql = xSql & ", TBL_ｼﾌﾄ.部署 "
			xSql = xSql & ", TBL_ｼﾌﾄ.休憩開始 "
			xSql = xSql & ", TBL_ｼﾌﾄ.休憩終了 "
			xSql = xSql & ", TBL_ｼﾌﾄ.自配置勤務区分 "
			xSql = xSql & ", TBL_ｼﾌﾄ.自申請勤務区分 "
			xSql = xSql & ", TBL_ｼﾌﾄ.社員M新店舗開始日 "
			xSql = xSql & ", TBL_ｼﾌﾄ.社員M新店舗CD "
			xSql = xSql & ", TBL_ｼﾌﾄ.社員M店舗CD "
			xSql = xSql & ", TBL_ｼﾌﾄ.社員M社員区分 "
			xSql = xSql & ", TBL_ｼﾌﾄ.社員M新部署CD "
			xSql = xSql & ", TBL_ｼﾌﾄ.社員M部署CD "
			xSql = xSql & ", 0 AS 社員追加順 "
			xSql = xSql & ", TBL_ｼﾌﾄ.年月日 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.休憩開始_2 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.休憩終了_2 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.休憩開始_3 "
		    xSql = xSql & ", TBL_ｼﾌﾄ.休憩終了_3 "
        	xSql = xSql & ", TBL_ｼﾌﾄ.出勤ｼﾌﾄﾊﾟﾀｰﾝCD "
            xSql = xSql & ", TBL_ｼﾌﾄ.申請応援区分 "
            xSql = xSql & ", TBL_ｼﾌﾄ.表示用社員CD "
			xSql = xSql & " FROM ("
			xSql = xSql & "SELECT M_社員.社員CD"
			xSql = xSql & "     , 氏名"
			xSql = xSql & "     , CASE WHEN 社員区分=0 THEN '社' ELSE CASE WHEN 社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END AS 区分"
			xSql = xSql & "     , CASE WHEN W_自配置.勤務区分 IS NULL THEN CASE WHEN W_他配置.勤務区分 IS NULL THEN NULL ELSE W_他配置.勤務区分 END ELSE W_自配置.勤務区分 END AS 勤務区分"
			xSql = xSql & "     , CASE WHEN 自労働=0 THEN NULL ELSE 自労働 END AS 労時間"
			xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間開始" & xTemp & " ELSE '' END AS 出勤"
			xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間終了" & xTemp & " ELSE '' END AS 退勤"
			xSql = xSql & "     , CASE WHEN 新店舗開始日 <= '" & xKensakuDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 店舗"
			xSql = xSql & "     , CASE WHEN 新店舗開始日 <= '" & xKensakuDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 部署"
			xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩開始時間" & xTemp & " ELSE '' END AS 休憩開始"
			xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩終了時間" & xTemp & " ELSE '' END AS 休憩終了"
		    xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩開始時間" & xTemp & "_2 ELSE '' END AS 休憩開始_2"
		    xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩終了時間" & xTemp & "_2 ELSE '' END AS 休憩終了_2"
		    xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩開始時間" & xTemp & "_3 ELSE '' END AS 休憩開始_3"
		    xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩終了時間" & xTemp & "_3 ELSE '' END AS 休憩終了_3"
			xSql = xSql & "     , W_自配置.勤務区分 AS 自配置勤務区分"
			xSql = xSql & "     , W_自申請.勤務区分 AS 自申請勤務区分"
			xSql = xSql & "     , M_社員.新店舗開始日 AS 社員M新店舗開始日"
			xSql = xSql & "     , M_社員.新店舗CD AS 社員M新店舗CD"
			xSql = xSql & "     , M_社員.店舗CD AS 社員M店舗CD"
			xSql = xSql & "     , M_社員.社員区分 AS 社員M社員区分"
			xSql = xSql & "     , M_社員.新部署CD AS 社員M新部署CD"
			xSql = xSql & "     , M_社員.部署CD AS 社員M部署CD"
			xSql = xSql & "     , '" & xKensakuDate & "' AS 年月日"
	        xSql = xSql & "     , CASE WHEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD IS NULL "
	        xSql = xSql & "         THEN 0 "
	        xSql = xSql & "         ELSE "
	        xSql = xSql & "             CASE WHEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " > 0 "
	        xSql = xSql & "                 THEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " "
	        xSql = xSql & "                 ELSE 0 "
	        xSql = xSql & "                 END"
	        xSql = xSql & "         END AS 出勤ｼﾌﾄﾊﾟﾀｰﾝCD"
	        xSql = xSql & "     , CASE WHEN ISNULL(勤務シフト.ｼﾌﾄﾊﾟﾀｰﾝCD, 0) > 0 "
	        xSql = xSql & "         THEN ISNULL(勤務シフト.表示順,9999) "
	        xSql = xSql & "         ELSE "
	        xSql = xSql & "             CASE WHEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD IS NULL "
	        xSql = xSql & "                 THEN 0 "
	        xSql = xSql & "                 ELSE "
	        xSql = xSql & "                     CASE WHEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " > 0"
	        xSql = xSql & "                         THEN ISNULL(M_ｼﾌﾄﾊﾟﾀｰﾝ.表示順,9999) "
	        xSql = xSql & "                         ELSE 9999 "
	        xSql = xSql & "                         END "
	        xSql = xSql & "                 END "
	        xSql = xSql & "         END AS ｼﾌﾄﾊﾟﾀｰﾝ表示順 "
        	xSql = xSql & "     , CASE WHEN W_自申請.勤務区分 IS NULL THEN CASE WHEN W_他申請.勤務区分 IS NULL THEN 0 ELSE 1 END ELSE 0 END AS 申請応援区分"
            If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	            xSql = xSql & "        ,ISNULL(部署表示順,9999) AS 部署表示順"
            End If		

			'FROM
            xSql = xSql & ", 表示用社員CD　"
			xSql = xSql & "  FROM M_社員"
			'JOIN(W_自配置)
			xSql = xSql & "  LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 自労働,勤務区分"
			xSql = xSql & "               FROM " & xTable
			xSql = xSql & "              WHERE 年月日 = '" & xKensakuDate & "'"
			xSql = xSql & "                AND 店舗CD = " & aplngSelTenpoCd
			If aplngSelBusyoCd <> "NOSELECT" Then
				xSql = xSql & "            AND 部署CD = " & aplngSelBusyoCd & " " 
			End If
			xSql = xSql & "              GROUP BY 企業CD,社員CD,勤務区分"
			xSql = xSql & "            ) W_自配置 "		 
			xSql = xSql & "    ON M_社員.企業CD = W_自配置.企業CD"
			xSql = xSql & "   AND M_社員.社員CD = W_自配置.社員CD"
			'JOIN(W_他配置)
			xSql = xSql & "  LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 他労働,勤務区分"
			xSql = xSql & "               FROM " & xTable
			xSql = xSql & "              WHERE 年月日 = '" & xKensakuDate & "'"
			xSql = xSql & "                AND (店舗CD <> " & aplngSelTenpoCd
			If aplngSelBusyoCd <> "NOSELECT" Then
				xSql = xSql & "              OR 部署CD <> " & aplngSelBusyoCd
			End If
			xSql = xSql & "                    )"
			xSql = xSql & "              GROUP BY 企業CD,社員CD,勤務区分"
			xSql = xSql & "            ) W_他配置 "		 
			xSql = xSql & "    ON M_社員.企業CD = W_他配置.企業CD"
			xSql = xSql & "   AND M_社員.社員CD = W_他配置.社員CD"
			'JOIN(W_自申請)
			xSql = xSql & "  LEFT JOIN (SELECT 企業CD,社員CD,勤務区分"
			xSql = xSql & "               FROM E_ｼﾌﾄ申請F "
			xSql = xSql & "              WHERE 年月日 = '" & xKensakuDate & "'"
			xSql = xSql & "                AND 店舗CD = " & aplngSelTenpoCd
			If aplngSelBusyoCd <> "NOSELECT" Then
				xSql = xSql & "            AND 部署CD = " & aplngSelBusyoCd
			End If
			xSql = xSql & "              GROUP BY 企業CD,社員CD,勤務区分"
			xSql = xSql & "            ) W_自申請 "		 
			xSql = xSql & "    ON M_社員.企業CD = W_自申請.企業CD"
			xSql = xSql & "   AND M_社員.社員CD = W_自申請.社員CD"
			'JOIN(W_他申請)
			xSql = xSql & "  LEFT JOIN (SELECT 企業CD,社員CD,勤務区分"
			xSql = xSql & "               FROM E_ｼﾌﾄ申請F "
			xSql = xSql & "              WHERE 年月日 = '" & xKensakuDate & "'"
			xSql = xSql & "                AND (店舗CD <> " & aplngSelTenpoCd
			If aplngSelBusyoCd <> "NOSELECT" Then
				xSql = xSql & "              OR 部署CD <> " & aplngSelBusyoCd
			End If
			xSql = xSql & "                    )"
			xSql = xSql & "              GROUP BY 企業CD,社員CD,勤務区分"
			xSql = xSql & "            ) W_他申請 "
			xSql = xSql & "    ON M_社員.企業CD = W_他申請.企業CD"
			xSql = xSql & "   AND M_社員.社員CD = W_他申請.社員CD "
	        xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ "
	        xSql = xSql & "    ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_社員.企業CD "
	        xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " "
        	xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 0 "
        	xSql = xSql & xPtTable
            'M_勤怠基本.部署管理単位：店舗単位の場合のみ
            If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	            xSql = xSql & "  LEFT JOIN M_店舗部署設定 "
	            xSql = xSql & "   ON M_社員.企業CD = M_店舗部署設定.企業CD"
	            xSql = xSql & "  AND (CASE WHEN M_社員.新店舗開始日 <= '" & xKensakuDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)= M_店舗部署設定.店舗CD "
	            xSql = xSql & "  AND (CASE WHEN M_社員.新店舗開始日 <= '" & xKensakuDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END)= M_店舗部署設定.部署CD "
            End If

			'WHERE
			'  ①企業CD = 選択企業CD
			xSql = xSql & " WHERE M_社員.企業CD = " & aplngSelKigyoCd
			'  ②社員CD IN (警告条件の社員CD)
			xSql = xSql & "   AND M_社員.社員CD IN (" & xShainCd & ") "
			xSql = xSql & ") TBL_ｼﾌﾄ "
			xSql = xSql & " LEFT JOIN VM_勤怠基本勤務区分設定 "
			xSql = xSql & "   ON VM_勤怠基本勤務区分設定.企業CD = " & aplngSelKigyoCd
			xSql = xSql & "  AND TBL_ｼﾌﾄ.店舗 = VM_勤怠基本勤務区分設定.店舗CD "
			xSql = xSql & "  AND TBL_ｼﾌﾄ.勤務区分 = VM_勤怠基本勤務区分設定.区分 "

			'ORDER BY
			xSql = xSql & "ORDER BY 社員追加順"
	        If CStr(apintSort) = "0" Then
	            'ｼﾌﾄﾊﾟﾀｰﾝ順
        	    xSql = xSql & "        ,CASE WHEN ｼﾌﾄﾊﾟﾀｰﾝ表示順 = 0 THEN 99999 ELSE ｼﾌﾄﾊﾟﾀｰﾝ表示順 END "
	        ElseIf CStr(apintSort) = "1" Then
				'入力順
				'  自配置⇒自申請⇒(店舗CD)⇒(部署CD)⇒社員区分⇒社員CD
				xSql = xSql & "       , CASE WHEN 自配置勤務区分 IS NOT NULL THEN 0 ELSE 1 END "
				xSql = xSql & "       , CASE WHEN 自申請勤務区分 IS NOT NULL THEN 0 ELSE 1 END "
				If CStr(apintShokuzaiTanni_Tenpo) = "1" And CStr(apintShokuzaiTanni_Busho) = "1" Then
					'所属店舗単位:■店舗 ■部署
					xSql = xSql & "       , CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & xKensakuDate & "' THEN 社員M新店舗CD ELSE 社員M店舗CD END = " & aplngSelTenpoCd & " THEN 0 ELSE 1 END "
                    'M_勤怠基本.部署管理単位：店舗単位の場合のみ 
                    If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	                    xSql = xSql & "        ,ISNULL(部署表示順,9999) "
                    End If					
                    If aplngSelBusyoCd <> "NOSELECT" Then
						'選択部署CDを優先
						xSql = xSql & "        ,CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & xKensakuDate & "' THEN 社員M新部署CD ELSE 社員M部署CD END = " & aplngSelBusyoCd & " THEN 0 ELSE 1 END "
					Else
						'部署CD順
						xSql = xSql & "        ,CASE WHEN 社員M新店舗開始日 <= '" & xKensakuDate & "' THEN 社員M新部署CD ELSE 社員M部署CD END "
					End If
				ElseIf CStr(apintShokuzaiTanni_Tenpo) <> "1" And CStr(apintShokuzaiTanni_Busho) = "1" Then
					'所属店舗単位:□店舗 ■部署
                    'M_勤怠基本.部署管理単位：店舗単位の場合のみ 
                    If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	                    xSql = xSql & "        ,ISNULL(部署表示順,9999) "
                    End If

					If aplngSelBusyoCd <> "NOSELECT" Then
						'選択部署CDを優先
						xSql = xSql & "        ,CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & xKensakuDate & "' THEN 社員M新部署CD ELSE 社員M部署CD END = " & aplngSelBusyoCd & " THEN 0 ELSE 1 END "
					Else
						'部署CD順
						xSql = xSql & "        ,CASE WHEN 社員M新店舗開始日 <= '" & xKensakuDate & "' THEN 社員M新部署CD ELSE 社員M部署CD END "
					End If
				Else
					'所属店舗単位:上記以外
					xSql = xSql & "       , CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & xKensakuDate & "' THEN 社員M新店舗CD ELSE 社員M店舗CD END = " & aplngSelTenpoCd & " THEN 0 ELSE 1 END "
				End If
			Else
				'部署順
                'M_勤怠基本.部署管理単位：店舗単位の場合のみ 
                If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	                xSql = xSql & "        ,ISNULL(部署表示順,9999) "
                End If

				'  部署CD⇒(店舗CD)⇒社員区分⇒社員CD
				If aplngSelBusyoCd <> "NOSELECT" Then
					'選択部署CDを優先
					xSql = xSql & "        ,CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & xKensakuDate & "' THEN 社員M新部署CD ELSE 社員M部署CD END = " & aplngSelBusyoCd & " THEN 0 ELSE 1 END "
				Else
					'部署CD順
					xSql = xSql & "        ,CASE WHEN 社員M新店舗開始日 <= '" & xKensakuDate & "' THEN 社員M新部署CD ELSE 社員M部署CD END "
				End If
				If CStr(apintShokuzaiTanni_Tenpo) = "1" And CStr(apintShokuzaiTanni_Busho) = "1" Then
					'所属店舗単位:■店舗 ■部署
					xSql = xSql & "       , CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & xKensakuDate & "' THEN 社員M新店舗CD ELSE 社員M店舗CD END = " & aplngSelTenpoCd & " THEN 0 ELSE 1 END "
				End If
			End If

			xSql = xSql & "        ,社員M社員区分"
            
			xSql = xSql & "        ,表示用社員CD"
			'検索データの取得
			Select Case cfMkArraySearchData(xSql,aplngDataCnt,apstrTblData,False)
				Case SQL_DATA_NONE,SQL_DATA_DEL
				'データ無し処理
				Case SQL_NG
				'エラー時
					Call csOutputLogTxt(err.number, "afGetData_Alert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
					Call asMakeHtml_Error(99)
					Exit Function
			End Select


			'Ⅲ-2.ﾜｰｸ情報登録
			If Not afInsertWorkTable(xShainCd , xKensakuDate, xTemp, xKensakuDate) Then Exit Function

			'Ⅲ-3.表示順設定
			If Not afUpdateWorkDisplayOrder(xShainCd, xKensakuDate) Then Exit Function

			'Ⅲ-4.人員配置・ｼﾌﾄ申請ﾃﾞｰﾀ取得
			xSql = ""
			xSql = xSql & "SELECT 社員CD,WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD,部署CD,出勤時間,退勤時間,1,勤務区分 "
			xSql = xSql & " FROM (SELECT * FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
			xSql = xSql & "        WHERE 作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & "          AND SESSIONID = '" & apstrSessionId & "'"
			xSql = xSql & "          AND 年月日 = '" & xKensakuDate & "'"
            xSql = xSql & "          AND サーバー名 = '" & cfGetServerName() & "') WE_ｼﾌﾄﾃﾞｰﾀ更新F"
			xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
			xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
			xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
			xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
			xSql = xSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & aplngSelKigyoCd
			xSql = xSql & "   AND 社員CD IN (" & xShainCd & ") "
			xSql = xSql & "   AND 年月日 = '" & xKensakuDate & "' "
			xSql = xSql & "   AND VM_勤怠基本勤務区分設定.種別 = 0 "
			xSql = xSql & " UNION "
			xSql = xSql & "SELECT E_ｼﾌﾄ申請F.社員CD,E_ｼﾌﾄ申請F.店舗CD,E_ｼﾌﾄ申請F.部署CD,E_ｼﾌﾄ申請F.出勤時間,E_ｼﾌﾄ申請F.退勤時間,0,勤務区分 "
			xSql = xSql & "  FROM E_ｼﾌﾄ申請F "
			xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
			xSql = xSql & "    ON E_ｼﾌﾄ申請F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
			xSql = xSql & "   AND E_ｼﾌﾄ申請F.応援元店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
			xSql = xSql & "   AND E_ｼﾌﾄ申請F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
			xSql = xSql & " WHERE E_ｼﾌﾄ申請F.企業CD = " & aplngSelKigyoCd
			xSql = xSql & "   AND E_ｼﾌﾄ申請F.社員CD IN (" & xShainCd & ") "
			xSql = xSql & "   AND E_ｼﾌﾄ申請F.年月日 = '" & xKensakuDate & "' "
			xSql = xSql & "   AND VM_勤怠基本勤務区分設定.種別 = 0 "
			xSql = xSql & " ORDER BY 社員CD "
			'検索データの取得
			Select Case cfMkArraySearchData(xSql,apstrHaichiCnt,apstrHaichiF,False)
				Case SQL_NG
					'エラー時
					Call csOutputLogTxt(err.number, "afGetData_Alert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
					Call asMakeHtml_Error(99)
					Exit Function
			End Select


			'Ⅲ-5.ﾜｰｸﾃﾞｰﾀ取得
			If Not afGetWorkData(xKensakuDate, 0, 0) Then Exit Function
			
			'Ⅲ-6.ﾃﾞｰﾀ配列ｾｯﾄ
	        Call asSetData(0, apstrShiftData, apstrWorkData)

			aplngDataTotalCnt = aplngDataTotalCnt + aplngDataCnt

		End If
		

		'日付をｾｯﾄ
		xKensakuDate = DateAdd("d",1,xKensakuDate)
		xKensakuDate = Format(xKensakuDate,"yyyy/mm/dd")

	Loop

	If xTotalShainCd = "" Then
		'一件もﾃﾞｰﾀが無い場合
		Call asMakeHtml_Error(13)
		Exit Function
	End If


	afGetData_Alert = True

End Function
%>

<%
Function afGetDataShain_Alert(ByVal vDate, ByVal vKensakuShainCd, ByRef rShainCd)
'************************************************************************
'*  関数名　　: Function afGetDataShain_Alert() 
'*  機能概要　: 「警告」検索時社員CD取得
'*  引数　　　: vDate    : 年月日
'*  　　　　　: vKensakuShainCd : 検索対象社員CD
'*  　　　　　: rShainCd : 社員CD(ｶﾝﾏ編集)[返り値]
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22  勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.1.16  勤怠シフト改修５次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xSql
Dim xShiftTime      'シフト開始時間
Dim xCount
Dim xRestArray()    '休憩時間データ
Dim xRestShainCd
Dim xRestTime
Dim xBackShainCd
Dim xBackTime
Dim xIdx
Dim xTableSql
Dim xWhere
Dim xWhere_1
Dim xWhere_2
Dim xShainCdArray()
Const CON_SHAIN = 0 '社員CD
Const CON_DATE  = 1 '年月日
Const CON_IN    = 2 '出勤時間
Const CON_OUT   = 3 '退勤時間
Const CON_FLG   = 4 '当日ﾌﾗｸﾞ

	afGetDataShain_Alert = False

	'Ⅰ.休憩時間の警告に当てはまる社員CDを取得
	'** 休憩時間が入力された場合 **
	xRestShainCd = 0
	If apstrRestTime <> "" Then
		'ｼﾌﾄ開始時間のｾｯﾄ
		xShiftTime = Cstr(apstrKaisiTime) & ":00"
		'休憩がある対象ﾃﾞｰﾀを取得
		xSql = ""
		xSql = xSql & " SELECT 社員CD,年月日"
		xSql = xSql & "       ,CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 出勤時間"
		xSql = xSql & "             ELSE CONVERT(varchar,CONVERT(int,LEFT(出勤時間,2))+24) + RIGHT(出勤時間,3) END AS 出勤時間"
		xSql = xSql & "       ,CASE WHEN 退勤時間 = '00:00' THEN '24:00'"
		xSql = xSql & "             ELSE"
		xSql = xSql & "                  CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 退勤時間"
		xSql = xSql & "                       ELSE CONVERT(varchar,CONVERT(int,LEFT(退勤時間,2))+24) + RIGHT(退勤時間,3) END"
		xSql = xSql & "        END AS 退勤時間"
		xSql = xSql & "       ,CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 0 ELSE 1 END AS 当日ﾌﾗｸﾞ"
		xSql = xSql & "   FROM E_人員配置F "
		xSql = xSql & "  WHERE 年月日 = '" & vDate & "'"
		xSql = xSql & "    AND 店舗CD = " & aplngSelTenpoCd
		If aplngSelBusyoCd <> "NOSELECT" Then
			xSql = xSql & " AND 部署CD = " & aplngSelBusyoCd
		End If
		xSql = xSql & "  ORDER BY 社員CD,年月日,当日ﾌﾗｸﾞ,出勤時間 "
		'検索データの取得
		Select Case cfMkArraySearchData(xSql,xCount,xRestArray,False)
			Case SQL_NG
			'エラー時
				Call csOutputLogTxt(err.number, "afGetDataShain_Alert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asMakeHtml_Error(99)
				Exit Function
			Case SQL_DATA_NONE
			'データ無し
				xRestShainCd = 0
			Case SQL_SUCCESS
			'データ有り
				'初期化
				xRestShainCd = "0"
				xRestTime    = 0
				xBackShainCd = 0
				'社員CDでﾙｰﾌﾟ
				For xIdx = 0 To Ubound(xRestArray,2)
					If Clng(xRestArray(CON_SHAIN,xIdx)) = Clng(xBackShainCd) Then
					'社員CDが同じ
						'休憩時間を求める
						xRestTime = xRestTime + afSetTimeToRestMinute(xBackTime,xRestArray(CON_IN,xIdx))
					Else
						If xIdx <> 0 And Clng(xRestTime) < Clng(apstrRestTime) Then
						'休憩時間が指定した休憩時間未満の場合
							'社員CDをｾｯﾄ
							If xRestShainCd = "0" Then
								xRestShainCd = Cstr(xBackShainCd)
							Else
								xRestShainCd = Cstr(xRestShainCd) & "," & Cstr(xBackShainCd)
							End If
						End If
						xRestTime = 0
					End If
					xBackShainCd = xRestArray(CON_SHAIN,xIdx)
					xBackTime    = xRestArray(CON_OUT,xIdx)
					'最終行
					If xIdx = Ubound(xRestArray,2) And Clng(xRestTime) < Clng(apstrRestTime) Then
					'休憩時間が指定した休憩時間未満の場合
						'ｷｰCDをｾｯﾄ
						If xRestShainCd = "0" Then
							xRestShainCd = Cstr(xBackShainCd)
						Else
							xRestShainCd = Cstr(xRestShainCd) & "," & Cstr(xBackShainCd)
						End If
					End If
				Next
		End Select
	End If


	'Ⅱ.時間指定・労働時間・休憩時間の警告に当てはまる社員CDを取得
	'Ⅱ-1.WHERE文を作成
	xWhere   = ""
	xWhere_1 = ""
	xWhere_2 = ""
	If apstrTimeFrom <> "" Or apstrTimeTo <> "" Then
		'** 時間指定が入力された場合 **
		xWhere_1 = xWhere_1 & " WK_時間指定.企業CD IS NOT NULL "
	End If
	If apstrWorkTimeFrom <> "" Or apstrWorkTimeTo <> "" Then
		'** 労働時間が入力された場合 **
		xWhere_2 = xWhere_2 & " ( WK_労働時間.企業CD IS NOT NULL "
		If apstrRestTime <> "" Then
			'** 休憩時間が入力された場合 **
			xWhere_2 = xWhere_2 & " AND "
			xWhere_2 = xWhere_2 & " WK_休憩時間.企業CD IS NOT NULL "
		End If
		xWhere_2 = xWhere_2 & " ) "
	Else
		If apstrRestTime <> "" Then
			'** 休憩時間が入力された場合 **
			xWhere_2 = xWhere_2 & " WK_休憩時間.企業CD IS NOT NULL "
		End If
	End If
	If xWhere_1 <> "" And xWhere_2 <> "" Then
		'xWhere_1・xWhere_2両方ある場合
		xWhere = "(" & xWhere_1 & " OR " & xWhere_2 & ")"
	Else
		xWhere = xWhere_1 & xWhere_2
	End If

	'Ⅱ-2.E_人員配置FのSQL
	xTableSql = ""
	xTableSql = xTableSql & " ( "
	'①社員[自店舗]
	xTableSql = xTableSql & " SELECT * "
	xTableSql = xTableSql & "   FROM E_人員配置F "
	xTableSql = xTableSql & "  WHERE 企業CD = " & aplngSelKigyoCd
	xTableSql = xTableSql & "    AND 社員CD IN ( "
	xTableSql = xTableSql & "                   SELECT 社員CD "
	xTableSql = xTableSql & "                     FROM M_社員 "
	xTableSql = xTableSql & "                    WHERE M_社員.企業CD = " & aplngSelKigyoCd
	xTableSql = xTableSql & "                      AND CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd
	If aplngSelBusyoCd <> "NOSELECT" Then
	    xTableSql = xTableSql & "                      AND (CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aplngSelBusyoCd
        xTableSql = xTableSql & "                           OR M_社員.応援区分 = 1 )"
	End If
	xTableSql = xTableSql & "                      AND M_社員.社員区分 = 0 "
	xTableSql = xTableSql & "                  ) "
	'②P/A[自店舗・自部署]
	xTableSql = xTableSql & " UNION "
	xTableSql = xTableSql & " SELECT * "
	xTableSql = xTableSql & "   FROM E_人員配置F "
	xTableSql = xTableSql & "  WHERE 企業CD = " & aplngSelKigyoCd
	xTableSql = xTableSql & "    AND 社員CD IN ( "
	xTableSql = xTableSql & "                   SELECT 社員CD "
	xTableSql = xTableSql & "                     FROM M_社員 "
	xTableSql = xTableSql & "                    WHERE M_社員.企業CD = " & aplngSelKigyoCd
	xTableSql = xTableSql & "                      AND CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd
	If aplngSelBusyoCd <> "NOSELECT" Then
	    xTableSql = xTableSql & "                      AND CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aplngSelBusyoCd
	End If
	xTableSql = xTableSql & "                      AND M_社員.社員区分 <> 0 "
	xTableSql = xTableSql & "                  ) "
	'③応援従業員[他店舗・他部署]
	xTableSql = xTableSql & " UNION "
	xTableSql = xTableSql & " SELECT * "
	xTableSql = xTableSql & "   FROM E_人員配置F "
	xTableSql = xTableSql & "  WHERE 企業CD = " & aplngSelKigyoCd
	xTableSql = xTableSql & "    AND 社員CD IN ( "
	xTableSql = xTableSql & "                   SELECT 社員CD "
	xTableSql = xTableSql & "                     FROM M_社員 "
	xTableSql = xTableSql & "                    WHERE M_社員.企業CD = " & aplngSelKigyoCd
	xTableSql = xTableSql & "                      AND NOT (    CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd
	If aplngSelBusyoCd <> "NOSELECT" Then
	    xTableSql = xTableSql & "                               AND CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aplngSelBusyoCd
	End If
	xTableSql = xTableSql & "                              ) "
	xTableSql = xTableSql & "                      AND M_社員.応援区分 = 1 "
	xTableSql = xTableSql & "                  ) "
	xTableSql = xTableSql & "    AND 店舗CD = " & aplngSelTenpoCd
	If aplngSelBusyoCd <> "NOSELECT" Then
	xTableSql = xTableSql & "    AND 部署CD = " & aplngSelBusyoCd
	End If
	xTableSql = xTableSql & " ) E_人員配置F "

	'Ⅱ-3.データ取得SQL
	xSql = ""
	xSql = xSql & "SELECT M_社員.社員CD"
	'FROM
	xSql = xSql & "  FROM M_社員"
	'JOIN(WK_時間指定)
	xSql = xSql & "  LEFT JOIN "
	If apstrTimeFrom <> "" Or apstrTimeTo <> "" Then
		'** 時間指定が入力された場合 **
		xShiftTime = Cstr(apstrKaisiTime) & ":00"
		xSql = xSql & "     ( SELECT 企業CD,社員CD,年月日 "
		xSql = xSql & "         FROM " & xTableSql
		xSql = xSql & "        WHERE 年月日 = '" & vDate & "'"
		If apstrTimeFrom <> "" Then
			'Fromが入力されている場合
			xSql = xSql & "      AND (CASE WHEN '" & apstrTimeFrom & "' >= '00:00' AND '" & apstrTimeFrom & "' < '" & xShiftTime & "'"
			xSql = xSql & "                THEN '" & Cstr(CLng(Left(apstrTimeFrom,2)) + 24) & ":" & Right(apstrTimeFrom,2) & "'"
			xSql = xSql & "                ELSE '" & apstrTimeFrom & "'"
			xSql = xSql & "           END <= CASE WHEN 出勤時間 >= '00:00' AND 出勤時間 < '" & xShiftTime & "'"
			xSql = xSql & "                       THEN CONVERT(varchar ,LEFT(出勤時間,2)*1 + 24) + ':' + RIGHT(出勤時間,2) "
			xSql = xSql & "                       ELSE 出勤時間 "
			xSql = xSql & "                  END "
			xSql = xSql & "       OR CASE WHEN '" & apstrTimeFrom & "' >= '00:00' AND '" & apstrTimeFrom & "' < '" & xShiftTime & "'"
			xSql = xSql & "               THEN '" & Cstr(CLng(Left(apstrTimeFrom,2)) + 24) & ":" & Right(apstrTimeFrom,2) & "'"
			xSql = xSql & "               ELSE '" & apstrTimeFrom & "'"
			xSql = xSql & "          END < CASE WHEN 退勤時間 >= '00:00' AND 退勤時間 <= '" & xShiftTime & "'"
			xSql = xSql & "                     THEN CONVERT(varchar ,LEFT(退勤時間,2)*1 + 24) + ':' + RIGHT(退勤時間,2) "
			xSql = xSql & "                     ELSE 退勤時間 "
			xSql = xSql & "                END "
			xSql = xSql & "          ) "
		End If
		If apstrTimeTo <> "" Then
			'Toが入力されている場合
			xSql = xSql & "      AND (CASE WHEN 退勤時間 >= '00:00' AND 退勤時間 <= '" & xShiftTime & "'"
			xSql = xSql & "                THEN CONVERT(varchar ,LEFT(退勤時間,2)*1 + 24) + ':' + RIGHT(退勤時間,2) "
			xSql = xSql & "                ELSE 退勤時間 "
			xSql = xSql & "           END <= CASE WHEN '" & apstrTimeTo & "' >= '00:00' AND '" & apstrTimeTo & "' <= '" & xShiftTime & "'"
			xSql = xSql & "                      THEN '" & Cstr(CLng(Left(apstrTimeTo,2)) + 24) & ":" & Right(apstrTimeTo,2) & "'"
			xSql = xSql & "                      ELSE '" & apstrTimeTo & "'"
			xSql = xSql & "                 END "
			xSql = xSql & "       OR CASE WHEN 出勤時間 >= '00:00' AND 出勤時間 < '" & xShiftTime & "'"
			xSql = xSql & "               THEN CONVERT(varchar ,LEFT(出勤時間,2)*1 + 24) + ':' + RIGHT(出勤時間,2) "
			xSql = xSql & "               ELSE 出勤時間 "
			xSql = xSql & "          END < CASE WHEN '" & apstrTimeTo & "' >= '00:00' AND '" & apstrTimeTo & "' <= '" & xShiftTime & "'"
			xSql = xSql & "                     THEN '" & Cstr(CLng(Left(apstrTimeTo,2)) + 24) & ":" & Right(apstrTimeTo,2) & "'"
			xSql = xSql & "                     ELSE '" & apstrTimeTo & "'"
			xSql = xSql & "                END "
			xSql = xSql & "         ) "
		End If
	Else
		'** 時間指定が入力されない場合 **
		xSql = xSql & "     ( SELECT TOP(1) 0 AS 企業CD, 0 AS 社員CD, '' AS 年月日 "
		xSql = xSql & "         FROM " & xTableSql
	End If
	xSql = xSql & "     ) WK_時間指定 "
	xSql = xSql & "    ON M_社員.企業CD = WK_時間指定.企業CD"
	xSql = xSql & "   AND M_社員.社員CD = WK_時間指定.社員CD"
	'JOIN(WK_労働時間)
	xSql = xSql & "  LEFT JOIN "
	If apstrWorkTimeFrom <> "" Or apstrWorkTimeTo <> "" Then
		'** 労働時間が入力された場合 **
		'** ※労働時間は、検索部の店舗・部署を見るようにする※ **
		xSql = xSql & "     ( SELECT 企業CD,社員CD,年月日 "
		xSql = xSql & "         FROM E_人員配置F "
		xSql = xSql & "        WHERE 企業CD = " & aplngSelKigyoCd
		xSql = xSql & "          AND 社員CD IN (SELECT 社員CD"
		xSql = xSql & "                           FROM " & xTableSql
		xSql = xSql & "                          WHERE E_人員配置F.企業CD = " & aplngSelKigyoCd
		xSql = xSql & "                            AND 年月日 = '" & vDate & "'"
		xSql = xSql & "                          GROUP BY 社員CD "
		xSql = xSql & "                         HAVING "
		If apstrWorkTimeFrom <> "" Then
			xSql = xSql & "                            SUM(労働時間) > " & apstrWorkTimeFrom
			If apstrWorkTimeTo <> "" Then
				xSql = xSql & "                    AND SUM(労働時間) <= " & apstrWorkTimeTo
			End If
		Else
			xSql = xSql & "                            SUM(労働時間) <= " & apstrWorkTimeTo
		End If
		xSql = xSql & "                        ) "
	Else
		'** 労働時間が入力されない場合 **
		xSql = xSql & "     ( SELECT TOP(1) 0 AS 企業CD, 0 AS 社員CD, '' AS 年月日 "
		xSql = xSql & "         FROM " & xTableSql
	End If
	xSql = xSql & "     ) WK_労働時間 "
	xSql = xSql & "    ON M_社員.企業CD = WK_労働時間.企業CD"
	xSql = xSql & "   AND M_社員.社員CD = WK_労働時間.社員CD"
	'JOIN(WK_休憩時間)
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "     ( SELECT 企業CD,社員CD,年月日 "
	xSql = xSql & "         FROM " & xTableSql
	xSql = xSql & "        WHERE 企業CD = " & aplngSelKigyoCd
	xSql = xSql & "          AND 社員CD IN (" & xRestShainCd & ") "
	xSql = xSql & "     ) WK_休憩時間 "
	xSql = xSql & "    ON M_社員.企業CD = WK_休憩時間.企業CD"
	xSql = xSql & "   AND M_社員.社員CD = WK_休憩時間.社員CD"
	'WHERE
	'  ①企業CD = 選択企業CD
	xSql = xSql & " WHERE M_社員.企業CD = " & aplngSelKigyoCd
	'  ②社員CD = 検索部の社員CD
	If vKensakuShainCd <> "" Then
		xSql = xSql & "   AND M_社員.社員CD = " & vKensakuShainCd & " "
	End If
	'  ③検索部の年月日From <= 入社年月日
	'    退社年月日 <= 検索部の年月日To
	xSql = xSql & "   AND 入社年月日 <= '" & vDate & "'"
	xSql = xSql & "   AND 退社年月日 >= '" & vDate & "' "
	'  ④管理区分 = 検索部の管理区分
	If IsArray(apstrKanriKubun) = True Then
		For xIdx = 0 To Ubound(apstrKanriKubun)
			xSql = xSql & "   AND (管理区分  = " & Trim(apstrKanriKubun(xIdx))
			xSql = xSql & "       OR 管理区分2 = " & Trim(apstrKanriKubun(xIdx))
			xSql = xSql & "       OR 管理区分3 = " & Trim(apstrKanriKubun(xIdx)) & ")"
		Next
	End If
	'  ⑤年齢
	If CStr(apstrBirthDay) <> "3" Then
		'18歳未満・18歳以上の場合
		xSql = xSql & "  AND CASE WHEN M_社員.生年月日 = '9999/99/99' THEN 0"
		xSql = xSql & "           ELSE CASE WHEN CONVERT(VARCHAR,DATEADD(year,18,M_社員.生年月日),111) <= '" & vDate & "' THEN 2"
		xSql = xSql & "                     ELSE 1 "
		xSql = xSql & "                END"
		xSql = xSql & "      END = " & CLng(apstrBirthDay)
	End If
	'  ⑥警告条件
	xSql = xSql & " AND " & xWhere
	'GROUP BY
	xSql = xSql & " GROUP BY M_社員.社員CD "
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCount,xShainCdArray,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetDataShain_Alert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		Case SQL_DATA_NONE
		'データ無し
			rShainCd = ""
		Case SQL_SUCCESS
		'データ有り
			'◆◆検索社員◆◆
			For xIdx = 0 To xCount - 1
				If xIdx = 0 Then
					rShainCd = xShainCdArray(0,xIdx)
				Else
					rShainCd = rShainCd & "," & xShainCdArray(0,xIdx)
				End If
			Next
	End Select

	afGetDataShain_Alert = True

End Function
%>

<%
Function afInsertWorkTable(vShainCd , vDate, vYobi, vDate2)
'************************************************************************
'*  関数名　　: Function afInsertWorkTable() 
'*  機能概要　: ﾜｰｸ登録処理
'*  引数　　　: vShainCd : 社員CD(ｶﾝﾏ区切り)
'*  　　　　　: vDate    : 年月日
'*  　　　　　: vYobi    : 0:日～6:土 7:祝祭日
'*  　　　　　: vDate2   : 年月日(複写元・先の比較用)
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount
Dim xTable
Dim xShiftTime
Dim xRestArray()
Dim xRestShainCd
Dim xRestTime
Dim xIdx
Dim xBackShainCd
Dim xBackTime
Dim xCopyFromFlg    'True:シフトを作成or複写で複写元を表示　False:複写先

Const CON_SHAIN = 0
Const CON_DATE  = 1
Const CON_IN    = 2
Const CON_OUT   = 3
Const CON_FLG   = 4

On Error Resume Next

	afInsertWorkTable = False
	
	'引数の年月日を比較
	If CLng(apintKensakuJouken) = 1 or vDate = vDate2 Then
	    '一致すれば複写元データor複写処理以外
	    xCopyFromFlg = True
	Else
	    '一致しなければ複写先データ
	    xCopyFromFlg = False
	End If

	If CStr(apintPhase) = "" Then
		'初期作成時
		'ﾜｰｸ削除処理
		xSql = ""
		xSql = xSql & "DELETE FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "  WHERE 作成日時  = '" & apstrCreateDate & "'"
		xSql = xSql & "    AND SESSIONID = '" & apstrSessionId & "'"
        xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"

	    If CLng(apintKensakuJouken) = 2 Then
	        '複写時かつ複写元・先データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写
	        xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
	    End If

		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		End If
	End If

	'ﾜｰｸ登録処理
	If CStr(apintPhase) = "" Then
		'初期検索時はE_人員配置Fから取得
		xTable = "E_人員配置F"
	ElseIf CStr(apintPhase) = "1" Then
		'再計算の場合はWE_ｼﾌﾄﾃﾞｰﾀ更新Fから取得
		xTable = "(SELECT * FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xTable = xTable & " WHERE 作成日時 = '" & apstrCreateDate & "'"
		xTable = xTable & "   AND SESSIONID = '" & apstrSessionId & "'"
        xTable = xTable & "   AND サーバー名 = '" & cfGetServerName() & "') E_人員配置F"
	Else
		'『年月日⇔従業員』切替処理の場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F・E_人員配置Fから取得
		xTable = "(SELECT 企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,出勤時間,退勤時間,労働時間,人件費 "
		xTable = xTable & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xTable = xTable & " WHERE 作成日時 = '" & apstrCreateDate & "'"
		xTable = xTable & "   AND SESSIONID = '" & apstrSessionId & "'"
        xTable = xTable & "   AND サーバー名 = '" & cfGetServerName() & "'"
		xTable = xTable & "   AND 年月日 = '" & vDate & "' "
		xTable = xTable & " UNION "
		xTable = xTable & " SELECT 企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,出勤時間,退勤時間,労働時間,人件費 "
		xTable = xTable & "  FROM E_人員配置F "
		xTable = xTable & " WHERE 企業CD = " & aplngSelKigyoCd
		xTable = xTable & "   AND 社員CD IN (" & vShainCd & ") "
		xTable = xTable & "   AND 社員CD NOT IN (SELECT 社員CD FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
		xTable = xTable & "                       WHERE 作成日時 = '" & apstrCreateDate & "'"
		xTable = xTable & "                         AND SESSIONID = '" & apstrSessionId & "'"
        xTable = xTable & "                         AND サーバー名 = '" & cfGetServerName() & "'"
		xTable = xTable & "                         AND 年月日 = '" & vDate & "'"
		xTable = xTable & "                       GROUP BY 社員CD) "
		xTable = xTable & "   AND 年月日 = '" & vDate & "'"
		xTable = xTable & ") E_人員配置F "
	End If
	xSql = "INSERT INTO WE_ｼﾌﾄﾃﾞｰﾀ更新F("
	xSql = xSql & " 作成日時 "
	xSql = xSql & ",SESSIONID "
	xSql = xSql & ",サーバー名 "
	xSql = xSql & ",企業CD "
	xSql = xSql & ",社員CD "
	xSql = xSql & ",年月日 "
	xSql = xSql & ",店舗CD "
	xSql = xSql & ",部署CD "
	xSql = xSql & ",勤務区分 "
	xSql = xSql & ",出勤時間 "
	xSql = xSql & ",退勤時間 "
	xSql = xSql & ",労働時間 "
	xSql = xSql & ",人件費 "
	xSql = xSql & ",所属店舗CD "
	xSql = xSql & ",所属店舗名称 "
	xSql = xSql & ",所属部署CD "
	xSql = xSql & ",所属部署名称 "
	xSql = xSql & ",社員区分 "
	xSql = xSql & ",氏名 "
	xSql = xSql & ",生年月日ﾌﾗｸﾞ "
	xSql = xSql & ",ﾗﾝｸ "
	xSql = xSql & ",評価 "
	xSql = xSql & ",管理区分名称1 "
	xSql = xSql & ",管理区分名称2 "
	xSql = xSql & ",管理区分名称3 "
	xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝ略称 "
	xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝCD "
	xSql = xSql & ",ｺﾒﾝﾄ "
	xSql = xSql & ",ｺﾒﾝﾄﾌﾗｸﾞ "
	xSql = xSql & ",ｼﾌﾄ順 "
	xSql = xSql & ",時間指定ﾌﾗｸﾞ "
	xSql = xSql & ",労働時間ﾌﾗｸﾞ "
	xSql = xSql & ",休憩時間ﾌﾗｸﾞ "
	xSql = xSql & ",社員追加順 "
	xSql = xSql & ",表示順 "
	xSql = xSql & ",対象ﾌﾗｸﾞ "
	If xCopyFromFlg = False Then
	    xSql = xSql & ",複写元年月日 "
	    xSql = xSql & ",複写ﾌﾗｸﾞ "
	End If
    xSql = xSql & ",表示用社員CD "
	xSql = xSql & ")"
	xSql = xSql & " SELECT"
	xSql = xSql & "'"  & apstrCreateDate & "'"
	xSql = xSql & ",'" & apstrSessionId & "'"
	xSql = xSql & ",'" & cfGetServerName() & "'"
	xSql = xSql & ","  & aplngSelKigyoCd
	xSql = xSql & ",M_社員.社員CD"
	xSql = xSql & ",'" & vDate & "'"
	xSql = xSql & ",ISNULL(E_人員配置F.店舗CD," & aplngSelTenpoCd & ") AS 店舗CD"
	If aplngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & ",ISNULL(E_人員配置F.部署CD," & aplngSelBusyoCd & ") AS 部署CD"
	Else
		xSql = xSql & ",ISNULL(E_人員配置F.部署CD,CASE WHEN 新店舗開始日 <= '" & vDate & "'"
		xSql = xSql & "                                THEN M_社員.新部署CD ELSE M_社員.部署CD END) AS 部署CD"
	End If
	xSql = xSql & ",ISNULL(E_人員配置F.勤務区分,2) AS 勤務区分"
	xSql = xSql & ",ISNULL(E_人員配置F.出勤時間,'') AS 出勤時間"
	xSql = xSql & ",ISNULL(E_人員配置F.退勤時間,'') AS 退勤時間"
	xSql = xSql & ",E_人員配置F.労働時間 AS 労働時間"
	xSql = xSql & ",E_人員配置F.人件費 AS 人件費"
	xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 所属店舗CD"
	xSql = xSql & ",M_店舗.店舗名称"
	xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 所属部署CD"
	xSql = xSql & ",M_部署.部署名称"
	xSql = xSql & ",M_社員.社員区分"
	xSql = xSql & ",M_社員.氏名"
	xSql = xSql & ", CASE WHEN M_社員.生年月日 = '9999/99/99' THEN 0"
	xSql = xSql & "       ELSE CASE WHEN CONVERT(VARCHAR,DATEADD(year,18,M_社員.生年月日),111) <= '" & vDate & "' THEN 2"
	xSql = xSql & "                 ELSE 1 "
	xSql = xSql & "            END"
	xSql = xSql & "  END AS 生年月日ﾌﾗｸﾞ "
	xSql = xSql & ",M_社員.ｼﾌﾄ用ﾗﾝｸ "
	xSql = xSql & ",ISNULL(M_社員.評価,'') AS 評価 "
	xSql = xSql & ",ISNULL(WK_管理区分_1.管理区分名称,'') AS 管理区分名称1 "
	xSql = xSql & ",ISNULL(WK_管理区分_2.管理区分名称,'') AS 管理区分名称2 "
	xSql = xSql & ",ISNULL(WK_管理区分_3.管理区分名称,'') AS 管理区分名称3 "
	xSql = xSql & ",CASE WHEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD IS NULL "
	xSql = xSql & "     THEN '' "
	xSql = xSql & "     ELSE "
	xSql = xSql & "         CASE WHEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & vYobi & " <> 0  "
	xSql = xSql & "             THEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 "
	xSql = xSql & "             ELSE '' "
	xSql = xSql & "             END "
	xSql = xSql & "     END AS ﾊﾟﾀｰﾝ略称 "
	xSql = xSql & ",CASE WHEN CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = '" & aplngSelTenpoCd & "' "
    If aplngSelBusyoCd <> "NOSELECT" Then
    	xSql = xSql & "       AND CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = '" & aplngSelBusyoCd & "' "
    End If
	xSql = xSql & "    THEN CASE WHEN ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.ﾊﾟﾀｰﾝCD IS NULL THEN 0 ELSE ISNULL(E_勤怠F.ｼﾌﾄﾊﾟﾀｰﾝCD, 0) END "
	xSql = xSql & "    ELSE CASE WHEN ｼﾌﾄﾊﾟﾀｰﾝ_応援.ﾊﾟﾀｰﾝCD IS NULL THEN 0 ELSE ISNULL(E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD, 0) END END AS ｼﾌﾄﾊﾟﾀｰﾝCD "
	xSql = xSql & ",ISNULL(E_ｼﾌﾄ申請F.理由,'') AS 理由 "
	xSql = xSql & ",CASE WHEN ISNULL(E_ｼﾌﾄ申請F.理由,'') <> '' OR E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD IS NOT NULL THEN 1"
	xSql = xSql & "      ELSE 0 END AS ｺﾒﾝﾄﾌﾗｸﾞ "
	xSql = xSql & ",ROW_NUMBER() OVER (PARTITION BY M_社員.企業CD,M_社員.社員CD,E_人員配置F.年月日"
	xSql = xSql & "                    ORDER BY M_社員.企業CD,M_社員.社員CD,E_人員配置F.年月日,E_人員配置F.出勤時間) AS ｼﾌﾄ順 "
	xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ "
	xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ "
	xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ "
	xSql = xSql & ",0 AS 社員追加順 "
	xSql = xSql & ",0 AS 表示順 "
	xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ "
	If xCopyFromFlg = False Then
	    '複写先の場合
	    xSql = xSql & ",'"  & vDate2 & "' AS 複写元年月日"
	    xSql = xSql & ",1 AS 複写ﾌﾗｸﾞ "
	End If
    xSql = xSql & ",M_社員.表示用社員CD"
	xSql = xSql & "  FROM M_社員"
	xSql = xSql & "  LEFT JOIN " & xTable
	xSql = xSql & "    ON M_社員.企業CD = E_人員配置F.企業CD"
	xSql = xSql & "   AND M_社員.社員CD = E_人員配置F.社員CD"
	xSql = xSql & "   AND E_人員配置F.年月日 = '" & vDate & "'"
	If CLng(apintKensakuJouken) = 2 and xCopyFromFlg = True Then
	    '複写元の場合、自店舗・自部署データのみ取得
	    xSql = xSql & "   AND E_人員配置F.店舗CD = " & aplngSelTenpoCd
	    If aplngSelBusyoCd <> "NOSELECT" Then
		    xSql = xSql & "   AND  E_人員配置F.部署CD = " & aplngSelBusyoCd
        Else
        	xSql = xSql & "   AND E_人員配置F.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END"
	    End If
	End If
	xSql = xSql & "   AND ISNULL(E_人員配置F.勤務区分,2) <> 2 "
	xSql = xSql & "  LEFT JOIN M_店舗"
	xSql = xSql & "    ON M_店舗.企業CD = M_社員.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END"
	xSql = xSql & "  LEFT JOIN M_部署"
	xSql = xSql & "    ON M_部署.企業CD = M_社員.企業CD"
	xSql = xSql & "   AND M_部署.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END"
	xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_1"
	xSql = xSql & "    ON WK_管理区分_1.企業CD = M_社員.企業CD"
	xSql = xSql & "   AND WK_管理区分_1.管理区分CD = M_社員.管理区分"
	xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_2"
	xSql = xSql & "    ON WK_管理区分_2.企業CD = M_社員.企業CD"
	xSql = xSql & "   AND WK_管理区分_2.管理区分CD = M_社員.管理区分2"
	xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_3"
	xSql = xSql & "    ON WK_管理区分_3.企業CD = M_社員.企業CD"
	xSql = xSql & "   AND WK_管理区分_3.管理区分CD = M_社員.管理区分3"
	xSql = xSql & "  LEFT JOIN (SELECT 企業CD,社員CD,年月日,MAX(理由) AS 理由 "
	xSql = xSql & "               FROM E_ｼﾌﾄ申請F "
	xSql = xSql & "              GROUP BY 企業CD,社員CD,年月日 "
	xSql = xSql & "            ) E_ｼﾌﾄ申請F "
	xSql = xSql & "    ON E_ｼﾌﾄ申請F.企業CD = M_社員.企業CD"
	xSql = xSql & "   AND E_ｼﾌﾄ申請F.社員CD = M_社員.社員CD"
	xSql = xSql & "   AND E_ｼﾌﾄ申請F.年月日 = '" & vDate & "'"
	xSql = xSql & "  LEFT JOIN (SELECT 企業CD, 社員CD "
	xSql = xSql & "               FROM E_ｼﾌﾄ申請ｺﾒﾝﾄF "
	xSql = xSql & "              WHERE 指定範囲開始日 <= '" & vDate & "'"
	xSql = xSql & "                AND 指定範囲終了日 >= '" & vDate & "'"
	xSql = xSql & "              GROUP BY 企業CD, 社員CD "
	xSql = xSql & "            )E_ｼﾌﾄ申請ｺﾒﾝﾄF  "
	xSql = xSql & "    ON E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD = M_社員.企業CD"
	xSql = xSql & "   AND E_ｼﾌﾄ申請ｺﾒﾝﾄF.社員CD = M_社員.社員CD"
	xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ "
	xSql = xSql & "    ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_社員.企業CD"
	xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & vYobi
	xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 0"
	xSql = xSql & "  LEFT JOIN E_勤怠F "
	xSql = xSql & "    ON E_勤怠F.企業CD = M_社員.企業CD"
	xSql = xSql & "   AND E_勤怠F.社員CD = M_社員.社員CD"
	xSql = xSql & "   AND E_勤怠F.店舗CD = CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END"
	xSql = xSql & "   AND E_勤怠F.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END"
	xSql = xSql & "   AND E_勤怠F.年月日 = '" & vDate & "'"
	xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ AS ｼﾌﾄﾊﾟﾀｰﾝ_勤怠"
	xSql = xSql & "    ON ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.企業CD =E_勤怠F.企業CD"
	xSql = xSql & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.ﾊﾟﾀｰﾝCD = E_勤怠F.ｼﾌﾄﾊﾟﾀｰﾝCD"
	xSql = xSql & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示制御区分 = 0"
	xSql = xSql & "  LEFT JOIN (SELECT E_応援F.企業CD, E_応援F.社員CD, E_応援F.年月日, E_応援F.店舗CD, E_応援F.部署CD, E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD "
	xSql = xSql & "               FROM E_応援F "
	xSql = xSql & "             LEFT JOIN M_社員 "
	xSql = xSql & "               ON E_応援F.企業CD = M_社員.企業CD "
	xSql = xSql & "              AND E_応援F.社員CD = M_社員.社員CD "
	xSql = xSql & "              WHERE E_応援F.企業CD = " & aplngSelKigyoCd
	xSql = xSql & "                AND E_応援F.社員CD IN (" & vShainCd & ")"
	xSql = xSql & "                AND E_応援F.年月日 = '" & vDate & "'"
	xSql = xSql & "                AND E_応援F.店舗CD = " & aplngSelTenpoCd
    If aplngSelBusyoCd <> "NOSELECT" Then
	    xSql = xSql & "                AND E_応援F.部署CD = " & aplngSelBusyoCd
    Else
        xSql = xSql & "                AND E_応援F.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END"
    End If
	xSql = xSql & "              GROUP BY E_応援F.企業CD, E_応援F.社員CD, E_応援F.年月日, E_応援F.店舗CD, E_応援F.部署CD, E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD "
	xSql = xSql & "             ) E_応援F "
	xSql = xSql & "    ON E_応援F.企業CD = E_人員配置F.企業CD"
	xSql = xSql & "   AND E_応援F.社員CD = E_人員配置F.社員CD"
	xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ AS ｼﾌﾄﾊﾟﾀｰﾝ_応援"
	xSql = xSql & "    ON ｼﾌﾄﾊﾟﾀｰﾝ_応援.企業CD =E_応援F.企業CD"
	xSql = xSql & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_応援.ﾊﾟﾀｰﾝCD = E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD"
	xSql = xSql & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_応援.表示制御区分 = 0"
	'WHERE
	xSql = xSql & " WHERE M_社員.企業CD = " & aplngSelKigyoCd
	xSql = xSql & "   AND M_社員.社員CD IN (" & vShainCd & ")"
	If CStr(apintPhase) <> "" Then
		xSql = xSql & "   AND M_社員.社員CD NOT IN (SELECT 社員CD FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "                              WHERE 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "                                AND SESSIONID = '" & apstrSessionId & "'"
        xSql = xSql & "                                AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "                                AND 年月日 = '" & vDate & "'"
		xSql = xSql & "                              GROUP BY 社員CD)"
	End If

    If CLng(apintKensakuJouken) = 2 Then
        '複写時かつ複写元・先データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写
        xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
    End If

	'SQL実行
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeHtml_Error(99)
		Exit Function
	End If

	If CStr(apintPhase) = "3" Then
		''『年月日⇔従業員』切替処理の場合、社員追加順を更新
		xSql = ""
		xSql = xSql & " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F "
		xSql = xSql & "    SET WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員追加順 = WE_追加順.追加順 "
		xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
		xSql = xSql & "  INNER JOIN ( SELECT 企業CD,社員CD,MAX(社員追加順) AS 追加順 "
		xSql = xSql & "                 FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
		xSql = xSql & "                WHERE 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "                  AND SESSIONID = '" & apstrSessionId & "'"
        xSql = xSql & "                  AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "                GROUP BY 企業CD,社員CD "
		xSql = xSql & "             ) WE_追加順 "
		xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = WE_追加順.企業CD "
		xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = WE_追加順.社員CD "
		xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionId & "'"
        xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		End If
	End If

	'◆◆◆◆警告条件情報のﾌﾗｸﾞを立てる◆◆◆◆
	'** 時間指定が入力された場合 **
	If apstrTimeFrom <> "" Or apstrTimeTo <> "" Then
		xShiftTime = Cstr(apstrKaisiTime) & ":00"
		xSql = ""
		xSql = xSql & " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "    SET 時間指定ﾌﾗｸﾞ = 1"
		xSql = xSql & "  WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "    AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"
		xSql = xSql & "    AND ISNULL(勤務区分,2) <> 2 "
		If apstrTimeFrom <> "" Then
			'Fromが入力されている場合
			xSql = xSql & "    AND (CASE WHEN '" & apstrTimeFrom & "' >= '00:00' AND '" & apstrTimeFrom & "' < '" & xShiftTime & "'"
			xSql = xSql & "              THEN '" & Cstr(CLng(Left(apstrTimeFrom,2)) + 24) & ":" & Right(apstrTimeFrom,2) & "'"
			xSql = xSql & "              ELSE '" & apstrTimeFrom & "'"
			xSql = xSql & "         END <= CASE WHEN 出勤時間 >= '00:00' AND 出勤時間 < '" & xShiftTime & "'"
			xSql = xSql & "                     THEN CONVERT(varchar ,LEFT(出勤時間,2)*1 + 24) + ':' + RIGHT(出勤時間,2)"
			xSql = xSql & "                     ELSE 出勤時間"
			xSql = xSql & "                END"
			xSql = xSql & "      OR CASE WHEN '" & apstrTimeFrom & "' >= '00:00' AND '" & apstrTimeFrom & "' < '" & xShiftTime & "'"
			xSql = xSql & "              THEN '" & Cstr(CLng(Left(apstrTimeFrom,2)) + 24) & ":" & Right(apstrTimeFrom,2) & "'"
			xSql = xSql & "              ELSE '" & apstrTimeFrom & "'"
			xSql = xSql & "         END < CASE WHEN 退勤時間 >= '00:00' AND 退勤時間 <= '" & xShiftTime & "'"
			xSql = xSql & "                    THEN CONVERT(varchar ,LEFT(退勤時間,2)*1 + 24) + ':' + RIGHT(退勤時間,2)"
			xSql = xSql & "                    ELSE 退勤時間"
			xSql = xSql & "               END"
			xSql = xSql & "        )"
		End If
		If apstrTimeTo <> "" Then
			'Toが入力されている場合
			xSql = xSql & "    AND (CASE WHEN 退勤時間 >= '00:00' AND 退勤時間 <= '" & xShiftTime & "'"
			xSql = xSql & "              THEN CONVERT(varchar ,LEFT(退勤時間,2)*1 + 24) + ':' + RIGHT(退勤時間,2)"
			xSql = xSql & "              ELSE 退勤時間"
			xSql = xSql & "         END <= CASE WHEN '" & apstrTimeTo & "' >= '00:00' AND '" & apstrTimeTo & "' <= '" & xShiftTime & "'"
			xSql = xSql & "                    THEN '" & Cstr(CLng(Left(apstrTimeTo,2)) + 24) & ":" & Right(apstrTimeTo,2) & "'"
			xSql = xSql & "                    ELSE '" & apstrTimeTo & "'"
			xSql = xSql & "               END"
			xSql = xSql & "      OR CASE WHEN 出勤時間 >= '00:00' AND 出勤時間 < '" & xShiftTime & "'"
			xSql = xSql & "              THEN CONVERT(varchar ,LEFT(出勤時間,2)*1 + 24) + ':' + RIGHT(出勤時間,2)"
			xSql = xSql & "              ELSE 出勤時間"
			xSql = xSql & "         END < CASE WHEN '" & apstrTimeTo & "' >= '00:00' AND '" & apstrTimeTo & "' <= '" & xShiftTime & "'"
			xSql = xSql & "                     THEN '" & Cstr(CLng(Left(apstrTimeTo,2)) + 24) & ":" & Right(apstrTimeTo,2) & "'"
			xSql = xSql & "                     ELSE '" & apstrTimeTo & "'"
			xSql = xSql & "                END"
			xSql = xSql & "        )"
		End If

        If CLng(apintKensakuJouken) = 2 Then
            '複写時かつ複写元・先データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写
            xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
        End If

		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		End If
	End If
	
	'** 労働時間が入力された場合 **
	'** ※労働時間は、検索部の店舗・部署を見るようにする※ **
	If apstrWorkTimeFrom <> "" Or apstrWorkTimeTo <> "" Then
		xSql = ""
		xSql = xSql & " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "    SET 労働時間ﾌﾗｸﾞ = 1"
		xSql = xSql & "  WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "    AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"
		xSql = xSql & "    AND 社員CD IN (SELECT 社員CD"
		xSql = xSql & "                     FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "                    WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "                      AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "                      AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "                      AND 年月日 = '" & vDate & "'"
		xSql = xSql & "                      AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & aplngSelKigyoCd
		xSql = xSql & "                    GROUP BY 社員CD"
		xSql = xSql & "                   HAVING"
		If apstrWorkTimeFrom <> "" Then
			xSql = xSql & "                          SUM(労働時間) > " & apstrWorkTimeFrom
			If apstrWorkTimeTo <> "" Then
				xSql = xSql & "                      AND SUM(労働時間) <= " & apstrWorkTimeTo
			End If
		Else
			xSql = xSql & "                          SUM(労働時間) <= " & apstrWorkTimeTo
		End If
		xSql = xSql & "                  )"

        If CLng(apintKensakuJouken) = 2 Then
            '複写時かつ複写元・先データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写
            xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
        End If

		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		End If
	End If
	
	'** 休憩時間が入力された場合 **
	If apstrRestTime <> "" Then
		'ｼﾌﾄ開始時間のｾｯﾄ
		xShiftTime = Cstr(apstrKaisiTime) & ":00"
		'休憩がある対象ﾃﾞｰﾀを取得
		xSql = ""
		xSql = xSql & " SELECT 社員CD,年月日"
		xSql = xSql & "       ,CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 出勤時間"
		xSql = xSql & "             ELSE CONVERT(varchar,CONVERT(int,LEFT(出勤時間,2))+24) + RIGHT(出勤時間,3) END AS 出勤時間"
		xSql = xSql & "       ,CASE WHEN 退勤時間 = '00:00' THEN '24:00'"
		xSql = xSql & "             ELSE"
		xSql = xSql & "                  CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 退勤時間"
		xSql = xSql & "                       ELSE CONVERT(varchar,CONVERT(int,LEFT(退勤時間,2))+24) + RIGHT(退勤時間,3) END"
		xSql = xSql & "        END AS 退勤時間"
		xSql = xSql & "       ,CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 0 ELSE 1 END AS 当日ﾌﾗｸﾞ"
		xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "  WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "    AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"
		xSql = xSql & "    AND 社員CD IN (SELECT 社員CD FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "                    WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "                      AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "                      AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "                      AND 年月日 = '" & vDate & "'"
		xSql = xSql & "                      AND ISNULL(勤務区分,2) <> 2"
		xSql = xSql & "                    GROUP BY 社員CD)"
		xSql = xSql & "ORDER BY 社員CD,年月日,当日ﾌﾗｸﾞ,出勤時間"

        If CLng(apintKensakuJouken) = 2 Then
            '複写時かつ複写元・先データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写
            xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
        End If

		'検索データの取得
		Select Case cfMkArraySearchData(xSql,xCount,xRestArray,False)
			Case SQL_NG
			'エラー時
				Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asMakeHtml_Error(99)
				Exit Function
			Case SQL_DATA_NONE
			'データ無し
			Case SQL_SUCCESS
			'データ有り
				'初期化
				xRestShainCd = ""
				xRestTime    = 0
				xBackShainCd = 0
				'社員CDでﾙｰﾌﾟ
				For xIdx = 0 To Ubound(xRestArray,2)
					If Clng(xRestArray(CON_SHAIN,xIdx)) = Clng(xBackShainCd) Then
					'社員CDが同じ
						'休憩時間を求める
						xRestTime = xRestTime + afSetTimeToRestMinute(xBackTime,xRestArray(CON_IN,xIdx))
					Else
						If xIdx <> 0 And Clng(xRestTime) < Clng(apstrRestTime) Then
						'休憩時間が指定した休憩時間未満の場合
							'社員CDをｾｯﾄ
							If xRestShainCd = "" Then
								xRestShainCd = Cstr(xBackShainCd)
							Else
								xRestShainCd = Cstr(xRestShainCd) & "," & Cstr(xBackShainCd)
							End If
						End If
						xRestTime = 0
					End If
					xBackShainCd = xRestArray(CON_SHAIN,xIdx)
					xBackTime    = xRestArray(CON_OUT,xIdx)
					'最終行
					If xIdx = Ubound(xRestArray,2) And Clng(xRestTime) < Clng(apstrRestTime) Then
					'休憩時間が指定した休憩時間未満の場合
						'ｷｰCDをｾｯﾄ
						If xRestShainCd = "" Then
							xRestShainCd = Cstr(xBackShainCd)
						Else
							xRestShainCd = Cstr(xRestShainCd) & "," & Cstr(xBackShainCd)
						End If
					End If
				Next

				'ﾌﾗｸﾞを立てる処理
				If xRestShainCd <> "" Then
					'指定した休憩時間未満のﾃﾞｰﾀが存在した場合
					xSql = ""
					xSql = xSql & " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F"
					xSql = xSql & "    SET 休憩時間ﾌﾗｸﾞ = 1"
					xSql = xSql & "  WHERE 作成日時 = '"  & apstrCreateDate & "'"
					xSql = xSql & "    AND SESSIONID = '"  & apstrSessionId & "'"
                    xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
					xSql = xSql & "    AND 年月日 = '" & vDate & "'"
					xSql = xSql & "    AND 社員CD IN (" & xRestShainCd & ")"

                    If CLng(apintKensakuJouken) = 2 Then
                        '複写時かつ複写元・先データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写
                        xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
                    End If

					'SQL実行
					objConn.EXECUTE xSql,xCount
					If err <> 0 Then
						'ｴﾗｰ
						Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
						Call asMakeHtml_Error(99)
						Exit Function
					End If
				End If
		End Select
	End If

	afInsertWorkTable = True

End Function
%>

<%
Function afInsertWorkTable_Copy(vDate, vDate2)
'************************************************************************
'*  関数名　　: Function afInsertWorkTable_Copy() 
'*  機能概要　: ﾜｰｸ登録処理(複写時の表示・登録用データ)
'*  引数　　　: vDate    : 複写先年月日
'*      　　　: vDate2   : 複写元年月日
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 14.9.22  新規作成 by 内田
'*  　　　　　: Rev 15.8.24  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 20.6.15  No.159 シフト入力で2桁の勤務区分を対応（s-1068） by 吉村み
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************
Dim xSql
Dim xCount
Dim xTable
Dim xShiftTime
Dim xRestArray()
Dim xRestShainCd
Dim xRestTime
Dim xIdx
Dim xBackShainCd
Dim xBackTime
Dim xCopyFromFlg    'True:シフトを作成or複写で複写元を表示　False:複写先

Dim xRow
Dim xYusenFlg
Dim xShiftNo
Dim xDataKbn        '0:複写元 1:複写先 2:申請(休暇) 3:申請
Dim xOtherKinmuKubun    '応援データ勤務区分
Dim xWkBusyoCd

Const CON_MOTO      = 0
Const CON_SAKI      = 1
Const CON_KYUKA     = 2
Const CON_SHINSEI   = 3

Const CON_SHAIN = 0
Const CON_DATE  = 1
Const CON_IN    = 2
Const CON_OUT   = 3
Const CON_FLG   = 4

On Error Resume Next

	afInsertWorkTable_Copy = False
	
    If CStr(apintPhase) = "" Then
	    'ﾜｰｸ削除処理
	    xSql = ""
	    xSql = xSql & "DELETE FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
	    xSql = xSql & "  WHERE 作成日時  = '" & apstrCreateDate & "'"
	    xSql = xSql & "    AND SESSIONID = '" & apstrSessionId & "'"
        xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
	    xSql = xSql & "    AND 年月日 = '" & vDate & "'"

	    'SQL実行
	    objConn.EXECUTE xSql,xCount
	    If err <> 0 Then
		    'ｴﾗｰ
		    Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		    Call asMakeHtml_Error(99)
		    Exit Function
	    End If

	    'ﾜｰｸ登録処理
	    For xRow = 0 To cfArrayCount(apstrShiftDataCopyTo,2) / 2 - 1

		    xOtherKinmuKubun = ""
		    If Not afGetOtherData(aplngSelKigyoCd, apstrShiftDataCopyTo(P_CON_IDX_SYAINCD, xRow*2), _
		                apstrShiftDataCopyTo(P_CON_IDX_DATE, xRow*2), aplngSelTenpoCd, Request("selBusyo"), xOtherKinmuKubun) Then
		        Call asMakeHtml_Error(99)
		        Exit Function
		    End If

	        If xOtherKinmuKubun <> "" Then
	            '複写先に応援データが存在する場合は複写先表示
	            xDataKbn = CON_SAKI
	        Else
	            Select Case CLng(apintCopyToDisplay)
	            Case 0  '複写元表示情報
                    xDataKbn = CON_MOTO
                Case Else   '複写先優先表示・申請(休暇)優先・申請優先
                    xYusenFlg = false
                    
                    If CLng(apintCopyToDisplay) = 2 Then
                        '申請(休暇)優先
                        If CLng(apstrShiftDataCopyTo(P_CON_IDX_SHINSEITYPE, xRow*2)) = 1 and CLng(apstrShiftDataCopyTo(P_CON_IDX_SHINSEI_OUEN_KBN, xRow*2)) = 0 Then
                            '休暇申請あり and 自店舗申請
                            xDataKbn = CON_KYUKA
                            xYusenFlg = True
                        End If
                    ElseIf CLng(apintCopyToDisplay) = 3 Then
                        '申請優先
                        If CStr(apstrShiftDataCopyTo(P_CON_IDX_SHINSEIKBN, xRow*2)) <> "0" Then
                            If CLng(apstrShiftDataCopyTo(P_CON_IDX_SHINSEI_OUEN_KBN, xRow*2)) = 0 Then
                                '自店舗申請のみ(部署選択無し時の他部署データ含む)
                                If CLng(apstrShiftDataCopyTo(P_CON_IDX_SHINSEITYPE, xRow*2)) = 1 Then
                                    '休暇申請
                                    xDataKbn = CON_KYUKA
                                    xYusenFlg = True
                                Else
                                    xIdx = 0
                                    Do until xIdx > apstrHaichiCnt - 1
                                        If CLng(apstrHaichiF(5,xIdx)) = 0 Then
                                            '申請データのみ
	                                        '従業員CD,店舗CD,部署CD比較
	                                        If CLng(apstrShiftDataCopyTo(P_CON_IDX_SYAINCD,xRow*2)) = CLng(apstrHaichiF(P_CON_IDX_SYAINCD,xIdx)) and _
	                                           CLng(apstrHaichiF(1,xIdx)) = CLng(aplngSelTenpoCd) Then
                        	                    
    	                                        If aplngSelBusyoCd = "NOSELECT" Then
    	                                            xWkBusyoCd = CLng(apstrShiftDataCopyTo(P_CON_IDX_BUSYO,xRow*2))
    	                                        Else
    	                                            xWkBusyoCd = CLng(aplngSelBusyoCd)
    	                                        End If
                
                        	                    If xWkBusyoCd = CLng(apstrHaichiF(2,xIdx)) Then
                        	                        '自店舗の申請があれば申請優先
                                                    xDataKbn = CON_SHINSEI
                                                    xYusenFlg = True
                                                    Exit Do
                                                End If
                                            End If
                                        End If
                                    xIdx = xIdx + 1
                                    Loop
                                End If
                            End If
                        End If
                    End If
                    
                    If xYusenFlg = false Then
                        If (IsNull(apstrShiftDataCopyTo(P_CON_IDX_ROUDOTIME,xRow*2)) Or apstrShiftDataCopyTo(P_CON_IDX_ROUDOTIME,xRow*2) = "") and apstrShiftDataCopyTo(P_CON_IDX_KINMUKBN, xRow*2) = CON_KOUKYU Then
	                        '複写先にデータなし
	                        If (IsNull(apstrShiftDataCopyFrom(P_CON_IDX_ROUDOTIME,xRow*2)) Or apstrShiftDataCopyFrom(P_CON_IDX_ROUDOTIME,xRow*2) = "") and apstrShiftDataCopyFrom(P_CON_IDX_KINMUKBN, xRow*2) = CON_KOUKYU Then
	                            '複写元にもデータなしがない場合は複写先として表示
                                xDataKbn = CON_SAKI
                            Else
                                '複写元
                                xDataKbn = CON_MOTO
                            End If
                        Else
                            '複写先
                            xDataKbn = CON_SAKI
                        End If
                    End If
	            End Select
            End If    
    
            If xDataKbn <> CON_SHINSEI Then
	            xSql = "INSERT INTO WE_ｼﾌﾄﾃﾞｰﾀ更新F("
	            xSql = xSql & " 作成日時 "
	            xSql = xSql & ",SESSIONID "
	            xSql = xSql & ",サーバー名 "
	            xSql = xSql & ",企業CD "
	            xSql = xSql & ",社員CD "
	            xSql = xSql & ",年月日 "
	            xSql = xSql & ",店舗CD "
	            xSql = xSql & ",部署CD "
	            xSql = xSql & ",勤務区分 "
	            xSql = xSql & ",出勤時間 "
	            xSql = xSql & ",退勤時間 "
	            xSql = xSql & ",労働時間 "
	            xSql = xSql & ",人件費 "
	            xSql = xSql & ",所属店舗CD "
	            xSql = xSql & ",所属店舗名称 "
	            xSql = xSql & ",所属部署CD "
	            xSql = xSql & ",所属部署名称 "
	            xSql = xSql & ",社員区分 "
	            xSql = xSql & ",氏名 "
	            xSql = xSql & ",生年月日ﾌﾗｸﾞ "
	            xSql = xSql & ",ﾗﾝｸ "
	            xSql = xSql & ",評価 "
	            xSql = xSql & ",管理区分名称1 "
	            xSql = xSql & ",管理区分名称2 "
	            xSql = xSql & ",管理区分名称3 "
	            xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝ略称 "
	            xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝCD "
	            xSql = xSql & ",ｺﾒﾝﾄ "
	            xSql = xSql & ",ｺﾒﾝﾄﾌﾗｸﾞ "
	            xSql = xSql & ",ｼﾌﾄ順 "
	            xSql = xSql & ",時間指定ﾌﾗｸﾞ "
	            xSql = xSql & ",労働時間ﾌﾗｸﾞ "
	            xSql = xSql & ",休憩時間ﾌﾗｸﾞ "
	            xSql = xSql & ",社員追加順 "
	            xSql = xSql & ",表示順 "
	            xSql = xSql & ",対象ﾌﾗｸﾞ "
                xSql = xSql & ",複写元年月日 "
                xSql = xSql & ",複写ﾌﾗｸﾞ "
                xSql = xSql & ",表示用社員CD "
	            xSql = xSql & ")"
	            xSql = xSql & " SELECT "
                Select Case xDataKbn
                Case CON_MOTO   '複写元
	                xSql = xSql & " 複写元.作成日時 "
	                xSql = xSql & ",複写元.SESSIONID "
	                xSql = xSql & ",複写元.サーバー名 "
	                xSql = xSql & ",複写元.企業CD "
	                xSql = xSql & ",複写元.社員CD "
	                xSql = xSql & ",'" & vDate & "' AS 年月日 "
	                xSql = xSql & ",複写元.店舗CD "
	                xSql = xSql & ",複写元.部署CD "
	                xSql = xSql & ",複写元.勤務区分 "
	                xSql = xSql & ",複写元.出勤時間 "
	                xSql = xSql & ",複写元.退勤時間 "
	                xSql = xSql & ",複写元.労働時間 "
	                xSql = xSql & ",複写元.人件費 "
                    xSql = xSql & ",複写先.所属店舗CD "
                    xSql = xSql & ",複写先.所属店舗名称 "
                    xSql = xSql & ",複写先.所属部署CD "
                    xSql = xSql & ",複写先.所属部署名称 "
	                xSql = xSql & ",複写元.社員区分 "
	                xSql = xSql & ",複写元.氏名"
                    xSql = xSql & ",複写先.生年月日ﾌﾗｸﾞ "
                    xSql = xSql & ",複写先.ランク "
                    xSql = xSql & ",複写先.評価 "
                    xSql = xSql & ",複写先.管理区分名称1 "
                    xSql = xSql & ",複写先.管理区分名称2 "
                    xSql = xSql & ",複写先.管理区分名称3 "
	                xSql = xSql & ",複写元.ｼﾌﾄﾊﾟﾀｰﾝ略称 "
	                xSql = xSql & ",複写元.ｼﾌﾄﾊﾟﾀｰﾝCD "
	                xSql = xSql & ",複写元.ｺﾒﾝﾄ "
	                xSql = xSql & ",複写元.ｺﾒﾝﾄﾌﾗｸﾞ "
	                xSql = xSql & ",ROW_NUMBER() OVER (PARTITION BY 複写元.企業CD,複写元.社員CD,複写元.年月日"
	                xSql = xSql & "                    ORDER BY 複写元.企業CD,複写元.社員CD,複写元.年月日,複写元.出勤時間) AS ｼﾌﾄ順 "
	                xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ "
	                xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ "
	                xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ "
	                xSql = xSql & ",0 AS 社員追加順 "
	                xSql = xSql & ",複写元.表示順 "
	                xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ "
                    xSql = xSql & ",'"  & vDate2 & "' AS 複写元年月日"
                    xSql = xSql & ",0 AS 複写ﾌﾗｸﾞ "
                    xSql = xSql & ",複写元.表示用社員CD "
	                xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写 AS 複写元 "
	                xSql = xSql & "  LEFT JOIN WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写 AS 複写先 "
	                xSql = xSql & "    ON 複写元.作成日時 = 複写先.作成日時 "
	                xSql = xSql & "   AND 複写元.SESSIONID = 複写先.SESSIONID "
	                xSql = xSql & "   AND 複写元.サーバー名 = 複写先.サーバー名 "
	                xSql = xSql & "   AND 複写元.社員CD = 複写先.社員CD "
	                xSql = xSql & "   AND 複写元.年月日 = 複写先.複写元年月日 "
	                xSql = xSql & "   AND 複写先.年月日 = '" & vDate & "' "
	                xSql = xSql & " WHERE 複写元.作成日時 = '" & apstrCreateDate & "'"
	                xSql = xSql & "   AND 複写元.SESSIONID = '" & apstrSessionId & "'"
                    xSql = xSql & "   AND 複写元.サーバー名 = '" & cfGetServerName() & "'"
	                xSql = xSql & "   AND 複写元.社員CD = " & apstrShiftDataCopyTo(P_CON_IDX_SYAINCD,xRow*2)
	                xSql = xSql & "   AND 複写元.年月日 = '"  & vDate2 & "'"

                Case CON_SAKI   '複写先
	                xSql = xSql & " 作成日時 "
	                xSql = xSql & ",SESSIONID "
	                xSql = xSql & ",サーバー名 "
	                xSql = xSql & ",企業CD "
	                xSql = xSql & ",社員CD "
	                xSql = xSql & ",'" & vDate & "' AS 年月日 "
	                xSql = xSql & ",店舗CD "
	                xSql = xSql & ",部署CD "
	                xSql = xSql & ",勤務区分 "
	                xSql = xSql & ",出勤時間 "
	                xSql = xSql & ",退勤時間 "
	                xSql = xSql & ",労働時間 "
	                xSql = xSql & ",人件費 "
	                xSql = xSql & ",所属店舗CD "
	                xSql = xSql & ",所属店舗名称 "
	                xSql = xSql & ",所属部署CD "
	                xSql = xSql & ",所属部署名称 "
	                xSql = xSql & ",社員区分 "
	                xSql = xSql & ",氏名"
	                xSql = xSql & ",生年月日ﾌﾗｸﾞ "
	                xSql = xSql & ",ﾗﾝｸ "
	                xSql = xSql & ",評価 "
	                xSql = xSql & ",管理区分名称1 "
	                xSql = xSql & ",管理区分名称2 "
	                xSql = xSql & ",管理区分名称3 "
	                xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝ略称 "
	                xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝCD "
	                xSql = xSql & ",ｺﾒﾝﾄ "
	                xSql = xSql & ",ｺﾒﾝﾄﾌﾗｸﾞ "
	                xSql = xSql & ",ROW_NUMBER() OVER (PARTITION BY 企業CD,社員CD,年月日"
	                xSql = xSql & "                    ORDER BY 企業CD,社員CD,年月日,出勤時間) AS ｼﾌﾄ順 "
	                xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ "
	                xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ "
	                xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ "
	                xSql = xSql & ",0 AS 社員追加順 "
	                xSql = xSql & ",表示順 "
	                xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ "
                    xSql = xSql & ",'"  & vDate2 & "' AS 複写元年月日"
                    xSql = xSql & ",1 AS 複写ﾌﾗｸﾞ "
                    xSql = xSql & ",表示用社員CD "
	                xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写 "
	                xSql = xSql & " WHERE 作成日時 = '" & apstrCreateDate & "'"
	                xSql = xSql & "   AND SESSIONID = '" & apstrSessionId & "'"
                    xSql = xSql & "   AND サーバー名 = '" & cfGetServerName() & "'"
	                xSql = xSql & "   AND 社員CD = " & apstrShiftDataCopyTo(P_CON_IDX_SYAINCD,xRow*2)
	                xSql = xSql & "   AND 年月日 = '"  & vDate & "'"

                Case CON_KYUKA
	                xSql = xSql & " 作成日時 "
	                xSql = xSql & ",SESSIONID "
	                xSql = xSql & ",サーバー名 "
	                xSql = xSql & ",企業CD "
	                xSql = xSql & ",社員CD "
	                xSql = xSql & ",'" & vDate & "' AS 年月日 "
	                xSql = xSql & ",店舗CD "
	                xSql = xSql & ",部署CD "
                    xSql = xSql & "," 
                    If Len(apstrShiftDataCopyTo(P_CON_IDX_SHINSEIKBN, xRow*2)) < 3 Then
                        '勤務区分が1桁の場合、IN/OUTの頭文字＋勤務区分（勤務区分がNULLの場合は'0'のみ）となる（例：'(OUTの頭文字→)O2'）
                        xSql = xSql & Right(apstrShiftDataCopyTo(P_CON_IDX_SHINSEIKBN, xRow*2), 1)
                    Else
                        '勤務区分が2桁の場合、IN/OUTの頭文字＋勤務区分（例：'(OUTの頭文字→)O10'）
                        xSql = xSql & Right(apstrShiftDataCopyTo(P_CON_IDX_SHINSEIKBN, xRow*2), 2)
                    End If
                    xSql = xSql & " AS 勤務区分 "
	                xSql = xSql & ",'' AS 出勤時間 "
	                xSql = xSql & ",'' AS 退勤時間 "
	                xSql = xSql & ",0 AS 労働時間 "
	                xSql = xSql & ",0 AS 人件費 "
	                xSql = xSql & ",所属店舗CD "
	                xSql = xSql & ",所属店舗名称 "
	                xSql = xSql & ",所属部署CD "
	                xSql = xSql & ",所属部署名称 "
	                xSql = xSql & ",社員区分 "
	                xSql = xSql & ",氏名"
	                xSql = xSql & ",生年月日ﾌﾗｸﾞ "
	                xSql = xSql & ",ﾗﾝｸ "
	                xSql = xSql & ",評価 "
	                xSql = xSql & ",管理区分名称1 "
	                xSql = xSql & ",管理区分名称2 "
	                xSql = xSql & ",管理区分名称3 "
	                xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝ略称 "
	                xSql = xSql & ",0 AS ｼﾌﾄﾊﾟﾀｰﾝCD "
	                xSql = xSql & ",ｺﾒﾝﾄ "
	                xSql = xSql & ",ｺﾒﾝﾄﾌﾗｸﾞ "
	                xSql = xSql & ",ROW_NUMBER() OVER (PARTITION BY 企業CD,社員CD,年月日"
	                xSql = xSql & "                    ORDER BY 企業CD,社員CD,年月日,出勤時間) AS ｼﾌﾄ順 "
	                xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ "
	                xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ "
	                xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ "
	                xSql = xSql & ",0 AS 社員追加順 "
	                xSql = xSql & ",表示順 "
	                xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ "
                    xSql = xSql & ",'"  & vDate2 & "' AS 複写元年月日"
                    xSql = xSql & ",1 AS 複写ﾌﾗｸﾞ "
                    xSql = xSql & ",表示用社員CD "
	                xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写 "
	                xSql = xSql & " WHERE 作成日時 = '" & apstrCreateDate & "'"
	                xSql = xSql & "   AND SESSIONID = '" & apstrSessionId & "'"
                    xSql = xSql & "   AND サーバー名 = '" & cfGetServerName() & "'"
	                xSql = xSql & "   AND 社員CD = " & apstrShiftDataCopyTo(P_CON_IDX_SYAINCD,xRow*2)
	                xSql = xSql & "   AND 年月日 = '"  & vDate & "'"
                End Select
                
	            'SQL実行　
	            objConn.EXECUTE xSql,xCount
	            If err <> 0 Then
		            'ｴﾗｰ
		            Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		            Call asMakeHtml_Error(99)
		            Exit Function
	            End If
            Else
                '申請情報
                xIdx = 0
                xShiftNo = 1
                Do until xIdx > apstrHaichiCnt - 1
                    If CLng(apstrHaichiF(5,xIdx)) = 0 Then
                        '申請データのみ
	                    '従業員CD,店舗CD,部署CD比較
	                    If CLng(apstrShiftDataCopyTo(P_CON_IDX_SYAINCD,xRow*2)) = CLng(apstrHaichiF(P_CON_IDX_SYAINCD,xIdx)) and _
	                       CLng(apstrHaichiF(1,xIdx)) = CLng(aplngSelTenpoCd) Then
    	                    
    	                    If aplngSelBusyoCd = "NOSELECT" Then
    	                        xWkBusyoCd = CLng(apstrShiftDataCopyTo(P_CON_IDX_BUSYO,xRow*2))
    	                    Else
    	                        xWkBusyoCd = CLng(aplngSelBusyoCd)
    	                    End If
    	                    
    	                    If xWkBusyoCd = CLng(apstrHaichiF(2,xIdx)) Then
    	                        '自店舗申請データのみ反映
	                            xSql = "INSERT INTO WE_ｼﾌﾄﾃﾞｰﾀ更新F("
	                            xSql = xSql & " 作成日時 "
	                            xSql = xSql & ",SESSIONID "
	                            xSql = xSql & ",サーバー名 "
	                            xSql = xSql & ",企業CD "
	                            xSql = xSql & ",社員CD "
	                            xSql = xSql & ",年月日 "
	                            xSql = xSql & ",店舗CD "
	                            xSql = xSql & ",部署CD "
	                            xSql = xSql & ",勤務区分 "
	                            xSql = xSql & ",出勤時間 "
	                            xSql = xSql & ",退勤時間 "
	                            xSql = xSql & ",労働時間 "
	                            xSql = xSql & ",人件費 "
	                            xSql = xSql & ",所属店舗CD "
	                            xSql = xSql & ",所属店舗名称 "
	                            xSql = xSql & ",所属部署CD "
	                            xSql = xSql & ",所属部署名称 "
	                            xSql = xSql & ",社員区分 "
	                            xSql = xSql & ",氏名 "
	                            xSql = xSql & ",生年月日ﾌﾗｸﾞ "
	                            xSql = xSql & ",ﾗﾝｸ "
	                            xSql = xSql & ",評価 "
	                            xSql = xSql & ",管理区分名称1 "
	                            xSql = xSql & ",管理区分名称2 "
	                            xSql = xSql & ",管理区分名称3 "
	                            xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝ略称 "
	                            xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝCD "
	                            xSql = xSql & ",ｺﾒﾝﾄ "
	                            xSql = xSql & ",ｺﾒﾝﾄﾌﾗｸﾞ "
	                            xSql = xSql & ",ｼﾌﾄ順 "
	                            xSql = xSql & ",時間指定ﾌﾗｸﾞ "
	                            xSql = xSql & ",労働時間ﾌﾗｸﾞ "
	                            xSql = xSql & ",休憩時間ﾌﾗｸﾞ "
	                            xSql = xSql & ",社員追加順 "
	                            xSql = xSql & ",表示順 "
	                            xSql = xSql & ",対象ﾌﾗｸﾞ "
                                xSql = xSql & ",複写元年月日 "
                                xSql = xSql & ",複写ﾌﾗｸﾞ "
                                xSql = xSql & ",申請_勤務区分 "
                                xSql = xSql & ",表示用社員CD "
	                            xSql = xSql & ")"
	                            xSql = xSql & " SELECT DISTINCT"
                                xSql = xSql & " 作成日時 "
                                xSql = xSql & ",SESSIONID "
                                xSql = xSql & ",サーバー名 "
                                xSql = xSql & ",企業CD "
                                xSql = xSql & ",社員CD "
                                xSql = xSql & ",'" & vDate & "' AS 年月日 "
                                xSql = xSql & ",店舗CD "
                                xSql = xSql & ",部署CD "
                                xSql = xSql & "," & CLng(apstrHaichiF(6,xIdx)) & " AS 勤務区分 "
                                xSql = xSql & ",'" & apstrHaichiF(3,xIdx) & "' AS 出勤時間 "
                                xSql = xSql & ",'" & apstrHaichiF(4,xIdx) & "' AS 退勤時間 "
                                xSql = xSql & "," & cfGetHourDeltaFromTime(apstrHaichiF(3,xIdx),apstrHaichiF(4,xIdx)) & " AS 労働時間 "
                                xSql = xSql & ",0 AS 人件費 "
                                xSql = xSql & ",所属店舗CD "
                                xSql = xSql & ",所属店舗名称 "
                                xSql = xSql & ",所属部署CD "
                                xSql = xSql & ",所属部署名称 "
                                xSql = xSql & ",社員区分 "
                                xSql = xSql & ",氏名"
                                xSql = xSql & ",生年月日ﾌﾗｸﾞ "
                                xSql = xSql & ",ﾗﾝｸ "
                                xSql = xSql & ",評価 "
                                xSql = xSql & ",管理区分名称1 "
                                xSql = xSql & ",管理区分名称2 "
                                xSql = xSql & ",管理区分名称3 "
                                xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝ略称 "
                                xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝCD "
                                xSql = xSql & ",ｺﾒﾝﾄ "
                                xSql = xSql & ",ｺﾒﾝﾄﾌﾗｸﾞ "
                                xSql = xSql & "," & xShiftNo & " "
                                xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ "
                                xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ "
                                xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ "
                                xSql = xSql & ",0 AS 社員追加順 "
                                xSql = xSql & ",表示順 "
                                xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ "
                                xSql = xSql & ",'"  & vDate2 & "' AS 複写元年月日"
                                xSql = xSql & ",1 AS 複写ﾌﾗｸﾞ "
                                xSql = xSql & "," & CLng(apstrHaichiF(6,xIdx)) & " AS 勤務区分 "
                                xSql = xSql & ",表示用社員CD "
                                xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写 "
                                xSql = xSql & " WHERE 作成日時 = '" & apstrCreateDate & "'"
                                xSql = xSql & "   AND SESSIONID = '" & apstrSessionId & "'"
                                xSql = xSql & "   AND サーバー名 = '" & cfGetServerName() & "'"
                                xSql = xSql & "   AND 社員CD = " & apstrShiftDataCopyTo(P_CON_IDX_SYAINCD,xRow*2)
                                xSql = xSql & "   AND 年月日 = '"  & vDate & "'"
	                            xSql = xSql & "   AND 複写ﾌﾗｸﾞ = 1"

	                            'SQL実行　
	                            objConn.EXECUTE xSql,xCount
	                            If err <> 0 Then
		                            'ｴﾗｰ
		                            Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		                            Call asMakeHtml_Error(99)
		                            Exit Function
	                            End If
                                xShiftNo = xShiftNo + 1
                            End If
                        End If
                    End If
                xIdx = xIdx + 1
                Loop
            End If
        Next
    End If

	'人件費計算処理
	Select Case cfUpdateKintaiJinkenhi(apstrSessionId, apstrCreateDate, apstrLogonUserId, aplngSelKigyoCd, vDate, vDate)
		Case SQL_NG, G_CON_TB_RETURN_VAL_DB_ERROR, G_CON_TB_RETURN_VAL_OTHER_ERROR, G_CON_TB_RETURN_VAL_SHIFT_OVERLAP
		'DBエラー, 勤怠共通関数DBエラー, 勤怠共通関数その他エラー, シフト重複
			Call asMakeHtml_Error(99)
			Exit Function
		Case G_CON_TB_RETURN_VAL_NODATA, G_CON_TB_RETURN_VAL_SUCCESS
		'対象データ無し, 処理成功
	End Select

	'◆◆◆◆警告条件情報のﾌﾗｸﾞを立てる◆◆◆◆
	'** 時間指定が入力された場合 **
	If apstrTimeFrom <> "" Or apstrTimeTo <> "" Then
		xShiftTime = Cstr(apstrKaisiTime) & ":00"
		xSql = ""
		xSql = xSql & " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "    SET 時間指定ﾌﾗｸﾞ = 1"
		xSql = xSql & "  WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "    AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"
		xSql = xSql & "    AND ISNULL(勤務区分,2) <> 2 "
		If apstrTimeFrom <> "" Then
			'Fromが入力されている場合
			xSql = xSql & "    AND (CASE WHEN '" & apstrTimeFrom & "' >= '00:00' AND '" & apstrTimeFrom & "' < '" & xShiftTime & "'"
			xSql = xSql & "              THEN '" & Cstr(CLng(Left(apstrTimeFrom,2)) + 24) & ":" & Right(apstrTimeFrom,2) & "'"
			xSql = xSql & "              ELSE '" & apstrTimeFrom & "'"
			xSql = xSql & "         END <= CASE WHEN 出勤時間 >= '00:00' AND 出勤時間 < '" & xShiftTime & "'"
			xSql = xSql & "                     THEN CONVERT(varchar ,LEFT(出勤時間,2)*1 + 24) + ':' + RIGHT(出勤時間,2)"
			xSql = xSql & "                     ELSE 出勤時間"
			xSql = xSql & "                END"
			xSql = xSql & "      OR CASE WHEN '" & apstrTimeFrom & "' >= '00:00' AND '" & apstrTimeFrom & "' < '" & xShiftTime & "'"
			xSql = xSql & "              THEN '" & Cstr(CLng(Left(apstrTimeFrom,2)) + 24) & ":" & Right(apstrTimeFrom,2) & "'"
			xSql = xSql & "              ELSE '" & apstrTimeFrom & "'"
			xSql = xSql & "         END < CASE WHEN 退勤時間 >= '00:00' AND 退勤時間 <= '" & xShiftTime & "'"
			xSql = xSql & "                    THEN CONVERT(varchar ,LEFT(退勤時間,2)*1 + 24) + ':' + RIGHT(退勤時間,2)"
			xSql = xSql & "                    ELSE 退勤時間"
			xSql = xSql & "               END"
			xSql = xSql & "        )"
		End If
		If apstrTimeTo <> "" Then
			'Toが入力されている場合
			xSql = xSql & "    AND (CASE WHEN 退勤時間 >= '00:00' AND 退勤時間 <= '" & xShiftTime & "'"
			xSql = xSql & "              THEN CONVERT(varchar ,LEFT(退勤時間,2)*1 + 24) + ':' + RIGHT(退勤時間,2)"
			xSql = xSql & "              ELSE 退勤時間"
			xSql = xSql & "         END <= CASE WHEN '" & apstrTimeTo & "' >= '00:00' AND '" & apstrTimeTo & "' <= '" & xShiftTime & "'"
			xSql = xSql & "                    THEN '" & Cstr(CLng(Left(apstrTimeTo,2)) + 24) & ":" & Right(apstrTimeTo,2) & "'"
			xSql = xSql & "                    ELSE '" & apstrTimeTo & "'"
			xSql = xSql & "               END"
			xSql = xSql & "      OR CASE WHEN 出勤時間 >= '00:00' AND 出勤時間 < '" & xShiftTime & "'"
			xSql = xSql & "              THEN CONVERT(varchar ,LEFT(出勤時間,2)*1 + 24) + ':' + RIGHT(出勤時間,2)"
			xSql = xSql & "              ELSE 出勤時間"
			xSql = xSql & "         END < CASE WHEN '" & apstrTimeTo & "' >= '00:00' AND '" & apstrTimeTo & "' <= '" & xShiftTime & "'"
			xSql = xSql & "                     THEN '" & Cstr(CLng(Left(apstrTimeTo,2)) + 24) & ":" & Right(apstrTimeTo,2) & "'"
			xSql = xSql & "                     ELSE '" & apstrTimeTo & "'"
			xSql = xSql & "                END"
			xSql = xSql & "        )"
		End If

		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		End If
	End If
	
	'** 労働時間が入力された場合 **
	'** ※労働時間は、検索部の店舗・部署を見るようにする※ **
	If apstrWorkTimeFrom <> "" Or apstrWorkTimeTo <> "" Then
		xSql = ""
		xSql = xSql & " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "    SET 労働時間ﾌﾗｸﾞ = 1"
		xSql = xSql & "  WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "    AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"
		xSql = xSql & "    AND 社員CD IN (SELECT 社員CD"
		xSql = xSql & "                     FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "                    WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "                      AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "                      AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "                      AND 年月日 = '" & vDate & "'"
		xSql = xSql & "                      AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & aplngSelKigyoCd
		xSql = xSql & "                    GROUP BY 社員CD"
		xSql = xSql & "                   HAVING"
		If apstrWorkTimeFrom <> "" Then
			xSql = xSql & "                          SUM(労働時間) > " & apstrWorkTimeFrom
			If apstrWorkTimeTo <> "" Then
				xSql = xSql & "                      AND SUM(労働時間) <= " & apstrWorkTimeTo
			End If
		Else
			xSql = xSql & "                          SUM(労働時間) <= " & apstrWorkTimeTo
		End If
		xSql = xSql & "                  )"

		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		End If
	End If
	
	'** 休憩時間が入力された場合 **
	If apstrRestTime <> "" Then
		'ｼﾌﾄ開始時間のｾｯﾄ
		xShiftTime = Cstr(apstrKaisiTime) & ":00"
		'休憩がある対象ﾃﾞｰﾀを取得
		xSql = ""
		xSql = xSql & " SELECT 社員CD,年月日"
		xSql = xSql & "       ,CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 出勤時間"
		xSql = xSql & "             ELSE CONVERT(varchar,CONVERT(int,LEFT(出勤時間,2))+24) + RIGHT(出勤時間,3) END AS 出勤時間"
		xSql = xSql & "       ,CASE WHEN 退勤時間 = '00:00' THEN '24:00'"
		xSql = xSql & "             ELSE"
		xSql = xSql & "                  CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 退勤時間"
		xSql = xSql & "                       ELSE CONVERT(varchar,CONVERT(int,LEFT(退勤時間,2))+24) + RIGHT(退勤時間,3) END"
		xSql = xSql & "        END AS 退勤時間"
		xSql = xSql & "       ,CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 0 ELSE 1 END AS 当日ﾌﾗｸﾞ"
		xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "  WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "    AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"
		xSql = xSql & "    AND 社員CD IN (SELECT 社員CD FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "                    WHERE 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "                      AND SESSIONID = '"  & apstrSessionId & "'"
        xSql = xSql & "                      AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "                      AND 年月日 = '" & vDate & "'"
		xSql = xSql & "                      AND ISNULL(勤務区分,2) <> 2"
		xSql = xSql & "                    GROUP BY 社員CD)"
		xSql = xSql & "ORDER BY 社員CD,年月日,当日ﾌﾗｸﾞ,出勤時間"

		'検索データの取得
		Select Case cfMkArraySearchData(xSql,xCount,xRestArray,False)
			Case SQL_NG
			'エラー時
				Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asMakeHtml_Error(99)
				Exit Function
			Case SQL_DATA_NONE
			'データ無し
			Case SQL_SUCCESS
			'データ有り
				'初期化
				xRestShainCd = ""
				xRestTime    = 0
				xBackShainCd = 0
				'社員CDでﾙｰﾌﾟ
				For xIdx = 0 To Ubound(xRestArray,2)
					If Clng(xRestArray(CON_SHAIN,xIdx)) = Clng(xBackShainCd) Then
					'社員CDが同じ
						'休憩時間を求める
						xRestTime = xRestTime + afSetTimeToRestMinute(xBackTime,xRestArray(CON_IN,xIdx))
					Else
						If xIdx <> 0 And Clng(xRestTime) < Clng(apstrRestTime) Then
						'休憩時間が指定した休憩時間未満の場合
							'社員CDをｾｯﾄ
							If xRestShainCd = "" Then
								xRestShainCd = Cstr(xBackShainCd)
							Else
								xRestShainCd = Cstr(xRestShainCd) & "," & Cstr(xBackShainCd)
							End If
						End If
						xRestTime = 0
					End If
					xBackShainCd = xRestArray(CON_SHAIN,xIdx)
					xBackTime    = xRestArray(CON_OUT,xIdx)
					'最終行
					If xIdx = Ubound(xRestArray,2) And Clng(xRestTime) < Clng(apstrRestTime) Then
					'休憩時間が指定した休憩時間未満の場合
						'ｷｰCDをｾｯﾄ
						If xRestShainCd = "" Then
							xRestShainCd = Cstr(xBackShainCd)
						Else
							xRestShainCd = Cstr(xRestShainCd) & "," & Cstr(xBackShainCd)
						End If
					End If
				Next

				'ﾌﾗｸﾞを立てる処理
				If xRestShainCd <> "" Then
					'指定した休憩時間未満のﾃﾞｰﾀが存在した場合
					xSql = ""
					xSql = xSql & " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F"
					xSql = xSql & "    SET 休憩時間ﾌﾗｸﾞ = 1"
					xSql = xSql & "  WHERE 作成日時 = '"  & apstrCreateDate & "'"
					xSql = xSql & "    AND SESSIONID = '"  & apstrSessionId & "'"
                    xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
					xSql = xSql & "    AND 年月日 = '" & vDate & "'"
					xSql = xSql & "    AND 社員CD IN (" & xRestShainCd & ")"

					'SQL実行
					objConn.EXECUTE xSql,xCount
					If err <> 0 Then
						'ｴﾗｰ
						Call csOutputLogTxt(err.number, "afInsertWorkTable_Copy(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
						Call asMakeHtml_Error(99)
						Exit Function
					End If
				End If
		End Select
	End If

	afInsertWorkTable_Copy = True

End Function
%>

<%
Function afGetWorkData(vDate, vShainCd, vFlg)
'************************************************************************
'*  関数名　　: Function afGetWorkData() 
'*  機能概要　: ﾜｰｸからﾃﾞｰﾀ取得(生年月日・管理区分・ﾗﾝｸ・評価・真性・入力・労働・勤務区分)
'*  引数　　　: vDate    : 年月日
'*  　　　　　: vShainCd : 社員CD("0"の場合は全社員取得)
'*  　　　　　: vFlg     : 0→通常、複写時の表示用データ　1→複写先データ　2→複写元データ
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount
Dim xIdx

	afGetWorkData = False

	xSql = " SELECT DISTINCT "
	xSql = xSql & " WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD "
    xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属部署CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗名称 "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属部署名称 "
	xSql = xSql & ",CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.生年月日ﾌﾗｸﾞ = 0 THEN '' "
	xSql = xSql & "      WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.生年月日ﾌﾗｸﾞ = 1 THEN '○' "
	xSql = xSql & "      WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.生年月日ﾌﾗｸﾞ = 2 THEN '' "
	xSql = xSql & "      END AS 生年月日 "
	xSql = xSql & ",ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.管理区分名称1,'') AS 管理区分名称1 "
	xSql = xSql & ",ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.管理区分名称2,'') AS 管理区分名称2 "
	xSql = xSql & ",ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.管理区分名称3,'') AS 管理区分名称3 "
	xSql = xSql & ",CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.ﾗﾝｸ = 0 THEN 'A' "
	xSql = xSql & "      WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.ﾗﾝｸ = 1 THEN 'B' "
	xSql = xSql & "      WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.ﾗﾝｸ = 2 THEN 'C' "
	xSql = xSql & "      END AS ﾗﾝｸ "
	xSql = xSql & ",ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.評価,'') AS 評価 "
	xSql = xSql & ",ISNULL(TBL_申請勤務区分.名称,'') AS 申請 "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｺﾒﾝﾄﾌﾗｸﾞ "
	xSql = xSql & ",ISNULL(VM_勤怠基本勤務区分設定.名称,'公休') AS 勤務区分名称 "	'勤務区分 = Nullの場合は「公休」
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員追加順 "
	xSql = xSql & ",CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 IS NOT NULL "
	xSql = xSql & "      THEN  CASE WHEN VM_勤怠基本勤務区分設定.種別 = 0 "
	xSql = xSql & "                 THEN 'I' + CONVERT(VARCHAR,WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分) "
	xSql = xSql & "                 ELSE 'O' + CONVERT(VARCHAR,WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分) END "
	xSql = xSql & "      ELSE '" & CON_KOUKYU & "' END AS 勤務区分 "	'勤務区分 = Nullの場合は公休[O2]に
		'FCｵｰﾅｰﾌﾗｸﾞ(0:従業員リンク可能 1:従業員リンク不可)
		'  本部・店舗ログイン⇒0:リンク可能○
		'  ジーログイン⇒選択店舗のFCｵｰﾅｰ企業が同じ⇒0:リンク可能○
		'  　　　　　　　　　選択店舗のFCｵｰﾅｰ企業が違う⇒1:リンク不可×
	If CStr(apintFcMode) <> "1" Then
		'本部・店舗ﾛｸﾞｲﾝ時
		xSql = xSql & ",0 AS FCｵｰﾅｰﾌﾗｸﾞ "
	Else
		'FCｼﾞｰ ﾛｸﾞｲﾝ時
		xSql = xSql & ",CASE WHEN TBL_FC.FCｵｰﾅｰ企業CD = 0 "
		xSql = xSql & "      THEN 0 "
		xSql = xSql & "      ElSE CASE WHEN M_店舗.FCｵｰﾅｰ企業CD = TBL_FC.FCｵｰﾅｰ企業CD "
		xSql = xSql & "                THEN 0 "
		xSql = xSql & "                ELSE 1 "
		xSql = xSql & "           END "
		xSql = xSql & " END AS FCｵｰﾅｰﾌﾗｸﾞ "
	End If
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝ略称 "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝCD "
	xSql = xSql & ",ISNULL(TBL_申請勤務区分.種別, 0) AS 種別 "
	xSql = xSql & ",CASE WHEN TBL_申請勤務区分.区分 IS NOT NULL "
	xSql = xSql & "      THEN  CASE WHEN TBL_申請勤務区分.種別 = 0 "
	xSql = xSql & "                 THEN 'I' + CONVERT(VARCHAR,TBL_申請勤務区分.区分) "
	xSql = xSql & "                 ELSE 'O' + CONVERT(VARCHAR,TBL_申請勤務区分.区分) END "
	xSql = xSql & "      ELSE '0' END AS 申請区分 "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.退職者ﾌﾗｸﾞ "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.複写ﾌﾗｸﾞ "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.申請_勤務区分 "
    xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.表示用社員CD "
	'FROM
	xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	'JOIN(FCｵｰﾅｰ企業取得用)
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD = M_店舗.店舗CD "
	'JOIN(検索店舗のFCｵｰﾅｰ企業取得用)
	xSql = xSql & "  LEFT JOIN M_店舗 TBL_FC "
	xSql = xSql & "    ON TBL_FC.企業CD = " & aplngSelKigyoCd
	xSql = xSql & "   AND TBL_FC.店舗CD = " & aplngSelTenpoCd
	'JOIN(ｼﾌﾄ申請ﾃﾞｰﾀ)
	xSql = xSql & "  LEFT JOIN E_ｼﾌﾄ申請F "
	xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = E_ｼﾌﾄ申請F.企業CD "
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = E_ｼﾌﾄ申請F.社員CD "
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = E_ｼﾌﾄ申請F.年月日 "
	'JOIN(勤務区分名称取得用)
	xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 "
	xSql = xSql & "    ON VM_勤怠基本勤務区分設定.企業CD = " & aplngSelKigyoCd
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	'JOIN(申請ﾃﾞｰﾀ勤務区分名称取得用)
	xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定 TBL_申請勤務区分"
	xSql = xSql & "    ON TBL_申請勤務区分.企業CD = " & aplngSelKigyoCd
	xSql = xSql & "   AND E_ｼﾌﾄ申請F.応援元店舗CD = TBL_申請勤務区分.店舗CD "
	xSql = xSql & "   AND E_ｼﾌﾄ申請F.勤務区分 = TBL_申請勤務区分.区分 "
	'JOIN(社員追加順ﾃﾞｰﾀ取得用)
	xSql = xSql & "  LEFT JOIN WE_ｼﾌﾄﾃﾞｰﾀ更新F WK_AddTable_NotNull "
	xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = WK_AddTable_NotNull.作成日時 "
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = WK_AddTable_NotNull.SESSIONID "
    xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = WK_AddTable_NotNull.サーバー名"
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = WK_AddTable_NotNull.企業CD "
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = WK_AddTable_NotNull.社員CD "
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = WK_AddTable_NotNull.年月日 "
	xSql = xSql & "   AND WK_AddTable_NotNull.社員追加順 <> 0 "
	xSql = xSql & "   AND WK_AddTable_NotNull.勤務区分 IS NOT NULL "
	'WHERE
	xSql = xSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionId & "'"
    xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "   AND CASE WHEN WK_AddTable_NotNull.企業CD IS NOT NULL "
	xSql = xSql & "            THEN CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 IS NULL "
	xSql = xSql & "                      THEN 1 "
	xSql = xSql & "                      ELSE 0 END "
	xSql = xSql & "            ELSE 0 END "
	xSql = xSql & "       = 0 "
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日    = '" & vDate & "'"
	If CStr(vShainCd) <> "0" Then
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD    = " & CLng(vShainCd)
	End If
	xSql = xSql & " ORDER BY WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD "
	xSql = xSql & "         ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.表示用社員CD "
	xSql = xSql & "         ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD "
	xSql = xSql & "         ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属部署CD "
	'検索データの取得
	If vFlg = 0 Then
	    Select Case cfMkArraySearchData(xSql,xCount,apstrWorkData,False)
		    Case SQL_NG
		    'エラー時
			    Call csOutputLogTxt(err.number, "afGetWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			    Call asMakeHtml_Error(99)
			    Exit Function
		    Case SQL_DATA_NONE
		    'データ無し
			    Call asMakeHtml_Error(12)
			    Exit Function
		    Case SQL_SUCCESS
		    'データ有り
	    End Select
	ElseIf vFlg = 1 Then
        '複写時かつ複写先データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写から取得
        xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")

	    Select Case cfMkArraySearchData(xSql,xCount,apstrWorkDataCopyTo,False)
		    Case SQL_NG
		    'エラー時
			    Call csOutputLogTxt(err.number, "afGetWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			    Call asMakeHtml_Error(99)
			    Exit Function
		    Case SQL_DATA_NONE
		    'データ無し
			    Call asMakeHtml_Error(12)
			    Exit Function
		    Case SQL_SUCCESS
		    'データ有り
	    End Select
	    
	    If CLng(apintCopyToDisplay) <> 2 Then
	        For xIdx = 0 to UBound(apstrWorkDataCopyTo, 2)
	            '複写先に設定データがあるかどうか
	            If CStr(apstrWorkDataCopyTo(P_CON_WK_KINMUKUBUN, xIdx)) <> CON_KOUKYU Then
	                apintCopyToShiftCnt = apintCopyToShiftCnt + 1
	            End If
	        Next
        End If
	    
    Else
        '複写時かつ複写元データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写から取得
        xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")

	    Select Case cfMkArraySearchData(xSql,xCount,apstrWorkDataCopyFrom,False)
		    Case SQL_NG
		    'エラー時
			    Call csOutputLogTxt(err.number, "afGetWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			    Call asMakeHtml_Error(99)
			    Exit Function
		    Case SQL_DATA_NONE
		    'データ無し
			    Call asMakeHtml_Error(12)
			    Exit Function
		    Case SQL_SUCCESS
		    'データ有り
	        For xIdx = 0 to UBound(apstrWorkDataCopyFrom, 2)
	            '複写が公休かどうか
	            If CStr(apstrWorkDataCopyFrom(P_CON_WK_KINMUKUBUN, xIdx)) <> CON_KOUKYU Then
	                apblnCopyFromHoliday = true
	                Exit For
	            End If
	        Next
	    End Select
    End If
    
	afGetWorkData = True

End Function
%>

<%
Function afUpdateWorkDisplayOrder(vShainCd, vDate)
'************************************************************************
'*  関数名　　: Function afUpdateWorkDisplayOrder() 
'*  機能概要　: ﾜｰｸの表示順をUPDATE(画面表示させるものを表示順 = 1 にUPDATE)
'*  引数　　　: vShainCd : 社員CD
'*  　　　    : vDate : 年月日
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xSql
Dim xCount

	afUpdateWorkDisplayOrder = False

	xSql = " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "   SET 表示順 = 1 "
	xSql = xSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionId & "'"
    xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & aplngSelKigyoCd
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD IN (" & vShainCd & ")"
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日    = '" & vDate & "'"

	If CLng(apintKensakuJouken) = 2 and CStr(apintPhase) = "" Then
	    '複写時かつ複写元・先データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写
	    xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
	End If

	'SQL実行
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afUpdateWorkDisplayOrder(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeHtml_Error(99)
		Exit Function
	End If
	
	afUpdateWorkDisplayOrder = True

End Function
%>

<%
Function afSetTimeToRestMinute(vFromTime,vToTime)
'************************************************************************
'*  関数名　　: Function afSetTimeToRestMinute() 
'*  機能概要　: 二つの時間から、分(休憩時間)を求める
'*  引数　　　: vFromTime : 開始時間(HH:MM)
'*  　　　　　: vToTime   : 終了時間(HH:MM)
'*  戻り値　　: 休憩時間(分)
'*  備考　　　: 単純に分に直して差をもとめているだけなので、
'*  　　　　　: 日またぎ処理後(24時間足す)の値を渡すように。
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xFrom
Dim xTo
Dim xReturn

	'分に直す
	xFrom = CLng(Left(vFromTime,2)) * 60 + CLng(Right(vFromTime,2))
	xTo   = CLng(Left(vToTime,2)) * 60 + CLng(Right(vToTime,2))
	
	'差分を求める
	xReturn = xTo - xFrom
	If xReturn < 0 Then
		xReturn = 0
	End If
	
	afSetTimeToRestMinute = xReturn

End Function
%>

<%
Function afGetTotalData()
'************************************************************************
'*  関数名　　: Function afGetTotalData() 
'*  機能概要　: 総労働時間・人件費・人件費率を取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xSql
Dim xCount
Dim xData()
Dim xIdx

	afGetTotalData = False

	'配列の設定
	ReDim aplngTotalWorkTime(2)			'総労働時間(合計/社員/PA)
	ReDim aplngShiftJinkenhi(2)			'ｼﾌﾄ人件費(合計/社員/PA)
	ReDim aplngShiftJinkenRitu_Yosan(2)	'ｼﾌﾄ人件費率[予算](合計/社員/PA)
	ReDim aplngShiftJinkenRitu_Yosoku(2)'ｼﾌﾄ人件費率[予測](合計/社員/PA)

	'初期化
	aplngUriage_Yosan      = 0	'売上[予算]
	aplngJinkenhi          = 0	'人件費
	aplngJinkenRitu_Yosan  = 0	'人件費率[予算]
	aplngUriage_Yosoku     = 0	'売上[予測]
	aplngJinkenRitu_Yosoku = 0	'人件費率[予測]

For xIdx = 0 To 2
'★☆★合計・社員・PAごとにループでデータ取得★☆★

	xSql = ""
	xSql = xSql & " SELECT ISNULL(SUM(ISNULL(TBL_ｼﾌﾄ入力.総労働時間,0)),0) AS 総労働時間"
	xSql = xSql & "       ,ISNULL(SUM(ISNULL(TBL_ｼﾌﾄ入力.人件費,0)),0) AS ｼﾌﾄ人件費"
	If CLng(apintHyojiJouken) <> 2 Then
	'「年月日」検索の場合
		'予算系
		xSql = xSql & "       ,ISNULL(A_日別売上予算F.金額,0) AS 予算売上"
		xSql = xSql & "       ,ISNULL(A_日別人件費予算F.金額,0) AS 人件費"
		xSql = xSql & "       ,ISNULL(CASE WHEN A_日別売上予算F.金額 = 0 OR A_日別売上予算F.金額 IS NULL"
		xSql = xSql & "                    THEN 0"
		xSql = xSql & "                    ELSE ROUND( A_日別人件費予算F.金額 / A_日別売上予算F.金額 * 100 ,2)"
		xSql = xSql & "               END,0) AS 予算人件費率"
		xSql = xSql & "       ,ISNULL(CASE WHEN A_日別売上予算F.金額 = 0 OR A_日別売上予算F.金額 IS NULL"
		xSql = xSql & "                    THEN 0"
		xSql = xSql & "                    ELSE ROUND( SUM(ISNULL(TBL_ｼﾌﾄ入力.人件費,0)) / A_日別売上予算F.金額 * 100 ,2)"
		xSql = xSql & "               END,0) AS 予算ｼﾌﾄ人件費率"
		'予測系
		xSql = xSql & "       ,ISNULL(A_日別売上予測F.金額,0) AS 予測売上"
		xSql = xSql & "       ,ISNULL(CASE WHEN A_日別売上予測F.金額 = 0 OR A_日別売上予測F.金額 IS NULL"
		xSql = xSql & "                    THEN 0"
		xSql = xSql & "                    ELSE ROUND( A_日別人件費予算F.金額 / A_日別売上予測F.金額 * 100 ,2)"
		xSql = xSql & "               END,0) AS 予測人件費率"
		xSql = xSql & "       ,ISNULL(CASE WHEN A_日別売上予測F.金額 = 0 OR A_日別売上予測F.金額 IS NULL"
		xSql = xSql & "                    THEN 0"
		xSql = xSql & "                    ELSE ROUND( SUM(ISNULL(TBL_ｼﾌﾄ入力.人件費,0)) / A_日別売上予測F.金額 * 100 ,2)"
		xSql = xSql & "               END,0) AS 予測ｼﾌﾄ人件費率"
	End If
	xSql = xSql & "   FROM (SELECT WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD"
	xSql = xSql & "               ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD"
	If CLng(apintHyojiJouken) <> 2 Then
		xSql = xSql & "               ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日"
	End If
	xSql = xSql & "               ,VM_店舗別勤怠設定.金額計算端数"
	xSql = xSql & "               ,SUM(ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.労働時間,0)) AS 総労働時間"
	xSql = xSql & "               ,CASE WHEN ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分,2) = 2 "
	xSql = xSql & "                          AND ISNULL(VM_店舗別勤怠設定.月給計上, 1) = 1 "
	xSql = xSql & "                     THEN 0 "
	xSql = xSql & "                     ELSE "
	xSql = xSql & "                          CASE VM_店舗別勤怠設定.金額計算端数"
	xSql = xSql & "                               WHEN 0 THEN ROUND( "
	xSql = xSql & "                                                  ( SUM(ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.人件費,0)) "
	xSql = xSql & "                                                    + "
	xSql = xSql & "                                                    SUM( CASE WHEN ISNULL(WK_全体.労働時間,0) = 0 "
	xSql = xSql & "                                                              THEN "
	xSql = xSql & "                                                                   CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = ISNULL(WE_月給人件費F.実績月末日,'') "
	xSql = xSql & "                                                                        THEN ISNULL(WE_月給人件費F.月末人件費,0) "
	xSql = xSql & "                                                                        ELSE ISNULL(WE_月給人件費F.日割人件費,0) "
	xSql = xSql & "                                                                   END "
	xSql = xSql & "                                                              ELSE"
	xSql = xSql & "                                                                   CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = ISNULL(WE_月給人件費F.実績月末日,'') "
	xSql = xSql & "                                                                        THEN ISNULL(WE_月給人件費F.月末人件費,0) "
	xSql = xSql & "                                                                        ELSE ISNULL(WE_月給人件費F.日割人件費,0) "
	xSql = xSql & "                                                                   END "
	xSql = xSql & "                                                                   * ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.労働時間,0) "
	xSql = xSql & "                                                                   / WK_全体.労働時間 "
	xSql = xSql & "                                                         END "
	xSql = xSql & "                                                       ) "
	xSql = xSql & "                                                  ) "
	xSql = xSql & "                                                    + 0.499, 0)"
	xSql = xSql & "                               WHEN 1 THEN FLOOR( "
	xSql = xSql & "                                                  ( SUM(ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.人件費,0)) "
	xSql = xSql & "                                                    + "
	xSql = xSql & "                                                    SUM( CASE WHEN ISNULL(WK_全体.労働時間,0) = 0 "
	xSql = xSql & "                                                              THEN "
	xSql = xSql & "                                                                   CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = ISNULL(WE_月給人件費F.実績月末日,'') "
	xSql = xSql & "                                                                        THEN ISNULL(WE_月給人件費F.月末人件費,0) "
	xSql = xSql & "                                                                        ELSE ISNULL(WE_月給人件費F.日割人件費,0) "
	xSql = xSql & "                                                                   END "
	xSql = xSql & "                                                              ELSE "
	xSql = xSql & "                                                                   CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = ISNULL(WE_月給人件費F.実績月末日,'') "
	xSql = xSql & "                                                                        THEN ISNULL(WE_月給人件費F.月末人件費,0) "
	xSql = xSql & "                                                                        ELSE ISNULL(WE_月給人件費F.日割人件費,0) "
	xSql = xSql & "                                                                   END "
	xSql = xSql & "                                                                   * ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.労働時間,0) "
	xSql = xSql & "                                                                   / WK_全体.労働時間 "
	xSql = xSql & "                                                         END "
	xSql = xSql & "                                                       ) "
	xSql = xSql & "                                                  ) "
	xSql = xSql & "                                                ) "
	xSql = xSql & "                               WHEN 2 THEN ROUND( "
	xSql = xSql & "                                                  ( SUM(ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.人件費,0)) "
	xSql = xSql & "                                                    + "
	xSql = xSql & "                                                    SUM( CASE WHEN ISNULL(WK_全体.労働時間,0) = 0 "
	xSql = xSql & "                                                              THEN "
	xSql = xSql & "                                                                   CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = ISNULL(WE_月給人件費F.実績月末日,'') "
	xSql = xSql & "                                                                        THEN ISNULL(WE_月給人件費F.月末人件費,0) "
	xSql = xSql & "                                                                        ELSE ISNULL(WE_月給人件費F.日割人件費,0) "
	xSql = xSql & "                                                                   END "
	xSql = xSql & "                                                              ELSE "
	xSql = xSql & "                                                                   CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = ISNULL(WE_月給人件費F.実績月末日,'') "
	xSql = xSql & "                                                                        THEN ISNULL(WE_月給人件費F.月末人件費,0) "
	xSql = xSql & "                                                                        ELSE ISNULL(WE_月給人件費F.日割人件費,0) "
	xSql = xSql & "                                                                   END "
	xSql = xSql & "                                                                   * ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.労働時間,0) "
	xSql = xSql & "                                                                   / WK_全体.労働時間 "
	xSql = xSql & "                                                         END "
	xSql = xSql & "                                                       ) "
	xSql = xSql & "                                                  ) "
	xSql = xSql & "                                                ,0) "
	xSql = xSql & "                          END "
	xSql = xSql & "                END AS 人件費 "
	xSql = xSql & "           FROM ( SELECT SESSIONID, サーバー名, 作成日時, 企業CD, 社員CD, 年月日, 店舗CD, 所属店舗CD, 勤務区分 "
	xSql = xSql & "                       , SUM(労働時間) AS 労働時間 "
	xSql = xSql & "                       , SUM(人件費) AS 人件費 "
	xSql = xSql & "                    FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "                   WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "                     AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionId & "'"
    xSql = xSql & "                     AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "                     AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & aplngSelKigyoCd
	xSql = xSql & "                     AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD = " & aplngSelTenpoCd
	xSql = xSql & "                     AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.表示順 <> 0 "	'←画面上に表示されるもの
	If aplngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & "                 AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD = " & aplngSelBusyoCd
	End If
	Select Case xIdx
		Case 1	'社員データ取得
			xSql = xSql & "             AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員区分 = 0 "
		Case 2	'PAデータ取得
			xSql = xSql & "             AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員区分 <> 0 "
	End Select
	If CLng(apintHyojiJouken) = 2 Then
	'「従業員」検索の場合
		xSql = xSql & "                 AND ( WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD "
		xSql = xSql & "                       OR "
		xSql = xSql & "                       WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 IS NOT NULL ) "
	End If
	xSql = xSql & "                   GROUP BY 作成日時, SESSIONID, サーバー名, 企業CD, 社員CD, 年月日, 店舗CD, 所属店舗CD, 勤務区分  "
	xSql = xSql & "                ) WE_ｼﾌﾄﾃﾞｰﾀ更新F "
					'↓全体の労働時間を取得
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                ( SELECT SESSIONID, 作成日時, サーバー名, 企業CD, 社員CD, 年月日 "
	xSql = xSql & "                       , SUM(労働時間) AS 労働時間 "
	xSql = xSql & "                       , SUM(人件費) AS 人件費 "
	xSql = xSql & "                    FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "                   WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "                     AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionId & "'"
    xSql = xSql & "                     AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "                     AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & aplngSelKigyoCd
	xSql = xSql & "                     AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.表示順 <> 0 "	'←画面上に表示されるもの
	Select Case xIdx
		Case 1	'社員データ取得
			xSql = xSql & "             AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員区分 = 0 "
		Case 2	'PAデータ取得
			xSql = xSql & "             AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員区分 <> 0 "
	End Select
	xSql = xSql & "                   GROUP BY SESSIONID, 作成日時, サーバー名, 企業CD, 社員CD, 年月日 "
	xSql = xSql & "                ) WK_全体 "
	xSql = xSql & "             ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = WK_全体.作成日時 "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = WK_全体.SESSIONID "
    xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = WK_全体.サーバー名 "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = WK_全体.企業CD "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = WK_全体.社員CD "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = WK_全体.年月日 "
	xSql = xSql & "           LEFT JOIN WE_月給人件費F "
	xSql = xSql & "             ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = WE_月給人件費F.作成日時 "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = WE_月給人件費F.SESSIONID "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = WE_月給人件費F.企業CD "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = WE_月給人件費F.社員CD "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 >= WE_月給人件費F.月度開始日 "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 <= WE_月給人件費F.月度終了日 "
	xSql = xSql & "           LEFT JOIN VM_店舗別勤怠設定 "
	xSql = xSql & "             ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD = VM_店舗別勤怠設定.店舗CD "
	xSql = xSql & "           LEFT JOIN M_社員 "
	xSql = xSql & "             ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = M_社員.企業CD "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = M_社員.社員CD "

	xSql = xSql & "          GROUP BY WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD"
	xSql = xSql & "                  ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD"
	xSql = xSql & "                  ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分"
	If CLng(apintHyojiJouken) <> 2 Then
		xSql = xSql & "              ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日"
	End If
	xSql = xSql & "                  ,VM_店舗別勤怠設定.金額計算端数 "
	xSql = xSql & "                  ,VM_店舗別勤怠設定.月給計上 "
	
	xSql = xSql & "                  ,M_社員.給与区分 "
	
	xSql = xSql & "        )TBL_ｼﾌﾄ入力"
	If CLng(apintHyojiJouken) <> 2 Then
		'「年月日」検索の場合
		xSql = xSql & "   LEFT JOIN A_日別売上予算F"
		xSql = xSql & "     ON TBL_ｼﾌﾄ入力.企業CD = A_日別売上予算F.企業CD"
		xSql = xSql & "    AND TBL_ｼﾌﾄ入力.店舗CD = A_日別売上予算F.店舗CD"
		xSql = xSql & "    AND TBL_ｼﾌﾄ入力.年月日 = A_日別売上予算F.売上日"
		xSql = xSql & "   LEFT JOIN A_日別人件費予算F"
		xSql = xSql & "     ON TBL_ｼﾌﾄ入力.企業CD = A_日別人件費予算F.企業CD"
		xSql = xSql & "    AND TBL_ｼﾌﾄ入力.店舗CD = A_日別人件費予算F.店舗CD"
		xSql = xSql & "    AND TBL_ｼﾌﾄ入力.年月日 = A_日別人件費予算F.売上日"
		xSql = xSql & "   LEFT JOIN A_日別売上予測F"
		xSql = xSql & "     ON TBL_ｼﾌﾄ入力.企業CD = A_日別売上予測F.企業CD"
		xSql = xSql & "    AND TBL_ｼﾌﾄ入力.店舗CD = A_日別売上予測F.店舗CD"
		xSql = xSql & "    AND TBL_ｼﾌﾄ入力.年月日 = A_日別売上予測F.売上日"
		xSql = xSql & "  GROUP BY A_日別売上予算F.金額 "
		xSql = xSql & "         , A_日別人件費予算F.金額 "
		xSql = xSql & "         , A_日別売上予測F.金額 "
	End If


	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCount,xData,False)	
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetTotalData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		Case SQL_DATA_NONE
		'データ無し
			aplngTotalWorkTime(xIdx)          = 0	'総労働時間(合計/社員/PA)
			aplngShiftJinkenhi(xIdx)          = 0	'ｼﾌﾄ人件費(合計/社員/PA)
			aplngShiftJinkenRitu_Yosan(xIdx)  = 0	'ｼﾌﾄ人件費率[予算](合計/社員/PA)
			aplngShiftJinkenRitu_Yosoku(xIdx) = 0	'ｼﾌﾄ人件費率[予測](合計/社員/PA)
		Case SQL_SUCCESS
		'データ有り
			aplngTotalWorkTime(xIdx)          = xData(0,0)	'総労働時間(合計/社員/PA)
			aplngShiftJinkenhi(xIdx)          = xData(1,0)	'ｼﾌﾄ人件費(合計/社員/PA)
			If CLng(apintHyojiJouken) <> 2 Then
				'「年月日」検索の場合
				aplngUriage_Yosan                 = xData(2,0)	'売上[予算]
				aplngJinkenhi                     = xData(3,0)	'人件費
				aplngJinkenRitu_Yosan             = xData(4,0)	'人件費率[予算]
				aplngShiftJinkenRitu_Yosan(xIdx)  = xData(5,0)	'ｼﾌﾄ人件費率[予算](合計/社員/PA)
				aplngUriage_Yosoku                = xData(6,0)	'売上[予測]
				aplngJinkenRitu_Yosoku            = xData(7,0)	'人件費率[予測]
				aplngShiftJinkenRitu_Yosoku(xIdx) = xData(8,0)	'ｼﾌﾄ人件費率[予測](合計/社員/PA)
			End If
	End Select
Next

	afGetTotalData = True

End Function
%>

<%
Function afGetAlertData()
'************************************************************************
'*  関数名　　: Function afGetAlertData() 
'*  機能概要　: 警告条件データを取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xWhereTime		'時間指定条件文
Dim xWhereWorkTime	'労働時間条件文
Dim xWhereRestTime	'休憩時間条件文
Dim xWhereText
Dim xIdx

	afGetAlertData = False

	'条件文を初期化
	xWhereTime     = ""
	xWhereWorkTime = ""
	xWhereRestTime = ""
	'** 時間指定が入力された場合 **
	If apstrTimeFrom <> "" Or apstrTimeTo <> "" Then
		xWhereTime = "MAX(時間指定ﾌﾗｸﾞ) > 0"
	End If
	'** 労働時間が入力された場合 **
	If apstrWorkTimeFrom <> "" Or apstrWorkTimeTo <> "" Then
		xWhereWorkTime = "MAX(労働時間ﾌﾗｸﾞ) > 0"
	End If
	'** 休憩時間が入力された場合 **
	If apstrRestTime <> "" Then
		xWhereRestTime = "MAX(休憩時間ﾌﾗｸﾞ) > 0"
	End If
	'WHERE部
	xWhereText = " HAVING MAX(時間指定ﾌﾗｸﾞ) + MAX(労働時間ﾌﾗｸﾞ) + MAX(休憩時間ﾌﾗｸﾞ) > 0"
	If xWhereTime <> "" Or xWhereWorkTime <> "" Or xWhereRestTime <> "" Then
		'①条件式が存在
		xWhereText = " HAVING "
		If xWhereTime <> "" Then
			'②時間指定条件が存在
			xWhereText = xWhereText & xWhereTime
			If xWhereWorkTime = "" And xWhereRestTime = "" Then
				'③労働時間・休憩時間条件がどちらも無し

			ElseIf xWhereWorkTime <> "" And xWhereRestTime <> "" Then
				'③労働時間・休憩時間条件が存在
				xWhereText = xWhereText & " OR (" & xWhereWorkTime & " AND " & xWhereRestTime & ")"
			Else
				'③労働時間・休憩時間どちらか存在
				xWhereText = xWhereText & " OR " & xWhereWorkTime & xWhereRestTime
			End If
		Else
			'②時間指定条件が無し
			If xWhereWorkTime <> "" And xWhereRestTime <> "" Then
				'③労働時間・休憩時間条件が存在
				xWhereText = xWhereText & xWhereWorkTime & " AND " & xWhereRestTime
			Else
				'③労働時間・休憩時間どちらか存在
				xWhereText = xWhereText & xWhereWorkTime & xWhereRestTime
			End If
		End If
	End If

	xSql = ""
	xSql = xSql & " SELECT 企業CD,社員CD,年月日"
	xSql = xSql & "       ,MAX(時間指定ﾌﾗｸﾞ) AS 時間指定ﾌﾗｸﾞ"
	xSql = xSql & "       ,MAX(労働時間ﾌﾗｸﾞ) AS 労働時間ﾌﾗｸﾞ"
	xSql = xSql & "       ,MAX(休憩時間ﾌﾗｸﾞ) AS 休憩時間ﾌﾗｸﾞ"
	xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
	xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionId & "'"
    xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & aplngSelKigyoCd
	xSql = xSql & "  GROUP BY 企業CD,社員CD,年月日"
	xSql = xSql & xWhereText
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,aplngAlertCount,apstrAlertData,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetAlertData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
	End Select

	afGetAlertData = True

End Function
%>

<%
Function afGetHoliday()
'************************************************************************
'*  関数名　　: Function afGetHoliday() 
'*  機能概要　: 祝日データを取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetHoliday = False

	xSql = " SELECT 年月日 FROM M_祝祭日 "
	xSql = xSql & " WHERE 年月日 >= '" & apstrDateFrom & "'"
	xSql = xSql & "   AND 年月日 <= '" & apstrDateTo & "'"
	Select Case cfMkArraySearchData(xSql, aplngHolidayCount, apstrHolidayData, False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetHoliday(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
	End Select

	afGetHoliday = True

End Function
%>

<%
Function afGetMailSendList()
'************************************************************************
'*  関数名      : Function afGetMailSendList()
'*  機能概要    : メール送信者データを取得
'*  引数        : 無し
'*  戻り値      : True:処理成功 / False:処理失敗
'*  備考        : 
'*  更新履歴    : Rev 12.9.14  新規作成 by 神田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.8.24  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 21.8.4   No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
Dim xSql
Dim xIdx

	afGetMailSendList = False

	xSql = ""
	xSql = xSql & " SELECT M_社員.企業CD "
	xSql = xSql & "      , M_社員.表示用社員CD "
	xSql = xSql & "      , M_社員.氏名 "
	xSql = xSql & "      , CASE WHEN M_社員.社員区分=0 THEN '社' ELSE CASE WHEN M_社員.社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END AS 区分 "
    If apblnUseAppApply Then
        'アプリ通知対応の場合
        xSql = xSql & " , CASE WHEN ISNULL(M_社員.ﾒｰﾙｱﾄﾞﾚｽ,'') > ''"
        xSql = xSql & "          OR (EXISTS (SELECT * FROM [M_APPパスワード] WITH(NOLOCK)"
        xSql = xSql & "                       WHERE [M_APPパスワード].[企業CD] = M_社員.企業CD"
        xSql = xSql & "                         AND [M_APPパスワード].[社員CD] = M_社員.社員CD)"
        xSql = xSql & "              AND"
        xSql = xSql & "              EXISTS (SELECT * FROM [Z_APPログオン情報] WITH(NOLOCK)"
        xSql = xSql & "                       WHERE [Z_APPログオン情報].[企業CD] = M_社員.企業CD"
        xSql = xSql & "                         AND [Z_APPログオン情報].[社員CD] = M_社員.社員CD"
        xSql = xSql & "                         AND [Z_APPログオン情報].[FCMトークン] > '')"
        xSql = xSql & "             )"
        xSql = xSql & "   THEN '' ELSE 'disabled' END AS ﾁｪｯｸ可否 "
    Else
	xSql = xSql & "      , CASE WHEN ISNULL(M_社員.ﾒｰﾙｱﾄﾞﾚｽ,'') = '' THEN 'disabled' ELSE '' END AS ﾁｪｯｸ可否 "
    End If
	xSql = xSql & "      , CASE WHEN MIN(WK_社員.ｼﾌﾄﾌﾗｸﾞ) = 0 "
	xSql = xSql & "                  AND MAX(WK_社員.ｼﾌﾄﾌﾗｸﾞ) = 1 "
	xSql = xSql & "                  AND ISNULL(M_社員.ﾒｰﾙｱﾄﾞﾚｽ, '') <> '' THEN 'checked' ELSE '' END AS ﾁｪｯｸ有 "
	xSql = xSql & "      , CASE WHEN ( CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateFrom & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END <> " & aplngSelTenpoCd
	xSql = xSql & "                    AND "
	xSql = xSql & "                    CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END <> " & aplngSelTenpoCd
	xSql = xSql & "                  ) "
	If aplngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & "                OR "
		xSql = xSql & "              ( CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateFrom & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END <> " & aplngSelBusyoCd
		xSql = xSql & "                AND "
		xSql = xSql & "                CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END <> " & aplngSelBusyoCd
		xSql = xSql & "              ) "
	End If
	xSql = xSql & "             THEN 1 ELSE 0 END AS 応援ﾌﾗｸﾞ "

	xSql = xSql & "   FROM M_社員 "
	xSql = xSql & "  INNER JOIN "
	xSql = xSql & "      ( SELECT 企業CD "
	xSql = xSql & "             , 社員CD "
	xSql = xSql & "             , 0 AS ｼﾌﾄﾌﾗｸﾞ "
	xSql = xSql & "          FROM M_社員 "
	xSql = xSql & "         WHERE 企業CD = " & aplngSelKigyoCd
	xSql = xSql & "           AND ( CASE WHEN 新店舗開始日 <= '" & apstrDateFrom & "' THEN 新店舗CD ELSE 店舗CD END = " & aplngSelTenpoCd
	xSql = xSql & "                 OR "
	xSql = xSql & "                 CASE WHEN 新店舗開始日 <= '" & apstrDateTo & "' THEN 新店舗CD ELSE 店舗CD END = " & aplngSelTenpoCd
	xSql = xSql & "               ) "
	If aplngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & "       AND ( CASE WHEN 新店舗開始日 <= '" & apstrDateFrom & "' THEN 新部署CD ELSE 部署CD END = " & aplngSelBusyoCd
		xSql = xSql & "             OR "
		xSql = xSql & "             CASE WHEN 新店舗開始日 <= '" & apstrDateTo & "' THEN 新部署CD ELSE 部署CD END = " & aplngSelBusyoCd
		xSql = xSql & "           ) "
	End If
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT 企業CD "
	xSql = xSql & "             , 社員CD "
	xSql = xSql & "             , 1 AS ｼﾌﾄﾌﾗｸﾞ "
	xSql = xSql & "          FROM E_人員配置F "
	xSql = xSql & "         WHERE 企業CD = " & aplngSelKigyoCd
	xSql = xSql & "           AND 店舗CD = " & aplngSelTenpoCd
	If aplngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & "       AND 部署CD = " & aplngSelBusyoCd
	End If
	xSql = xSql & "           AND 年月日 BETWEEN '" & apstrDateFrom & "' AND '" & apstrDateTo & "' "
	xSql = xSql & "      ) WK_社員 "
	xSql = xSql & "     ON M_社員.企業CD = WK_社員.企業CD "
	xSql = xSql & "    AND M_社員.社員CD = WK_社員.社員CD "
	xSql = xSql & "   LEFT JOIN M_店舗 "
	xSql = xSql & "     ON M_社員.企業CD = M_店舗.企業CD "
	xSql = xSql & "    AND CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = M_店舗.店舗CD "

    'M_勤怠基本.部署管理単位：店舗単位の場合のみ
    If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	    xSql = xSql & "  LEFT JOIN M_店舗部署設定 "
	    xSql = xSql & "   ON M_社員.企業CD = M_店舗部署設定.企業CD"
	    xSql = xSql & "  AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)= M_店舗部署設定.店舗CD"
	    xSql = xSql & "  AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END)= M_店舗部署設定.部署CD"
    End If

	xSql = xSql & "  WHERE M_社員.企業CD = " & aplngSelKigyoCd
	xSql = xSql & "    AND M_社員.入社年月日 <= '" & apstrDateTo & "'"
	xSql = xSql & "    AND M_社員.退社年月日 >= '" & apstrDateFrom & "'"
	xSql = xSql & "    AND (WK_社員.ｼﾌﾄﾌﾗｸﾞ = 0 or M_社員.応援区分 = 1)"
	If CStr(aplngSyainCd) <> "" Then
		xSql = xSql & " AND M_社員.社員CD = " & aplngNaibuSyainCd
	End If
    '社員区分
    Select Case CLng(aplngSyainKbn)
    Case 0
	    '社員
        xSql = xSql & "AND M_社員.社員区分 = 0 "
    Case 1
	    'PA
	    xSql = xSql & "AND M_社員.社員区分 IN (1, 2) "
    End Select
	If IsArray(apstrKanriKubun) = True Then
		For xIdx = 0 To Ubound(apstrKanriKubun)
			xSql = xSql & " AND (M_社員.管理区分  = " & Trim(apstrKanriKubun(xIdx))
			xSql = xSql & "   OR M_社員.管理区分2 = " & Trim(apstrKanriKubun(xIdx))
			xSql = xSql & "   OR M_社員.管理区分3 = " & Trim(apstrKanriKubun(xIdx)) & ")"
		Next
	End If
	If CStr(apstrBirthDay) <> "3" Then
		'18歳未満・18歳以上の場合
		xSql = xSql & " AND CASE WHEN M_社員.生年月日 = '9999/99/99' THEN 0"
		xSql = xSql & "          ELSE CASE WHEN CONVERT(VARCHAR,DATEADD(year,18,M_社員.生年月日),111) <= '" & apstrDateTo & "' THEN 2"
		xSql = xSql & "                    ELSE 1 "
		xSql = xSql & "               END"
		xSql = xSql & "     END = " & CLng(apstrBirthDay)
	End If
	If CStr(apintFcMode) = "1" Then
		'FCｼﾞｰ ﾛｸﾞｲﾝ時
		xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD = " & Session("wk_ComCD")
	End If
	'GROUP BY
	xSql = xSql & "  GROUP BY M_社員.企業CD "
	xSql = xSql & "         , M_社員.社員CD "
	xSql = xSql & "         , M_社員.表示用社員CD "
	xSql = xSql & "         , M_社員.氏名 "
	xSql = xSql & "         , M_社員.社員区分 "
	xSql = xSql & "         , M_社員.ﾒｰﾙｱﾄﾞﾚｽ "
	xSql = xSql & "         , M_社員.新店舗開始日 "
	xSql = xSql & "         , M_社員.新店舗CD "
	xSql = xSql & "         , M_社員.店舗CD "
	xSql = xSql & "         , M_社員.新部署CD "
	xSql = xSql & "         , M_社員.部署CD "
	xSql = xSql & "         , M_社員.社員区分 "
    If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	    xSql = xSql & "         , M_店舗部署設定.部署表示順 "
    End If

	'ORDER BY
	xSql = xSql & "  ORDER BY "
	If CStr(apintSort) = "1" Then
	'入力順
		'  シフト有⇒選択店舗CD⇒選択部署CD⇒社員区分⇒社員CD
		xSql = xSql & "       MAX(WK_社員.ｼﾌﾄﾌﾗｸﾞ) DESC "
		xSql = xSql & "     , CASE WHEN CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd & " THEN 0 ELSE 1 END "
		
         If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	        xSql = xSql & "          ,ISNULL(M_店舗部署設定.部署表示順,9999) "
        End If   
        If aplngSelBusyoCd <> "NOSELECT" Then
			'選択部署を優先
			xSql = xSql & " , CASE WHEN CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aplngSelBusyoCd & " THEN 0 ELSE 1 END "
		Else
			'部署CD順に
			xSql = xSql & " , CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END "
		End If
	Else
	'部署順
        If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
	        xSql = xSql & "          ISNULL(M_店舗部署設定.部署表示順,9999), "
        End If
		'  選択部署CD⇒選択店舗CD⇒社員区分⇒社員CD
		If aplngSelBusyoCd <> "NOSELECT" Then
			'選択部署を優先
			xSql = xSql & "   CASE WHEN CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aplngSelBusyoCd & " THEN 0 ELSE 1 END "
		Else
			'部署CD順に
			xSql = xSql & "   CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END "
		End If
		xSql = xSql & "     , CASE WHEN CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd & " THEN 0 ELSE 1 END "
	End If
	xSql = xSql & "         , M_社員.社員区分"
	xSql = xSql & "         , M_社員.表示用社員CD"
	Select Case cfMkArraySearchData(xSql, aplngMailSendCount, apstrMailSendData, False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetMailSendList(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		Case SQL_DATA_NONE
		'データ無し
			Call asMakeHtml_Error(14)
			Exit Function
	End Select

	afGetMailSendList = True

End Function
%>

<%
Function afKoushinEKintaiFileFromWork_TEF060()
'************************************************************************
'*  関数名　　: Function afKoushinEKintaiFileFromWork_TEF060()
'*  機能概要　: ﾜｰｸからの更新処理(E_勤怠F・E_応援F) ｼﾌﾄ入力用
'*  引数　　　: なし
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 14.9.22 新規作成 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xIdx
Dim xRow
Dim xSql
Dim xCount
Dim xData()
Const CON_KIGYO   = 0	'企業CD
Const CON_M_TENPO = 1	'所属店舗CD
Const CON_M_BUSHO = 2	'所属部署CD
Const CON_TENPO   = 3	'店舗CD
Const CON_BUSHO   = 4	'部署CD
Const CON_SHAIN   = 5	'社員CD
Const CON_DATE    = 6	'年月日
Const CON_KINMU   = 7	'勤務区分
Const CON_SHUKKIN = 8	'出勤時間
Const CON_TAIKIN  = 9	'退勤時間
Const CON_COUNT   = 10	'ｼﾌﾄ件数
Const CON_KIHON_H = 11	'基本勤務時間
Const CON_PATTERN_CD = 12 'ｼﾌﾄﾊﾟﾀｰﾝCD
Const CON_EK_PATTERN_CD = 13 'ｼﾌﾄﾊﾟﾀｰﾝCD(E_勤怠F)
Const CON_EO_PATTERN_CD = 14 'ｼﾌﾄﾊﾟﾀｰﾝCD(E_応援F)
Const CON_JITENPO_COUNT = 15 '自店舗ｼﾌﾄ件数
Dim xKintaiData()	'勤怠登録ﾃﾞｰﾀ配列
Const CON_K_KIGYO = 0	'企業CD
Const CON_K_SHAIN = 1	'社員CD
Const CON_K_DATE  = 2	'年月日
Const CON_K_TENPO = 3	'店舗CD
Const CON_K_BUSHO = 4	'部署CD
Const CON_K_KINMU = 5	'勤務区分
Const CON_K_SHUKKIN = 6	'出勤時間
Const CON_K_TAIKIN  = 7	'退勤時間
Const CON_K_REST1_S = 8	'休憩1開始時間
Const CON_K_REST1_E = 9	'休憩1終了時間
Const CON_K_REST2_S = 10'休憩2開始時間
Const CON_K_REST2_E = 11'休憩2終了時間
Const CON_K_REST3_S = 12'休憩3開始時間
Const CON_K_REST3_E = 13'休憩3終了時間
Const CON_K_OUEN_FLG= 14'応援ﾌﾗｸﾞ[0:勤怠 / 1:応援]
Const CON_K_KIHON_H = 15'基本勤務時間
Const CON_K_PATTERN_CD = 16 'ｼﾌﾄﾊﾟﾀｰﾝCD
Const CON_K_MAX_IDX = 16
Dim xOuenData()		'応援登録ﾃﾞｰﾀ配列
Const CON_O_KIGYO = 0	'企業CD
Const CON_O_SHAIN = 1	'社員CD
Const CON_O_DATE  = 2	'年月日
Const CON_O_TENPO = 3	'店舗CD
Const CON_O_BUSHO = 4	'部署CD
Const CON_O_START = 5	'応援開始時間
Const CON_O_END   = 6	'応援終了時間
Const CON_O_MAX_IDX = 6
Dim xBackShainCd	'前回社員CD
Dim xBackDate		'前回年月日
Dim xKintaiCount	'
Dim xShainStartRow	'
Dim xShainIdx
Dim xShukkin		'出勤時間
Dim xTaikin			'退勤時間
Dim Rest1_Start		'休憩1開始時間
Dim Rest1_End		'休憩1終了時間
Dim Rest2_Start		'休憩2開始時間
Dim Rest2_End		'休憩2終了時間
Dim Rest3_Start		'休憩3開始時間
Dim Rest3_End		'休憩3終了時間
Dim xRestMaxFlg		'休憩時間ﾌﾗｸﾞ[True:休憩4つ以上 / False:休憩3つ以下]
Dim xRoudouTime		'実労働時間
Dim xAllRestTime	'全休憩時間
Dim xZangyouTime	'残業時間

On Error Resume Next

	afKoushinEKintaiFileFromWork_TEF060 = False

	'●●更新するデータを取得●●
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属部署CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & ",ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分,2) AS 勤務区分 "
	xSql = xSql & ",ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間,'') AS 出勤時間 "
	xSql = xSql & ",ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.退勤時間,'') AS 退勤時間 "
	xSql = xSql & ",ISNULL(WE_出勤.ｼﾌﾄ件数,0) AS ｼﾌﾄ件数"
	xSql = xSql & "      , CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN "
	xSql = xSql & "                       基本勤務時間7 "
	xSql = xSql & "             ELSE CASE WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 1 THEN 基本勤務時間0 "
	xSql = xSql & "                       WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 2 THEN 基本勤務時間1 "
	xSql = xSql & "                       WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 3 THEN 基本勤務時間2 "
	xSql = xSql & "                       WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 4 THEN 基本勤務時間3 "
	xSql = xSql & "                       WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 5 THEN 基本勤務時間4 "
	xSql = xSql & "                       WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 6 THEN 基本勤務時間5 "
	xSql = xSql & "                       WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 7 THEN 基本勤務時間6 "
	xSql = xSql & "                  END "
	xSql = xSql & "        END AS 基本勤務時間 "
	xSql = xSql & ",ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝCD,0) AS ｼﾌﾄﾊﾟﾀｰﾝCD "
	xSql = xSql & ",ISNULL(E_勤怠F.ｼﾌﾄﾊﾟﾀｰﾝCD, 0) AS 勤怠ｼﾌﾄﾊﾟﾀｰﾝCD "
	xSql = xSql & ",ISNULL(E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD, 0) AS 応援ｼﾌﾄﾊﾟﾀｰﾝCD "
	xSql = xSql & ",ISNULL(WE_自店舗出勤.自店舗ｼﾌﾄ件数,0) AS 自店舗ｼﾌﾄ件数"
	xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	'JOIN(ｼﾌﾄ件数取得)
	xSql = xSql & "   LEFT JOIN ( SELECT SESSIONID "
	xSql = xSql & "                    , 作成日時 "
	xSql = xSql & "                    , サーバー名 "
	xSql = xSql & "                    , 企業CD "
	xSql = xSql & "                    , 社員CD "
	xSql = xSql & "                    , 年月日 "
	xSql = xSql & "                    , COUNT(社員CD) AS ｼﾌﾄ件数 "
	xSql = xSql & "                 FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "                WHERE 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "                  AND SESSIONID = '" & apstrSessionId & "'"
    xSql = xSql & "                  AND サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "                  AND ISNULL(出勤時間,'') <> '' "
	xSql = xSql & "                GROUP BY 作成日時 "
	xSql = xSql & "                       , SESSIONID "
	xSql = xSql & "                       , サーバー名 "
	xSql = xSql & "                       , 企業CD "
	xSql = xSql & "                       , 社員CD "
	xSql = xSql & "                       , 年月日 "
	xSql = xSql & "             ) WE_出勤 "
	xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = WE_出勤.作成日時 "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = WE_出勤.SESSIONID "
    xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = WE_出勤.サーバー名"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = WE_出勤.企業CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = WE_出勤.社員CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = WE_出勤.年月日 "
	'JOIN(社員ﾏｽﾀ)
	xSql = xSql & "   LEFT JOIN M_社員 "
	xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = M_社員.社員CD "
	'JOIN(祝祭日ﾏｽﾀ)
	xSql = xSql & "   LEFT JOIN M_祝祭日 "
	xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = M_祝祭日.年月日 "
	'JOIN(VM_店舗別勤怠設定)
	xSql = xSql & "   LEFT JOIN VM_店舗別勤怠設定 "
	xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD = VM_店舗別勤怠設定.店舗CD "
	'JOIN(E_勤怠F)
	xSql = xSql & "   LEFT JOIN E_勤怠F "
	xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = E_勤怠F.企業CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = E_勤怠F.社員CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = E_勤怠F.年月日 "
	'JOIN(E_応援F)
	xSql = xSql & "   LEFT JOIN (SELECT 企業CD, 社員CD, 年月日, 店舗CD, 部署CD,ｼﾌﾄﾊﾟﾀｰﾝCD "
	xSql = xSql & "               FROM E_応援F "
	xSql = xSql & "              GROUP BY 企業CD, 社員CD, 年月日, 店舗CD, 部署CD, ｼﾌﾄﾊﾟﾀｰﾝCD "
	xSql = xSql & "             ) E_応援F "
	xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = E_応援F.企業CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = E_応援F.社員CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = E_応援F.年月日 "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD = E_応援F.店舗CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD = E_応援F.部署CD "
	'JOIN(自店舗ｼﾌﾄ件数取得)
	xSql = xSql & "   LEFT JOIN ( SELECT 作成日時 "
	xSql = xSql & "                    , SESSIONID "
	xSql = xSql & "                    , サーバー名 "
	xSql = xSql & "                    , 企業CD "
	xSql = xSql & "                    , 社員CD "
	xSql = xSql & "                    , 年月日 "
	xSql = xSql & "                    , COUNT(社員CD) AS 自店舗ｼﾌﾄ件数 "
	xSql = xSql & "                 FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "                WHERE 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "                  AND SESSIONID = '" & apstrSessionId & "'"
    xSql = xSql & "                  AND サーバー名 = '" & cfGetServerName() & "'"
    xSql = xSql & "                  AND 店舗CD = 所属店舗CD"
    xSql = xSql & "                  AND 部署CD = 所属部署CD"
	xSql = xSql & "                  AND ISNULL(出勤時間,'') <> '' "
	xSql = xSql & "                GROUP BY 作成日時 "
	xSql = xSql & "                       , SESSIONID "
	xSql = xSql & "                       , サーバー名 "
	xSql = xSql & "                       , 企業CD "
	xSql = xSql & "                       , 社員CD "
	xSql = xSql & "                       , 年月日 "
	xSql = xSql & "             ) WE_自店舗出勤 "
	xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = WE_自店舗出勤.作成日時 "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = WE_自店舗出勤.SESSIONID "
    xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = WE_自店舗出勤.サーバー名"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = WE_自店舗出勤.企業CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = WE_自店舗出勤.社員CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = WE_自店舗出勤.年月日 "

	'WHERE
	xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionId & "'"
    xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
	'ORDER BY
	xSql = xSql & "  ORDER BY WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD "
	xSql = xSql & "         , WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD "
	xSql = xSql & "         , WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "         , CASE WHEN ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間,'') = '' THEN '' "
	xSql = xSql & "                ELSE CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間 < VM_店舗別勤怠設定.開始時間 "
	xSql = xSql & "                          THEN CONVERT(varchar,CONVERT(int,LEFT(WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間,2)) + 24) + RIGHT(WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間,3) "
	xSql = xSql & "                          ELSE WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間 "
	xSql = xSql & "                     END "
	xSql = xSql & "           END "
	Select Case cfMkArraySearchData(xSql,xCount,xData,False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afKoushinEKintaiFileFromWork_TEF060(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			afKoushinEKintaiFileFromWork_TEF060 = True
			Exit Function
		Case SQL_SUCCESS
    End Select

	'●●登録用データ配列のセット●●
	xBackShainCd = 0
	xBackDate    = ""
	xKintaiCount = 0
	For xIdx = 0 To Ubound(xData,2)
		If CLng(xData(CON_SHAIN,xIdx)) <> xBackShainCd _
		   Or _
		   CStr(xData(CON_DATE,xIdx)) <> xBackDate Then
			'社員・年月日でﾌﾞﾚｲｸ→値の初期化
			xKintaiCount   = 0
			xShainStartRow = cfArrayCount(xKintaiData,2)
			xShukkin       = ""
			xTaikin        = ""
			Rest1_Start    = ""
			Rest1_End      = ""
			Rest2_Start    = ""
			Rest2_End      = ""
			Rest3_Start    = ""
			Rest3_End      = ""
			xRestMaxFlg    = False
		End If

		If CStr(xData(CON_SHUKKIN,xIdx)) <> "" Then
		'** 出勤している **
			'①カウントセット
			xKintaiCount = xKintaiCount + 1

			'②出勤時間のセット
			If CLng(xKintaiCount) = 1 Then
				xShukkin = xData(CON_SHUKKIN,xIdx)
			End If

			'③休憩時間のセット
			If xKintaiCount > 1 Then
				'シフト件数が2件以上
				If CStr(xData(CON_TAIKIN,xIdx-1)) = CStr(xData(CON_SHUKKIN,xIdx)) Then
					'前回退勤時間 = 今回出勤時間
					'休憩無し
				Else
					'前回退勤時間 <> 今回出勤時間
					'休憩有り
					If CStr(Rest1_Start) = "" Then
						'休憩1のセット
						Rest1_Start = xData(CON_TAIKIN,xIdx-1)
						Rest1_End   = xData(CON_SHUKKIN,xIdx)
					Else
						If CStr(Rest2_Start) = "" Then
							'休憩2のセット
							Rest2_Start = xData(CON_TAIKIN,xIdx-1)
							Rest2_End   = xData(CON_SHUKKIN,xIdx)
						Else
							If CStr(Rest3_Start) = "" Then
								'休憩3のセット
								Rest3_Start = xData(CON_TAIKIN,xIdx-1)
								Rest3_End   = xData(CON_SHUKKIN,xIdx)
							Else
								'休憩が4以上
								xRestMaxFlg = True
							End If
						End If
					End If
				End If
			End If

			'④退勤時間のセット
			If CLng(xData(CON_COUNT,xIdx)) = xKintaiCount Then
				xTaikin = xData(CON_TAIKIN,xIdx)
			End If

			'⑤応援データのセット
			If CLng(xData(CON_M_TENPO,xIdx)) <> CLng(xData(CON_TENPO,xIdx)) _
			   Or _
			   CLng(xData(CON_M_BUSHO,xIdx)) <> CLng(xData(CON_BUSHO,xIdx)) Then
				xRow = cfArrayCount(xKintaiData,2)
				ReDim Preserve xKintaiData(CON_K_MAX_IDX,xRow)
				xKintaiData(CON_K_KIGYO,xRow)    = xData(CON_KIGYO,xIdx)	'企業CD
				xKintaiData(CON_K_SHAIN,xRow)    = xData(CON_SHAIN,xIdx)	'社員CD
				xKintaiData(CON_K_DATE,xRow)     = xData(CON_DATE,xIdx)		'年月日
				xKintaiData(CON_K_TENPO,xRow)    = xData(CON_TENPO,xIdx)	'店舗CD
				xKintaiData(CON_K_BUSHO,xRow)    = xData(CON_BUSHO,xIdx)	'部署CD
				xKintaiData(CON_K_KINMU,xRow)    = xData(CON_KINMU,xIdx)	'勤務区分
				xKintaiData(CON_K_SHUKKIN,xRow)  = xData(CON_SHUKKIN,xIdx)	'応援開始時間
				xKintaiData(CON_K_TAIKIN,xRow)   = xData(CON_TAIKIN,xIdx)	'応援終了時間
				xKintaiData(CON_K_REST1_S,xRow)  = ""	'休憩1開始時間
				xKintaiData(CON_K_REST1_E,xRow)  = ""	'休憩1終了時間
				xKintaiData(CON_K_REST2_S,xRow)  = ""	'休憩2開始時間
				xKintaiData(CON_K_REST2_E,xRow)  = ""	'休憩2終了時間
				xKintaiData(CON_K_REST3_S,xRow)  = ""	'休憩3開始時間
				xKintaiData(CON_K_REST3_E,xRow)  = ""	'休憩3終了時間
				xKintaiData(CON_K_OUEN_FLG,xRow) = "1"	'応援ﾌﾗｸﾞ
				xKintaiData(CON_K_KIHON_H,xRow)  = xData(CON_KIHON_H,xIdx)	'基本勤務時間
		        If aplngSelBusyoCd <> "NOSELECT" Then
			        If CStr(xData(CON_TENPO,xIdx)) <> CStr(aplngSelTenpoCd) _
			           Or _
			           CStr(xData(CON_BUSHO,xIdx)) <> CStr(aplngSelBusyoCd) Then
    				    '応援データの場合はE_応援FのｼﾌﾄﾊﾟﾀｰﾝCDを変更しない
    				    xKintaiData(CON_K_PATTERN_CD,xRow) = xData(CON_EO_PATTERN_CD,xIdx)	'ｼﾌﾄﾊﾟﾀｰﾝCD
				    Else
			           '自店舗データの場合はE_応援FのｼﾌﾄﾊﾟﾀｰﾝCDを変更する
				        xKintaiData(CON_K_PATTERN_CD,xRow) = xData(CON_PATTERN_CD,xIdx)	    'ｼﾌﾄﾊﾟﾀｰﾝCD
    			    End If
    			Else
			        If CStr(xData(CON_TENPO,xIdx)) <> CStr(aplngSelTenpoCd) _
			           Or _
			           CStr(xData(CON_BUSHO,xIdx)) <> CStr(xData(CON_M_BUSHO,xIdx)) Then
    				    '応援データの場合はE_応援FのｼﾌﾄﾊﾟﾀｰﾝCDを変更しない
    				    xKintaiData(CON_K_PATTERN_CD,xRow) = xData(CON_EO_PATTERN_CD,xIdx)	'ｼﾌﾄﾊﾟﾀｰﾝCD
				    Else
			           '自店舗データの場合はE_応援FのｼﾌﾄﾊﾟﾀｰﾝCDを変更する
				        xKintaiData(CON_K_PATTERN_CD,xRow) = xData(CON_PATTERN_CD,xIdx)	    'ｼﾌﾄﾊﾟﾀｰﾝCD
    			    End If
    			End If
			End If

			'⑥勤怠データのセット
			If CStr(xShukkin) <> "" And CStr(xTaikin) <> "" Then
				xRow = cfArrayCount(xKintaiData,2)
				ReDim Preserve xKintaiData(CON_K_MAX_IDX,xRow)
				xKintaiData(CON_K_KIGYO,xRow)    = xData(CON_KIGYO,xIdx)	'企業CD
				xKintaiData(CON_K_SHAIN,xRow)    = xData(CON_SHAIN,xIdx)	'社員CD
				xKintaiData(CON_K_DATE,xRow)     = xData(CON_DATE,xIdx)		'年月日
				xKintaiData(CON_K_TENPO,xRow)    = xData(CON_M_TENPO,xIdx)	'所属店舗CD
				xKintaiData(CON_K_BUSHO,xRow)    = xData(CON_M_BUSHO,xIdx)	'所属部署CD
				xKintaiData(CON_K_KINMU,xRow)    = xData(CON_KINMU,xIdx)	'勤務区分
				xKintaiData(CON_K_SHUKKIN,xRow)  = xShukkin		'出勤時間
				xKintaiData(CON_K_TAIKIN,xRow)   = xTaikin		'退勤時間
				xKintaiData(CON_K_REST1_S,xRow)  = Rest1_Start	'休憩1開始時間
				xKintaiData(CON_K_REST1_E,xRow)  = Rest1_End	'休憩1終了時間
				xKintaiData(CON_K_REST2_S,xRow)  = Rest2_Start	'休憩2開始時間
				xKintaiData(CON_K_REST2_E,xRow)  = Rest2_End	'休憩2終了時間
				xKintaiData(CON_K_REST3_S,xRow)  = Rest3_Start	'休憩3開始時間
				xKintaiData(CON_K_REST3_E,xRow)  = Rest3_End	'休憩3終了時間
				xKintaiData(CON_K_OUEN_FLG,xRow) = "0"			'応援ﾌﾗｸﾞ
				xKintaiData(CON_K_KIHON_H,xRow)  = xData(CON_KIHON_H,xIdx)	        '基本勤務時間
		        If aplngSelBusyoCd <> "NOSELECT" Then
			        If CStr(xData(CON_M_TENPO,xIdx)) <> CStr(aplngSelTenpoCd) _
			           Or _
			           CStr(xData(CON_M_BUSHO,xIdx)) <> CStr(aplngSelBusyoCd) Then
				        If CLng(xData(CON_JITENPO_COUNT,xIdx)) = 0 Then
				            '応援の場合で自店舗データが存在しない場合はE_勤怠FのｼﾌﾄﾊﾟﾀｰﾝCDを自由設定にする
				            xKintaiData(CON_K_PATTERN_CD,xRow) = 0
				        Else
    			           '応援の場合はE_勤怠FのｼﾌﾄﾊﾟﾀｰﾝCDは変更しない
				            xKintaiData(CON_K_PATTERN_CD,xRow) = xData(CON_EK_PATTERN_CD,xIdx)	'ｼﾌﾄﾊﾟﾀｰﾝCD(E_勤怠F)
				        End If
                    Else
				        If CLng(xData(CON_JITENPO_COUNT,xIdx)) = 0 Then
    				        '自店舗データが存在しない場合はE_勤怠FのｼﾌﾄﾊﾟﾀｰﾝCDを自由設定にする
    				        xKintaiData(CON_K_PATTERN_CD,xRow) = 0
				        Else
				            xKintaiData(CON_K_PATTERN_CD,xRow) = xData(CON_PATTERN_CD,xIdx)	'ｼﾌﾄﾊﾟﾀｰﾝCD(E_勤怠F)
				        End If
				    End If
                Else
			        If CStr(xData(CON_M_TENPO,xIdx)) <> CStr(aplngSelTenpoCd) Then
				        If CLng(xData(CON_JITENPO_COUNT,xIdx)) = 0 Then
				            '応援の場合で自店舗データが存在しない場合はE_勤怠FのｼﾌﾄﾊﾟﾀｰﾝCDを自由設定にする
				            xKintaiData(CON_K_PATTERN_CD,xRow) = 0
				        Else
    			           '応援の場合はE_勤怠FのｼﾌﾄﾊﾟﾀｰﾝCDは変更しない
				            xKintaiData(CON_K_PATTERN_CD,xRow) = xData(CON_EK_PATTERN_CD,xIdx)	'ｼﾌﾄﾊﾟﾀｰﾝCD(E_勤怠F)
				        End If
                    Else
				        If CLng(xData(CON_JITENPO_COUNT,xIdx)) = 0 Then
    				        '自店舗データが存在しない場合はE_勤怠FのｼﾌﾄﾊﾟﾀｰﾝCDを自由設定にする
    				        xKintaiData(CON_K_PATTERN_CD,xRow) = 0
				        Else
				            xKintaiData(CON_K_PATTERN_CD,xRow) = xData(CON_PATTERN_CD,xIdx)	'ｼﾌﾄﾊﾟﾀｰﾝCD(E_勤怠F)
				        End If
				    End If
			    End If

				'休憩が4回以上ある場合、該当社員の勤怠・応援データの勤務区分を2[公休]にする
				'←レコードを登録しないため
				If xRestMaxFlg = True Then
					For xShainIdx = xShainStartRow To cfArrayCount(xKintaiData,2) - 1
						xKintaiData(CON_K_KINMU,xShainIdx) = 2
					Next
				End If
			End If
		Else
		'** 出勤していない **
			If CLng(xData(CON_COUNT,xIdx)) = 0 Then
				'シフト件数が0件のみデータ作成(※件数が1件以上の場合は、出勤データにまとめられている)
				xRow = cfArrayCount(xKintaiData,2)
				ReDim Preserve xKintaiData(CON_K_MAX_IDX,xRow)
				xKintaiData(CON_K_KIGYO,xRow)    = xData(CON_KIGYO,xIdx)	'企業CD
				xKintaiData(CON_K_SHAIN,xRow)    = xData(CON_SHAIN,xIdx)	'社員CD
				xKintaiData(CON_K_DATE,xRow)     = xData(CON_DATE,xIdx)		'年月日
				xKintaiData(CON_K_TENPO,xRow)    = xData(CON_M_TENPO,xIdx)	'所属店舗CD
				xKintaiData(CON_K_BUSHO,xRow)    = xData(CON_M_BUSHO,xIdx)	'所属部署CD
				xKintaiData(CON_K_KINMU,xRow)    = xData(CON_KINMU,xIdx)	'勤務区分
				xKintaiData(CON_K_SHUKKIN,xRow)  = ""	'出勤時間
				xKintaiData(CON_K_TAIKIN,xRow)   = ""	'退勤時間
				xKintaiData(CON_K_REST1_S,xRow)  = ""	'休憩1開始時間
				xKintaiData(CON_K_REST1_E,xRow)  = ""	'休憩1終了時間
				xKintaiData(CON_K_REST2_S,xRow)  = ""	'休憩2開始時間
				xKintaiData(CON_K_REST2_E,xRow)  = ""	'休憩2終了時間
				xKintaiData(CON_K_REST3_S,xRow)  = ""	'休憩3開始時間
				xKintaiData(CON_K_REST3_E,xRow)  = ""	'休憩3終了時間
				xKintaiData(CON_K_OUEN_FLG,xRow) = "0"	'応援ﾌﾗｸﾞ
				xKintaiData(CON_K_KIHON_H,xRow)  = xData(CON_KIHON_H,xIdx)	'基本勤務時間
				xKintaiData(CON_K_PATTERN_CD,xRow) = "0"                    'ｼﾌﾄﾊﾟﾀｰﾝCD
				xKintaiData(CON_K_E_PATTERN_CD,xRow) = xData(CON_EK_PATTERN_CD,xIdx)	'ｼﾌﾄﾊﾟﾀｰﾝCD(E_勤怠F)
			End If
		End If

		xBackShainCd = CLng(xData(CON_SHAIN,xIdx))
		xBackDate    = CStr(xData(CON_DATE,xIdx))
	Next


	'●●データ削除・登録(E_勤怠F)●●
	xBackShainCd = 0
	xBackDate    = ""
	For xIdx = 0 To cfArrayCount(xKintaiData,2) - 1
		If CLng(xKintaiData(CON_K_SHAIN,xIdx)) <> xBackShainCd _
		   Or _
		   CStr(xKintaiData(CON_K_DATE,xIdx)) <> xBackDate Then
			'社員・年月日でﾌﾞﾚｲｸ→値の初期化

			'削除処理(E_勤怠F)
			xSql = ""
			xSql = xSql & " DELETE FROM E_勤怠F "
			xSql = xSql & "  WHERE 企業CD = " & xKintaiData(CON_K_KIGYO,xIdx)
			xSql = xSql & "    AND 社員CD = " & xKintaiData(CON_K_SHAIN,xIdx)
			xSql = xSql & "    AND 年月日 = '" & xKintaiData(CON_K_DATE,xIdx) & "'"
			'SQL実行
			objConn.EXECUTE xSql
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afKoushinEKintaiFileFromWork_TEF060(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Exit Function
			End If

			'削除処理(E_応援F)
			xSql = ""
			xSql = xSql & " DELETE FROM E_応援F "
			xSql = xSql & "  WHERE 企業CD = " & xKintaiData(CON_K_KIGYO,xIdx)
			xSql = xSql & "    AND 社員CD = " & xKintaiData(CON_K_SHAIN,xIdx)
			xSql = xSql & "    AND 年月日 = '" & xKintaiData(CON_K_DATE,xIdx) & "'"
			'SQL実行
			objConn.EXECUTE xSql
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afKoushinEKintaiFileFromWork_TEF060(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Exit Function
			End If
		End If

		'登録処理(E_勤怠F)
		If CLng(xKintaiData(CON_K_KINMU,xIdx)) <> 2 And CLng(xKintaiData(CON_K_OUEN_FLG,xIdx)) = 0 Then
			'勤務区分 = 2 (公休)は登録しない

			'★★全休憩時間と実労働時間を算出★★
			'  全休憩時間
			xAllRestTime = 0
			xAllRestTime = xAllRestTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_REST1_S,xIdx), xKintaiData(CON_K_REST1_E,xIdx))
			xAllRestTime = xAllRestTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_REST2_S,xIdx), xKintaiData(CON_K_REST2_E,xIdx))
			xAllRestTime = xAllRestTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_REST3_S,xIdx), xKintaiData(CON_K_REST3_E,xIdx))
			'  実労働時間
			xRoudouTime = 0
			xRoudouTime = xRoudouTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_SHUKKIN,xIdx), xKintaiData(CON_K_TAIKIN,xIdx))
			If xAllRestTime = 0 And xRoudouTime = 24 Then
				'24時間勤務で休憩が無い場合、実労働時間は0とする
				xRoudouTime = 0
			Else
				'勤務時間から全休憩時間を引く
				xRoudouTime = xRoudouTime - xAllRestTime
			End If
			'  残業時間
			xZangyouTime = xRoudouTime - xKintaiData(CON_K_KIHON_H,xIdx)
			If xZangyouTime < 0 Then
				xZangyouTime = 0
			End If

			'★★登録処理★★
			xSql = ""
			xSql = xSql & " INSERT INTO E_勤怠F ("
			xSql = xSql & "  企業CD "
			xSql = xSql & ", 社員CD "
			xSql = xSql & ", 年月日 "
			xSql = xSql & ", 店舗CD "
			xSql = xSql & ", 部署CD "
			xSql = xSql & ", 勤務区分 "
			xSql = xSql & ", 出勤時間 "
			xSql = xSql & ", 退勤時間 "
			xSql = xSql & ", 休憩1開始時間 "
			xSql = xSql & ", 休憩1終了時間 "
			xSql = xSql & ", 休憩2開始時間 "
			xSql = xSql & ", 休憩2終了時間 "
			xSql = xSql & ", 休憩3開始時間 "
			xSql = xSql & ", 休憩3終了時間 "
			xSql = xSql & ", 実労働時間 "
			xSql = xSql & ", 全休憩時間 "
			xSql = xSql & ", 残業時間 "
			xSql = xSql & ", ｼﾌﾄﾊﾟﾀｰﾝCD "
			xSql = xSql & ", ﾕｰｻﾞID "
			xSql = xSql & ", 更新日付 "
			xSql = xSql & ") VALUES ("
			xSql = xSql &        xKintaiData(CON_K_KIGYO,xIdx)		'企業CD
			xSql = xSql & ","  & xKintaiData(CON_K_SHAIN,xIdx)		'社員CD
			xSql = xSql & ",'" & xKintaiData(CON_K_DATE,xIdx) & "'"	'年月日
			xSql = xSql & ","  & xKintaiData(CON_K_TENPO,xIdx)		'店舗CD
			xSql = xSql & ","  & xKintaiData(CON_K_BUSHO,xIdx)		'部署CD
			xSql = xSql & ","  & xKintaiData(CON_K_KINMU,xIdx)		'勤務区分
			xSql = xSql & ",'" & xKintaiData(CON_K_SHUKKIN,xIdx) & "'"	'出勤時間
			xSql = xSql & ",'" & xKintaiData(CON_K_TAIKIN,xIdx) & "'"	'退勤時間
			xSql = xSql & ",'" & xKintaiData(CON_K_REST1_S,xIdx) & "'"	'休憩1開始時間
			xSql = xSql & ",'" & xKintaiData(CON_K_REST1_E,xIdx) & "'"	'休憩1終了時間
			xSql = xSql & ",'" & xKintaiData(CON_K_REST2_S,xIdx) & "'"	'休憩2開始時間
			xSql = xSql & ",'" & xKintaiData(CON_K_REST2_E,xIdx) & "'"	'休憩2終了時間
			xSql = xSql & ",'" & xKintaiData(CON_K_REST3_S,xIdx) & "'"	'休憩3開始時間
			xSql = xSql & ",'" & xKintaiData(CON_K_REST3_E,xIdx) & "'"	'休憩3終了時間
			xSql = xSql & ","  & xRoudouTime				'実労働時間
			xSql = xSql & ","  & xAllRestTime				'全休憩時間
			xSql = xSql & ","  & xZangyouTime				'残業時間
			xSql = xSql & ","  & xKintaiData(CON_K_PATTERN_CD,xIdx)		'ｼﾌﾄﾊﾟﾀｰﾝCD
			xSql = xSql & ",'" & Session("LogonID") & "'"	'ﾕｰｻﾞID
			xSql = xSql & ",'" & cfSetDatetime() & "'"		'更新日付
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afKoushinEKintaiFileFromWork_TEF060(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Exit Function
			End If
		End If

		'登録処理(E_応援F)
		If CLng(xKintaiData(CON_K_KINMU,xIdx)) <> 2 And CLng(xKintaiData(CON_K_OUEN_FLG,xIdx)) = 1 Then
			'勤務区分 = 2 (公休)は登録しない

			'★★実労働時間を算出★★
			xRoudouTime = 0
			xRoudouTime = xRoudouTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_SHUKKIN,xIdx), xKintaiData(CON_K_TAIKIN,xIdx))
			If xRoudouTime = 24 Then
				'24時間勤務の場合、実労働時間は0とする
				xRoudouTime = 0
			End If

			'★★登録処理★★
			xSql = ""
			xSql = xSql & " INSERT INTO E_応援F ("
			xSql = xSql & "  企業CD "
			xSql = xSql & ", 社員CD "
			xSql = xSql & ", 年月日 "
			xSql = xSql & ", 店舗CD "
			xSql = xSql & ", 部署CD "
			xSql = xSql & ", 応援開始時間 "
			xSql = xSql & ", 応援終了時間 "
			xSql = xSql & ", 実労働時間 "
			xSql = xSql & ", ｼﾌﾄﾊﾟﾀｰﾝCD "
			xSql = xSql & ", ﾕｰｻﾞID "
			xSql = xSql & ", 更新日付 "
			xSql = xSql & ") VALUES ("
			xSql = xSql &        xKintaiData(CON_K_KIGYO,xIdx)		'企業CD
			xSql = xSql & ","  & xKintaiData(CON_K_SHAIN,xIdx)		'社員CD
			xSql = xSql & ",'" & xKintaiData(CON_K_DATE,xIdx) & "'"	'年月日
			xSql = xSql & ","  & xKintaiData(CON_K_TENPO,xIdx)		'店舗CD
			xSql = xSql & ","  & xKintaiData(CON_K_BUSHO,xIdx)		'部署CD
			xSql = xSql & ",'" & xKintaiData(CON_K_SHUKKIN,xIdx) & "'"	'応援開始時間
			xSql = xSql & ",'" & xKintaiData(CON_K_TAIKIN,xIdx) & "'"	'応援終了時間
			xSql = xSql & ","  & xRoudouTime				'実労働時間
			xSql = xSql & ","  & xKintaiData(CON_K_PATTERN_CD,xIdx)		'ｼﾌﾄﾊﾟﾀｰﾝCD
			xSql = xSql & ",'" & Session("LogonID") & "'"	'ﾕｰｻﾞID
			xSql = xSql & ",'" & cfSetDatetime() & "'"		'更新日付
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afKoushinEKintaiFileFromWork_TEF060(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Exit Function
			End If

		End If

		xBackShainCd = CLng(xKintaiData(CON_K_SHAIN,xIdx))
		xBackDate    = CStr(xKintaiData(CON_K_DATE,xIdx))
	Next


	afKoushinEKintaiFileFromWork_TEF060 = True

End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML()
'*  機能概要　: 明細表示HTML文作成(日別)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xDataHeight

	xDataHeight = 190
	If CLng(apintKensakuJouken) = 3 Then
		xDataHeight = 340
	End If

	'各種設定
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		'PCの場合
		'○ﾃｰﾌﾞﾙ項目高さをｾｯﾄ
		If CStr(apintShinseiYotei) = "0" Then
			'申請非表示
			P_CON_FIELD_HEIGHT = "31px"
		Else
			'申請表示
			P_CON_FIELD_HEIGHT = "50px"
		End If
		'○時間テーブルの設定
		P_CON_TIMETABLE_WIDTH = "1300px"
	Else
		'タブレットの場合
		'○ﾃｰﾌﾞﾙ項目高さをｾｯﾄ
		If CStr(apintShinseiYotei) = "0" Then
			'申請非表示
			P_CON_FIELD_HEIGHT = "32px"
		Else
			'申請表示
			P_CON_FIELD_HEIGHT = "64px"
		End If
		'○時間テーブルの設定
		P_CON_TIMETABLE_WIDTH = "1600px"
	End If

	'共通JavaScript関数
	Call asJavaScript_Meisai()

'HTML文作成
%>



<%'●● 配色説明・予算予測 ●●%>

<%	'配色テーブル・週間シフトリンクを表示%>
<%If apintCopyToShiftCnt > 0 Then %>	
	<table>
	<tr><td style="color:Red;font-weight:bold;">※複写先にシフト入力されているデータが存在します。</td></tr>
	</table>
	<br />
<%End If %>
<%
If CLng(apintKensakuJouken) = 1 Or CLng(apintKensakuJouken) = 2 Then
	'「シフトを作成する/シフトを作成する(複写)」検索時、集計値テーブルを表示
	Call asMakeHtml_ShuuKei()
End If%>

	<br>

<form action="meisai.asp" method="post" name="frmTime" target="_self">
<%'●● "従業員追加"ボタン、年月日等の表示 ●●
Dim xDispStyle1     '従業員追加ボタン表示セル
Dim xDispButton     '従業員追加ボタン
Dim xDispText       'テキスト内容

	Select Case CLng(apintKensakuJouken)
    Case 1, 2
    '「シフトを作成する」,「シフトを作成する（複写）」
        If CLng(apintHyojiJouken) = 1 Then
        '「年月日」検索
            xDispStyle1 = ""
	        xDispButton = ""
	        If CLng(apintKensakuJouken) = 1 Then
    	        xDispText   = apstrDateFrom & "(" & WeekDayName(WeekDay(apstrDateFrom),True) & ")"
    	    Else
    	        xDispText   = apstrDateCopyS & "(" & WeekDayName(WeekDay(apstrDateCopyS),True) & ")"
    	    End If
        Else    
        '「従業員」検索
            xDispStyle1 = ""
	        xDispButton = "style='display:none;'"
	        xDispText   = "(" & apstrShiftData(P_CON_IDX_HYOJISYAINCD, 0) & ")" & apstrShiftData(P_CON_IDX_SYAINNM, 0) & "【" & apstrShiftData(P_CON_IDX_TENPO_NM, 0) & "】"
        End If
    Case 3
    '「警告」検索
        xDispStyle1 = "style='display:none;'"
	End Select
%>
	<div style="width:100%;">
	<table>
	<tr>
	    <td class="cell_left" <%=xDispStyle1%>>
			<input type="button" value="従業員追加" onclick="afShainAddExecute(0);" id="button1" name="button1" <%=xDispButton%>>&nbsp;
	    </td>
	    <td class="cell_left" nowrap <%=xDispStyle1%>>
	        <span style="color: red; font-weight: bold;"><%= xDispText %></span>&nbsp;
	    </td>
	    <td>
	        <img src="<%= G_CON_IMG_BTN_COLOR_DISCRIPTION %>" id="idImgColorDiscription" class="img_button" alt="時間設定色の説明"
	         onclick="asColorDiscription();">&nbsp;
	    </td>
	    <td>
	        <img src="<%= G_CON_IMG_BTN_ALL_APPLY_REFLECTION %>" id="idImgIkkatuHanei" class="img_button" alt="申請一括反映"
	         onclick="afAllApplyReflection();">
	    </td>
<%If CStr(apintPhase) = "3" Then%>
	    <td  class="cell_left" nowrap>
    	    <span style="color: red; font-weight: bold;">※<%= Right(apstrDateSpanFrom,5) %>～<%= Right(apstrDateSpanTo,5) %>のシフトが更新対象となります。</span>
	    </td>
<%End If%>
	</tr>
	</table>
	</div>

<%'●● 明細情報 ●●%>
	<table cellpadding="0" style="margin-bottom:5px;">
	<tr>

		<td>
<%		'■□左上
		'□□
			Call asMakeHtml_HeaderItem()%>
		</td>

		<td valign="bottom">
<%		'□■右上
		'□□
		If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			<div id="divMeisai_Header" style="overflow:hidden;">
<%		Else%>
			<div id="divMeisai_Header">
<%		End If%>
				<%Call asMakeHtml_HeaderTime()%>
			</div>
		</td>

<%		If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'右端余白用%>
		<td rowspan="2">&nbsp;&nbsp;</td>
<%		End If%>

	</tr>
	<tr>
		<td valign="top">
<%		'□□左下
		'■□
		If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			<div id="divMeisai_Data" style="overflow: hidden;height:<%=xDataHeight%>px">
<%		Else%>
			<div id="divMeisai_Data">
<%		End If%>
				<%Call asMakeHtml_DataItem()%>
			</div>
		</td>
		<td>
<%		'□□右下
		'□■
		If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			<div id="divMeisai_Time" style="overflow: scroll;width:300px;height:<%=(xDataHeight + 20)%>px;position:relative" onscroll="asScrollTables();" >
<%		Else%>
			<div id="divMeisai_Time">
<%		End If%>
			<%Call asMakeHtml_DataTime()%>
			</div>
		</td>
	</tr>
	</table>

<%	'共通hidden項目
	Call asCommonHidden()%>

</form>

<%'従業員追加ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳ引渡し項目%>
<form name="frmSubShainAdd">
	<input type="hidden" name="hidKensaku"    value="<%= apintKensakuJouken %>">
	<input type="hidden" name="selKigyo"      value="<%= aplngSelKigyoCd %>">
	<input type="hidden" name="selTenpo"      value="<%= aplngSelTenpoIdx %>">
	<input type="hidden" name="selTenpoCd"    value="<%= aplngSelTenpoCd %>">
	<input type="hidden" name="selBusyo"      value="<%= aplngSelBusyoCd %>">
	<input type="hidden" name="hidDate"       value="<%= apstrDateFrom %>">
	<input type="hidden" name="hidDateCopyTo" value="<%= apstrDateCopyS %>">
	<input type="hidden" name="hidBaseDate"   value="<%= Request("hidKitenbi") %>">
	<input type="hidden" name="hidSessionId"  value="<%= apstrSessionId %>">
	<input type="hidden" name="hidCreateDate" value="<%= apstrCreateDate %>">
	<input type="hidden" name="hidKaisiTime"  value="<%= apstrKaisiTime %>">
</form>

<%	'申請ｺﾒﾝﾄﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳ引渡し項目
	Call asMakeHtml_HiddenToTEF050()%>

<%	'期間シフト入力へ渡すhidden項目の設定
	Call asMakeHtml_HiddenToTEF210() %>

<%
End Sub
%>

<%
Sub asMakeHtml_MailList()
'************************************************************************
'*  関数名      : Sub asMakeHtml_MailList()
'*  機能概要    : 明細表示HTML文作成(メール送信)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.9.14 新規作成 by 神田
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
Dim xIdx
Dim xCellClass

	'共通JavaScript関数
	Call asJavaScript_MeisaiMail()

'HTML文作成
%>

<br>

<table style="margin-bottom:5px; width:500px;">
	<tr>
		<td>
			<img src="<%=G_CON_IMG_BTN_SUB_SELECT_ALL%>" class="img_button img_left" id="btnSelectAll" alt="全選択"/>
			<img src="<%=G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL%>" class="img_button img_left" id="btnSelectCancel" alt="全選択解除"/>
		</td>
	</tr>
</table>

<form name="frmMailList">

<%'●● 明細情報 ●●%>
	<table width="500px">
	<tr>
		<td class="cell_header cell_center"><%= cfIIf(apblnUseAppApply, "通知", "メール") %>送信</td>
		<td class="cell_header cell_center">従業員CD</td>
		<td class="cell_header cell_center">氏名</td>
		<td class="cell_header cell_center">区分</td>
	</tr>
<%	For xIdx = 0 To Ubound(apstrMailSendData, 2)

		xCellClass = "cell_field"
		If CStr(apstrMailSendData(6, xIdx)) = "1" Then
			xCellClass = "cell_ouen"
		End If%>
	<tr>
		<td class="<%=xCellClass%> cell_center">
			<input type="checkbox" name="chkMailSend" value="<%= apstrMailSendData(1, xIdx) %>"
			 <%= apstrMailSendData(4, xIdx) %> <%= apstrMailSendData(5, xIdx) %>>
		</td>
		<td class="<%=xCellClass%> cell_right"><%= apstrMailSendData(1, xIdx) %></td>
		<td class="<%=xCellClass%> cell_left"><%= apstrMailSendData(2, xIdx) %></td>
		<td class="<%=xCellClass%> cell_center"><%= apstrMailSendData(3, xIdx) %></td>
	</tr>
<%	Next%>
	</table>

<%	'共通hidden項目
	Call asCommonHidden()%>

</form>

<%
End Sub
%>

<%
Sub asMakeHtml_ShuuKei()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_ShuuKei()
'*  機能概要　: 集計テーブルHTML文作成(共通)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xTitleDisplay
Dim xDataRowSpan
Dim xHeadColSpan

    If apintKensakuJouken = 1 or apintKensakuJouken = 2 Then
        If apintHyojiJouken = 1 Then
		'「年月日」検索
			xTitleDisplay = ""
			xDataRowSpan  = "rowspan='2'"
			xHeadColSpan  = 13
		Else
		'「従業員」検索
			xTitleDisplay  = "nodisp"
			xDataRowSpan   = ""
			xHeadColSpan   = 7
    	End If
	End If
%>
    <table width="100%">
    <tr>
    <td>
	<table class="tbl_radius tbl_shadow tbl_border" style="border-style:none;" id="idTblShuukei">
		<tr>
			<td colspan="<%= xHeadColSpan %>" class="cell_bar cell_right">
				<img src="<%= G_CON_IMG_BTN_MINIMIZE_TB %>" id="idImgMiniMaxize" class="img_button" alt="集計表を隠します"
				 onclick="asSetShukeiTableMiniMaxize();">
			</td>
		</tr>
		<tr class="trShuukeiMeisai">
			<td class="cell_header" rowspan="2" nowrap><img src="<%= G_CON_IMG_BTN_RECALCULATION %>" alt="再計算" class="img_button" id="idImgReCaluculationBtn"></td>
			<td class="cell_header cell_center <%=xTitleDisplay%>" rowspan="2" nowrap>売上</td>
			<td class="cell_header cell_center <%=xTitleDisplay%>" rowspan="2" nowrap>人件費</td>
			<td class="cell_header cell_center <%=xTitleDisplay%>" rowspan="2" nowrap>人件費率(％)</td>
			<td class="cell_header cell_center" colspan="3" nowrap>総労働時間(h)</td>
			<td class="cell_header cell_center" colspan="3" nowrap>シフト人件費</td>
			<td class="cell_header cell_center <%=xTitleDisplay%>" colspan="3" nowrap>シフト人件費率(％)</td>
		</tr>
		<tr class="trShuukeiMeisai">
			<td class="cell_header cell_center" nowrap>合計</td>
			<td class="cell_header cell_center" nowrap>社員</td>
			<td class="cell_header cell_center" nowrap>PA</td>
			<td class="cell_header cell_center" nowrap>合計</td>
			<td class="cell_header cell_center" nowrap>社員</td>
			<td class="cell_header cell_center" nowrap>PA</td>
			<td class="cell_header cell_center <%=xTitleDisplay%>" nowrap>合計</td>
			<td class="cell_header cell_center <%=xTitleDisplay%>" nowrap>社員</td>
			<td class="cell_header cell_center <%=xTitleDisplay%>" nowrap>PA</td>
		</tr>
		<tr class="trShuukeiMeisai">
			<td class="cell_header cell_center">予算</td>
			<td class="cell_field cell_right <%=xTitleDisplay%>" nowrap><%= cfFormatCommaNumber(aplngUriage_Yosan,0) %></td>			<!--予算・売上-->
			<td class="cell_field cell_right <%=xTitleDisplay%>" rowspan="2" nowrap><%= cfFormatCommaNumber(aplngJinkenhi,0) %></td>	<!--人件費-->
			<td class="cell_field cell_right <%=xTitleDisplay%>" nowrap><%= afFormatHiritsu(aplngJinkenRitu_Yosan) %></td>	<!--予算・人件費率(%)-->

            <!--総労働時間・合計-->
            <td class="cell_field cell_right" <%=xDataRowSpan%> nowrap>
            <%
            If (apintTimeDisp = P_CON_TIMEDISP_10) Then
            '10進表示%> 
                <%= FormatNumber(aplngTotalWorkTime(0),2,-1) %>
            <%
            Else
            '60進表示%>
                <%=cfConvertDecimalToSexagesimal(aplngTotalWorkTime(0))%>
            <%
            End If
            %>
            </td>
            <!--総労働時間・社員-->
			<td class="cell_field cell_right" <%=xDataRowSpan%> nowrap>
            <%
            If (apintTimeDisp = P_CON_TIMEDISP_10) Then
            '10進表示%> 
                <%= FormatNumber(aplngTotalWorkTime(1),2,-1) %>
            <%
            Else
            '60進表示%>
                <%=cfConvertDecimalToSexagesimal(aplngTotalWorkTime(1))%>
            <%
            End If
            %>
			</td>
            <!--総労働時間・PA-->
			<td class="cell_field cell_right" <%=xDataRowSpan%> nowrap>
            <%
            If (apintTimeDisp = P_CON_TIMEDISP_10) Then
            '10進表示%> 
                <%= FormatNumber(aplngTotalWorkTime(2),2,-1) %>
            <%
            Else
            '60進表示%>
                <%=cfConvertDecimalToSexagesimal(aplngTotalWorkTime(2))%>
            <%
            End If
            %>
			</td>	


			<td class="cell_field cell_right" <%=xDataRowSpan%> nowrap><%= cfFormatCommaNumber(aplngShiftJinkenhi(0),0) %></td>		<!--シフト人件費・合計-->
			<td class="cell_field cell_right" <%=xDataRowSpan%> nowrap><%= cfFormatCommaNumber(aplngShiftJinkenhi(1),0) %></td>		<!--シフト人件費・社員-->
			<td class="cell_field cell_right" <%=xDataRowSpan%> nowrap><%= cfFormatCommaNumber(aplngShiftJinkenhi(2),0) %></td>		<!--シフト人件費・PA-->
			<td class="cell_field cell_right <%=xTitleDisplay%>" nowrap><%= afFormatHiritsu(aplngShiftJinkenRitu_Yosan(0)) %></td>	<!--シフト人件費率(%)・予算・合計-->
			<td class="cell_field cell_right <%=xTitleDisplay%>" nowrap><%= afFormatHiritsu(aplngShiftJinkenRitu_Yosan(1)) %></td>	<!--シフト人件費率(%)・予算・社員-->
			<td class="cell_field cell_right <%=xTitleDisplay%>" nowrap><%= afFormatHiritsu(aplngShiftJinkenRitu_Yosan(2)) %></td>	<!--シフト人件費率(%)・予算・PA-->
		</tr>
		<tr class="<%=xTitleDisplay%> trShuukeiMeisai">
			<td class="cell_header cell_center">予測</td>
			<td class="cell_field cell_right" nowrap><%= cfFormatCommaNumber(aplngUriage_Yosoku,0) %></td>					<!--予測・売上-->
			<td class="cell_field cell_right" nowrap><%= afFormatHiritsu(aplngJinkenRitu_Yosoku) %></td>			<!--予測・人件費率(%)-->
			<td class="cell_field cell_right" nowrap><%= afFormatHiritsu(aplngShiftJinkenRitu_Yosoku(0)) %></td>	<!--シフト人件費率(%)・予測・合計-->
			<td class="cell_field cell_right" nowrap><%= afFormatHiritsu(aplngShiftJinkenRitu_Yosoku(1)) %></td>	<!--シフト人件費率(%)・予測・社員-->
			<td class="cell_field cell_right" nowrap><%= afFormatHiritsu(aplngShiftJinkenRitu_Yosoku(2)) %></td>	<!--シフト人件費率(%)・予測・PA-->
		</tr>
	</table>
    </td>
<%	If apblnEnableLinkTEF21 And apintKensakuJouken = 1 Then%>
	    <td valign="top" width="20%">
		    <a href="#" id="idLinkWeekShift" onclick="asClickWeekShiftLink();">期間シフト入力へ遷移</a>
	    </td>
<%	End If%>
    </tr>
	</table>
<%
End Sub
%>

<%
Sub asMakeHtml_HeaderItem()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_HeaderItem()
'*  機能概要　: 項目ヘッダー[左上]HTML文作成(共通)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xIdx
Dim xStyle_1        '全項目表示ボタンセル
Dim xStyle_2        '合計ヘッダテーブル
Dim xStyle_2_h      '合計ヘッダテーブル(合計テーブル表示切替ボタンセル)
Dim xStyle_3        '合計シフト人数セル
Dim xStyle_4        '日数セル
Dim xTitleWidth
Dim xHeaderWidth_1
Dim xKensakuStyle

	If CLng(aplngItemDisplayCnt) = 1 Then
		xHeaderWidth_1 = "100%"
	Else
		xHeaderWidth_1 = "80px"
	End If

	Select Case CLng(apintKensakuJouken)
    Case 1, 2
    '「シフトを作成する」,「シフトを作成する（複写）」
        If CLng(apintHyojiJouken) = 1 Then
		'「年月日」検索
		    If CLng(apintKensakuJouken) = 1 Then
			    xKensakuStyle = "rowspan='3'"
			    xStyle_1 = "rowspan='3' style='width:100px;'"
			Else
			    xKensakuStyle = "rowspan='4'"
			    xStyle_1 = "rowspan='4' style='width:100px;'"
			End If
			xStyle_2 = ""
			xStyle_2_h = "style='height:23px;'"
			xStyle_3 = ""
			xStyle_4 = "style='display:none;'"
        Else    
		'「従業員」検索
			xKensakuStyle = ""
			If CLng(aplngItemDisplayCnt) = 1 Then
				xStyle_1 = "style='display:none;'"
			Else
				xStyle_1 = ""
			End If
			xStyle_2 = "style='display:none;'"
			xStyle_2_h = "style='display:none;'"
			xStyle_3 = "style='display:none;'"
			xStyle_4 = "style='height:25px;'"
        End If
	Case 3
		'「警告」検索
			xKensakuStyle = "style='display:none;'"
			xStyle_1 = ""
			xStyle_2 = "style='display:none;'"
			xStyle_2_h = "style='display:none;'"
			xStyle_3 = "style='display:none;'"
			xStyle_4 = "style='display:none;'"
	End Select

	'テーブル幅をセット
	aplngItemTableWidth = afSetKoumokuWidth(0,0)%>

			<table id="tbl_InfoHeader" width="<%=aplngItemTableWidth%>px">
			<tr>
				<td colspan="<%= CLng(aplngItemDisplayCnt) %>" class="tdHeaderHeight" style="padding:0px;">
				    <table width="100%">
				    <tr>
					    <td class="cell_left" <%=xStyle_1%>>
				            <img src="<%= G_CON_IMG_BTN_ALL_DISPLAY %>" id="idImgAllItemShow" class="img_button" alt="全項目表示">
					    </td>
					    <td class="cell_left" <%=xKensakuStyle%> nowrap>
					        <!--削除すると"必要合計人数"の幅がずれるので残す-->
					    </td>
			            <td class="cell_bar cell_left" id="idLeftTotalHeader" <%=xStyle_2_h%>>
				            <img src="<%= G_CON_IMG_BTN_MINIMIZE_TB %>" id="idImgMiniMaxize_Total" class="img_button" alt="合計表を隠します"
				             onclick="asSetTotalTableMiniMaxize();">
			            </td>
					    <td width="<%= xHeaderWidth_1 %>" class="cell_header tdHeaderHeight cell_center" <%=xStyle_4%> nowrap>日数</td>
				    </tr>
				    <%If xStyle_2 <> "style='display:none;'" Then %>
				    <%If CLng(apintKensakuJouken) = 2 Then %>
				        <tr class="trTotalMeisai">
					        <td width="140" class="cell_header tdHeaderHeight cell_center" <%=xStyle_2%> nowrap>複写元合計シフト人数</td>
				        </tr>
				    <%End If %>
				    <tr class="trTotalMeisai">
					    <td width="140" class="cell_header tdHeaderHeight cell_center" <%=xStyle_2%> nowrap>必要合計人数</td>
				    </tr>
				    <tr class="trTotalMeisai">
					    <td width="140" class="cell_header tdHeaderHeight cell_center" <%=xStyle_3%> nowrap>合計シフト人数</td>
				    </tr>
				    <%End If%>
				    </table>
				</td>
			</tr>
			
			<tr class="trHeader">
<%			'*** 項目名ヘッダ ***
	Dim xDispControlHtml
	Dim xDispControlId
	For xIdx = 0 To Ubound(apstrItemDisplay,1)
		select case Cstr(apstrItemDisplay(xIdx,2))
			case Cstr(P_CON_IDX_SYAINKBN),Cstr(P_CON_IDX_SYAINCD),Cstr(P_CON_IDX_BIRTHDAY),Cstr(P_CON_IDX_KANRI_1),Cstr(P_CON_IDX_RANK),Cstr(P_CON_IDX_HYOUKA),Cstr(P_CON_IDX_SHINSEI),Cstr(P_CON_IDX_KINMUKBN),Cstr(P_CON_IDX_PATTERN)
				xDispControlHtml  = "<div class='right'><img src='" & G_CON_IMG_BTN_CLOSE_MEISAI & "' alt='閉じる' class='img_button' id='imgMeisaiItemClose" & Cstr(apstrItemDisplay(xIdx,3)) & "' /></div>"
				xDispControlId = "idHeaderClosable" & Cstr(apstrItemDisplay(xIdx,3))
			case else
				xDispControlHtml  = ""
				xDispControlId = "idHeaderClosedisable" & xIdx
		end select
		If CStr(apstrItemDisplay(xIdx,1)) <> "0" Then
			xTitleWidth = afSetKoumokuWidth(1, xIdx)
			If CStr(apstrItemDisplay(xIdx,2)) = CStr(P_CON_IDX_SHINSEI) And apintKensakuJouken < 3 Then
			'申請の場合、リンク表示  ※警告の場合はリンク無し%>
				<td class="cell_header cell_center tdHeaderHeight" id="<%=xDispControlId%>" width="<%=xTitleWidth%>%">
					<%=xDispControlHtml%>
					<span class="forLinkText" title="申請コメントの確認ができます。"
					 onclick="asShowShinseiComment();"><%=apstrItemDisplay(xIdx,0)%></span>
				</td>
<%			ElseIf CStr(apstrItemDisplay(xIdx,2)) ="切替" Then%>
				<td class="cell_header cell_center tdHeaderHeight" id="<%=xDispControlId%>" width="<%=xTitleWidth%>%">
				    <span class="spanDescriptionLink forLinkText" onclick="cfShowDescription(this,'Copy_Change')"><%=xDispControlHtml%><%=apstrItemDisplay(xIdx,0)%></span>
				</td>
<%			Else%>
				<td class="cell_header cell_center tdHeaderHeight" id="<%=xDispControlId%>" width="<%=xTitleWidth%>%"><%=xDispControlHtml%><%=apstrItemDisplay(xIdx,0)%></td>
<%			End If
		End If
	Next%>
			</tr>
			</table>
			
			
			
<%
End Sub
%>

<%
Sub asMakeHtml_HeaderTime()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_HeaderTime()
'*  機能概要　: 時間ヘッダー[右上]HTML文作成(共通)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 18.4.12 【保守対応】必要合計人数・合計シフト人数の色付けがされない不具合を修正（help-2401） by 末永
'************************************************************************
Dim xCol
Dim xRow
Dim xIdx
Dim xTemp
Dim xHituyouJinin(47)
Dim xHaichi(47,1)
Dim xHaichiCopy(47,1)
Dim xCopyFromSum    '複写元合計シフト人数の全時間の集計
%>
			<table width="<%= P_CON_TIMETABLE_WIDTH %>">
<%
Select Case CLng(apintKensakuJouken)
Case 1, 2
'「シフトを作成する」,「シフトを作成する（複写）」
If CLng(apintHyojiJouken) = 1 Then
'「年月日」検索 *************************************%>
		    <tr>
			    <td colspan="24" class="cell_bar" style="height:23px;" id="idRightTotalHeader">
			        &nbsp;
			    </td>
		    </tr>
			<tr class="trTotalMeisai">
<%	'必要人員数計算
	For xCol = 0 To P_CON_DAY_HOURS
		xIdx = 0
		xHituyouJinin(xCol) = 0
		Do Until xIdx >= apintJininCnt
			If CLng(apstrJinin(0, xIdx)) < CLng(apstrKaisiTime) Then
				xTemp = CLng(apstrJinin(0, xIdx)) - CLng(apstrKaisiTime) + 24
			Else
				xTemp = CLng(apstrJinin(0, xIdx)) - CLng(apstrKaisiTime)
			End If
			If CLng(xTemp) = CLng(xCol) Then
				If apstrJinin(1, xIdx) <> "" Then
					xHituyouJinin(xCol) = apstrJinin(1, xIdx)
				End If
			End If
			xIdx = xIdx + 1
		Loop
	Next

    If CLng(apintKensakuJouken) = 2 Then
	    '複写元人員数計算
	    xCopyFromSum = 0
	    For xCol = 0 To P_CON_DAY_HOURS
		    xHaichiCopy(xCol, 0) = 0
		    If apintShiftSumNinzuKubun = 0 Then
			    '総時間数換算
			    For xIdx = 0 To P_CON_QUARTER_HOURS
				    For xRow = 0 To cfArrayCount(apstrShiftDataCopyFrom,2)/ 2 - 1
					    If CStr(apstrShiftDataCopyFrom(xCol * 4 + xIdx + P_CON_IDX_LEFTTIME, xRow * 2 + 1)) = "1" Or (CStr(apstrShiftDataCopyFrom(xCol * 4 + xIdx + P_CON_IDX_LEFTTIME, xRow * 2 + 1)) = "2" And aplngSelBusyoCd = "NOSELECT") Then
						    xHaichiCopy(xCol, 0) = xHaichiCopy(xCol, 0) + 1
					    End If
				    Next
			    Next
			    xHaichiCopy(xCol, 0) = Round(xHaichiCopy(xCol, 0) / 4 + 0.49) '切上げ
		    Else
			    '総人数換算
			    For xRow = 0 To cfArrayCount(apstrShiftDataCopyFrom,2)/ 2 - 1
				    For xIdx = 0 To P_CON_QUARTER_HOURS
					    If CStr(apstrShiftDataCopyFrom(xCol * 4 + xIdx + P_CON_IDX_LEFTTIME, xRow * 2 + 1)) = "1" Or (CStr(apstrShiftDataCopyFrom(xCol * 4 + xIdx + P_CON_IDX_LEFTTIME, xRow * 2 + 1)) = "2" And aplngSelBusyoCd = "NOSELECT") Then
						    xHaichiCopy(xCol, 0) = xHaichiCopy(xCol, 0) + 1
						    Exit For
					    End If
				    Next
			    Next
		    End If
		    If CLng(xHaichiCopy(xCol, 0)) < CLng(xHituyouJinin(xCol)) Then
			    xHaichiCopy(xCol, 1) = "red"
		    ElseIf CLng(xHaichiCopy(xCol, 0)) > CLng(xHituyouJinin(xCol)) Then
			    xHaichiCopy(xCol, 1) = "blue"
		    Else
			    xHaichiCopy(xCol, 1) = "black"
		    End If
	    Next
	    For xCol = 0 To P_CON_DAY_HOURS
		    If CLng(xHaichiCopy(xCol,0)) = 0 Then
			    xTemp = "&nbsp;"
		    Else
			    xTemp = CLng(xHaichiCopy(xCol,0))
			    xCopyFromSum = xCopyFromSum + xTemp
		    End If%>
				    <td class="cell_field cell_center tdHeaderHeight">
					    <span id="Font1" style="color:<%=xHaichiCopy(xCol,1)%>"><%=xTemp%></span>
				    </td>
    <%	Next%>
                <input type="hidden" id="hidCopyFromSum" value="<%= xCopyFromSum %>" />
			    </tr>
			<tr class="trTotalMeisai">

<%	End If

	'人員数計算
	For xCol = 0 To P_CON_DAY_HOURS
		xHaichi(xCol, 0) = 0
		If apintShiftSumNinzuKubun = 0 Then
			'総時間数換算
			For xIdx = 0 To P_CON_QUARTER_HOURS
				For xRow = 0 To cfArrayCount(apstrShiftData,2)/ 2 - 1
					If CStr(apstrShiftData(xCol * 4 + xIdx + P_CON_IDX_LEFTTIME, xRow * 2 + 1)) = "1" Or (CStr(apstrShiftData(xCol * 4 + xIdx + P_CON_IDX_LEFTTIME, xRow * 2 + 1)) = "2" And aplngSelBusyoCd = "NOSELECT") Then
						xHaichi(xCol, 0) = xHaichi(xCol, 0) + 1
					End If
				Next
			Next
			xHaichi(xCol, 0) = Round(xHaichi(xCol, 0) / 4 + 0.49) '切上げ
		Else
			'総人数換算
			For xRow = 0 To cfArrayCount(apstrShiftData,2)/ 2 - 1
				For xIdx = 0 To P_CON_QUARTER_HOURS
					If CStr(apstrShiftData(xCol * 4 + xIdx + P_CON_IDX_LEFTTIME, xRow * 2 + 1)) = "1" Or (CStr(apstrShiftData(xCol * 4 + xIdx + P_CON_IDX_LEFTTIME, xRow * 2 + 1)) = "2" And aplngSelBusyoCd = "NOSELECT") Then
						xHaichi(xCol, 0) = xHaichi(xCol, 0) + 1
						Exit For
					End If
				Next
			Next
		End If
		If CLng(xHaichi(xCol, 0)) < CLng(xHituyouJinin(xCol)) Then
			xHaichi(xCol, 1) = "red"
		ElseIf CLng(xHaichi(xCol, 0)) > CLng(xHituyouJinin(xCol)) Then
			xHaichi(xCol, 1) = "blue"
		Else
			xHaichi(xCol, 1) = "black"
		End If
	Next

	For xCol = 0 To P_CON_DAY_HOURS
		If CLng(xHituyouJinin(xCol)) = 0 Then
			xTemp = "&nbsp;"
		Else
			xTemp = CLng(xHituyouJinin(xCol))
		End If%>
				<td class="cell_field cell_center tdHeaderHeight" width="4%">
					<span id="idHNinzu<%=xCol%>" style="color:<%= xHaichi(xCol,1) %>"><%= xTemp %></span>
				</td>
				<input type="hidden" name="hidHituyouNinzu<%=xCol%>" value="<%=xHituyouJinin(xCol)%>">
<%	Next%>
				<td rowspan="3" class="cell_header tdHeaderHeight" width="4%" nowrap style="display:none;">応援</td>
			</tr>

			<tr class="trTotalMeisai">
<%'合計シフト人数
	For xCol = 0 To P_CON_DAY_HOURS
		If CLng(xHaichi(xCol,0)) = 0 Then
			xTemp = "&nbsp;"
		Else
			xTemp = CLng(xHaichi(xCol,0))
		End If%>
				<td class="cell_field cell_center tdHeaderHeight">
					<span id="idNinzu<%=xCol%>" style="color:<%=xHaichi(xCol,1)%>"><%=xTemp%></span>
                    <input type="hidden" id="hidShiftSumNinzuKubun" value="<%= apintShiftSumNinzuKubun %>" />
				</td>
<%	Next%>
			</tr>

<%
Else
'「従業員」検索 *************************************%>
			<tr>
<%	For xCol = 0 To P_CON_DAY_HOURS
		'人員数計算
		xTemp = 0
		For xIdx = 0 To P_CON_QUARTER_HOURS
			For xRow = 0 To cfArrayCount(apstrShiftData,2) / 2 - 1
				If apstrShiftData(xCol*4+xIdx+P_CON_IDX_LEFTTIME,xRow*2+1) = "1" Or _
				  (apstrShiftData(xCol*4+xIdx+P_CON_IDX_LEFTTIME,xRow*2+1) = "2" And aplngSelBusyoCd = "NOSELECT") Then
					xTemp = xTemp + 1
				End If
			Next
		Next
		xTemp = Round(xTemp/4 + 0.49)	'切上げ
		If xTemp = 0 Then
			xTemp = "&nbsp;"
		End If%>
				<td width="4%" id="idNinzu<%=xCol%>" class="cell_field cell_center" style="height:25px;"><%=xTemp%></td>
<%	Next%>
				<td rowspan="2" class="cell_header" width="4%" nowrap style="display:none;height:25px;">応援</td>
			</tr>
<%
End If
End Select
%>


<%'「共通」******************************************%>
			<tr>
<%	'時間ヘッダ
	xCol = CLng(apstrKaisiTime)
	Do %>
				<td class="cell_header cell_center tdHeaderHeight" width="4%"><%=xCol%></td>
<%		xCol = xCol + 1
		If xCol >= 24 Then
			xCol = 0
		End If
	Loop Until CLng(xCol) = CLng(apstrKaisiTime)%>
			</tr>

			</table>
<%
End Sub
%>

<%
Sub asMakeHtml_DataItem()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_DataItem()
'*  機能概要　: 項目データ[左下]HTML文作成(共通)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xCol
Dim xRow
Dim xIdx
Dim xIndex
Dim xClassIdx
Dim xTemp
Dim xOuen
Dim xColorClass
Dim xAlertClass     '警告条件該当者
Dim xBackDate		'前回年月日
Dim xBackTenpoCd	'前回店舗CD
Dim xBackBushoCd	'前回部署CD
Dim xBackAddCd		'前回社員追加順
Dim xWeekDayClassNo '祝日判定
Dim xHeaderColAdd
Dim xHeaderHeightClass
Dim xTitleWidth
Dim xKanriKubun

Dim xCheck          '切替チェックボックスのチェックOnOff
Dim xCheckText      '"元"・"先"
Dim xYusenFlg       '優先表示判定ﾌﾗｸﾞ
Dim xCnt
Dim xCnt2
Dim xYoteiTimeCnt   '申請時間
Dim xTaishoku       '"(退職者)"
Dim xIrekaeText     '入替 or 代替
Dim xOuen_NG        '"応援不可"

	xHeaderColAdd = 0
	If (CLng(apintKensakuJouken) = 1 or CLng(apintKensakuJouken) = 2) and CLng(apintHyojiJouken) = 2 Then
		xHeaderColAdd = 1
	End If

	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		'PCの場合
		xHeaderHeightClass = "tdHeaderColorHeight_PC"
	End If
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄの場合
		xHeaderHeightClass = "tdHeaderColorHeight_TABLET"
	End If
	
	If CLng(apintKensakuJouken) = 2 Then
	    xIrekaeText = "代替"
	Else
	    xIrekaeText = "入替"
	End If
	
	
	xClassIdx = 0
%>

			<table width="<%=aplngItemTableWidth%>px" id="tbl_InfoData">
<%'社員データ
	xBackDate    = ""
	xBackTenpoCd = ""
	xBackBushoCd = ""
	xBackAddCd   = "0"
	For xRow = 0 To cfArrayCount(apstrShiftData,2) / 2 - 1
		'** 年月日ヘッダ **
		If CLng(apintKensakuJouken) = 3 _
		   And _
		   CStr(apstrShiftData(P_CON_IDX_DATE, xRow*2)) <> xBackDate _
		   And _
		   CStr(apstrShiftData(P_CON_IDX_ADD_FLG, xRow*2)) = "0" Then
			'店舗ヘッダ・部署ヘッダ変数をリセット
			xBackTenpoCd = ""
			xBackBushoCd = ""
			
			'祝日かどうか判断
			xWeekDayClassNo = WeekDay(apstrShiftData(P_CON_IDX_DATE,xRow*2))
			For xIndex = 0 To aplngHolidayCount - 1
				If CStr(apstrHolidayData(0,xIndex)) = CStr(apstrShiftData(P_CON_IDX_DATE,xRow*2)) Then
					'祝日の場合
					xWeekDayClassNo = 1
					Exit For
				End If
			Next%>
			<tr>
				<td colspan="<%=(aplngItemDisplayCnt + xHeaderColAdd)%>" class="tdDateHeaderColor <%= xHeaderHeightClass %>" nowrap><%= Right("0" & Datepart("m",apstrShiftData(P_CON_IDX_DATE,xRow*2)),2) & "/" & Right("0" & Datepart("d",apstrShiftData(P_CON_IDX_DATE,xRow*2)),2) %>(<span class="colorWeekday<%=xWeekDayClassNo%>"><%= WeekDayName(WeekDay(apstrShiftData(P_CON_IDX_DATE,xRow*2)),True) %></span>)</td>
			</tr>
<%		End If
		'** 店舗ヘッダ **
		If CStr(apstrShiftData(P_CON_IDX_TENPO, xRow*2)) <> xBackTenpoCd _
		   And _
		   CStr(apintShokuzaiTanni_Tenpo) = "1" _
		   And _
		   CStr(apstrShiftData(P_CON_IDX_ADD_FLG, xRow*2)) = "0" Then%>
			<tr>
				<td colspan="<%=(aplngItemDisplayCnt + xHeaderColAdd)%>" class="tdTenpoHeaderColor <%= xHeaderHeightClass %>" nowrap><%= apstrShiftData(P_CON_IDX_TENPO_NM, xRow*2) %></td>
			</tr>
<%		End If
		'** 部署ヘッダ **
		If ( (CStr(apintShokuzaiTanni_Tenpo) = "1" And CStr(apstrShiftData(P_CON_IDX_TENPO, xRow*2)) <> xBackTenpoCd) _
		    Or _
		    CStr(apstrShiftData(P_CON_IDX_BUSYO, xRow*2)) <> xBackBushoCd) _
		   And _
		   CStr(apintShokuzaiTanni_Busho) = "1" _
		   And _
		   CStr(apstrShiftData(P_CON_IDX_ADD_FLG, xRow*2)) = "0" Then%>
			<tr>
				<td colspan="<%=(aplngItemDisplayCnt + xHeaderColAdd)%>" class="tdBushoHeaderColor <%= xHeaderHeightClass %>" nowrap><%= apstrShiftData(P_CON_IDX_BUSYO_NM, xRow*2) %></td>
			</tr>
<%		End If
		'** 社員追加・変更ヘッダ **
		If CStr(apstrShiftData(P_CON_IDX_ADD_FLG, xRow*2)) = "1" _
		   And _
		   xBackAddCd <> "1" Then%>
			<tr>
				<td colspan="<%=(aplngItemDisplayCnt + xHeaderColAdd)%>" class="tdTenpoHeaderColor <%= xHeaderHeightClass %>" nowrap>従業員追加／<%=xIrekaeText %>分</td>
			</tr>
<%		End If%>
			<tr class="trField" id="trField_<%=xClassIdx%>">
<%		xClassIdx = xClassIdx + 1

		'店舗CD比較
		If CStr(apstrShiftData(P_CON_IDX_TENPO,xRow*2)) = CStr(aplngSelTenpoCd) Then
			'部署CD比較
			If aplngSelBusyoCd <> "NOSELECT" And CStr(apstrShiftData(P_CON_IDX_BUSYO,xRow*2)) <> CStr(aplngSelBusyoCd) Then
				xColorClass = "cell_ouen"
				xOuen = "1"
			Else
				xColorClass = "cell_field"
				xOuen = "0"
			End If
		Else
			xColorClass = "cell_ouen"
			xOuen = "1"
		End If
		
		'警告条件にあてはまるかどうか
		xAlertClass = xColorClass
		If aplngAlertCount > 0 Then
			For xIdx = 0 To Ubound(apstrAlertData,2)
				If ( Cstr(Trim(apstrShiftData(P_CON_IDX_SYAINCD,xRow*2))) = Cstr(Trim(apstrAlertData(1,xIdx))) And Not ((CLng(apintKensakuJouken) = 1 or CLng(apintKensakuJouken) = 2) and CLng(apintHyojiJouken) = 2) ) _
				  Or ( Cstr(Trim(apstrShiftData(P_CON_IDX_DATE,xRow*2))) = Cstr(Trim(apstrAlertData(2,xIdx))) And ((CLng(apintKensakuJouken) = 1 or CLng(apintKensakuJouken) = 2) and CLng(apintHyojiJouken) = 2) ) Then

				'警告条件に当てはまる
					xAlertClass = "cell_Alert"
					Exit For
				End If
			Next
		End If
		For xIdx = 0 To Ubound(apstrItemDisplay,1)
			If CStr(apstrItemDisplay(xIdx,1)) <> "0" Then
				'横幅設定
				xTitleWidth = afSetKoumokuWidth(1, xIdx)

				Select Case CStr(apstrItemDisplay(xIdx,2))
				Case "切替"
			        Select Case CLng(apintCopyToDisplay)
			        Case 0  '複写元表示
			            If CLng(apstrShiftData(P_CON_IDX_FUKUSHAFLG, xRow*2)) = 0 Then
				            xCheck = "Checked"
				            xCheckText = "(元)"
				        Else
				            xCheck = ""
				            xCheckText = "(先)"
				        End If
				    Case Else   '複写先優先表示・申請(休暇)優先・申請優先
			            If CLng(apstrShiftData(P_CON_IDX_FUKUSHAFLG, xRow*2)) = 0 Then
				            xCheck = ""
				            xCheckText = "(元)"
				        Else
				            xCheck = "Checked"
				            xCheckText = "(先)"
				        End If
				    End Select%>
				<td class="<%= xColorClass %> cell_center" width="<%=xTitleWidth%>%" style="height:<%= P_CON_FIELD_HEIGHT %>;">
					<input type="checkbox" id="idChkCopy<%=xRow%>" onclick="afChangeCopy(<%=xRow%>);" <%=xCheck %> /><br />
					<span id="idCheckText<%=xRow%>"><%=xCheckText %></span>
				</td>

<%				Case ""
				'年月日 ※「従業員」検索の場合のみ

					'祝日かどうか判断
					xWeekDayClassNo = WeekDay(apstrShiftData(P_CON_IDX_DATE,xRow*2))
					For xIndex = 0 To aplngHolidayCount - 1
						If CStr(apstrHolidayData(0,xIndex)) = CStr(apstrShiftData(P_CON_IDX_DATE,xRow*2)) Then
							'祝日の場合
							xWeekDayClassNo = 1
							Exit For
						End If
					Next%>
				<td width="<%=xTitleWidth%>%" style="padding:0px; height:<%= P_CON_FIELD_HEIGHT %>; border:1px #bbbbbb solid;">
					<table width="100%" height="100%">
					<tr>
					<td class="<%= xAlertClass %> cell_center" style="border-bottom:0px; border-top:0px; border-left:0px;">
						<%If CLng(apintKensakuJouken) <> 2 Then %>
						    <span class="forLinkText" onclick="asSwitchDateToShain('<%= apintHyojiJouken %>',<%= apstrShiftData(P_CON_IDX_HYOJISYAINCD, xRow*2) %>,'<%= apstrShiftData(P_CON_IDX_DATE,xRow*2) %>')">
						    <%= Right("0" & Datepart("m",apstrShiftData(P_CON_IDX_DATE,xRow*2)),2) & "/" & Right("0" & Datepart("d",apstrShiftData(P_CON_IDX_DATE,xRow*2)),2) %>
						    </span>
						<%Else  '複写時は年月日⇔従業員の切替無し%>
						    <%= Right("0" & Datepart("m",apstrShiftData(P_CON_IDX_DATE,xRow*2)),2) & "/" & Right("0" & Datepart("d",apstrShiftData(P_CON_IDX_DATE,xRow*2)),2) %>
						<%End If%>
					</td>
					<td class="<%= xColorClass %> cell_center" style="border-bottom:0px; border-top:0px; border-right:0px;">
						<span class="colorWeekday<%=xWeekDayClassNo%>"><%=WeekDayName(WeekDay(apstrShiftData(P_CON_IDX_DATE,xRow*2)),True)%></span>
					</td>
					</tr>
					</table>
				</td>

<%				Case CStr(P_CON_IDX_SYAINKBN), CStr(P_CON_IDX_BIRTHDAY), CStr(P_CON_IDX_RANK), CStr(P_CON_IDX_HYOUKA), CStr(P_CON_IDX_PATTERN)
				'区分・生年月日・ランク・評価%>
				<td class="<%= xColorClass %> cell_center" id="idJyoinKbn<%= Cstr(apstrItemDisplay(xIdx,3)) %><%=xRow%>" width="<%=xTitleWidth%>%" style="height:<%= P_CON_FIELD_HEIGHT %>;">
					<%= cfSetSpace(apstrShiftData(apstrItemDisplay(xIdx,2), xRow*2)) %>
				</td>
<%				Case CStr(P_CON_IDX_HYOJISYAINCD)
				'従業員CD%>
				<td class="<%= xAlertClass %> cell_right" id="idJyugyoinCd<%=xRow %>" width="<%=xTitleWidth%>%" style="height:<%= P_CON_FIELD_HEIGHT %>;">
<%					If CLng(apintKensakuJouken) = 1 and CLng(apintHyojiJouken) = 1 Then	'年月日検索時のみ(複写時はリンク非表示)

						'ﾘﾝｸ表示非表示設定
						If CStr(apstrShiftData(P_CON_IDX_OWNER_FLG, xRow*2)) = "0" Then
							'ﾘﾝｸ表示%>
					<span class="forLinkText" onclick="asSwitchDateToShain('<%= apintHyojiJouken %>',<%= apstrShiftData(P_CON_IDX_HYOJISYAINCD, xRow*2) %>,'');"
					 onmouseover="window.status='<%= apstrShiftData(P_CON_IDX_TENPO_NM, xRow*2) %>';" onmouseout="window.status='';">
						<%= apstrShiftData(apstrItemDisplay(xIdx,2), xRow*2) %>
					</span>
<%						Else
							'ﾘﾝｸ非表示%>
					<span onMouseOver="window.status='<%= apstrShiftData(P_CON_IDtX_TENPO_NM, xRow*2) %>';" onmouseout="window.status=''">
						<%= apstrShiftData(apstrItemDisplay(xIdx,2), xRow*2) %>
					</span>
<%						End If

					Else%>
					<span onMouseOver="window.status='<%= apstrShiftData(P_CON_IDX_TENPO_NM, xRow*2) %>';" onmouseout="window.status=''">
						<%= apstrShiftData(apstrItemDisplay(xIdx,2), xRow*2) %>
					</span>
<%					End If%>
				</td>

<%				Case CStr(P_CON_IDX_SYAINNM)
				'氏名
				    If CLng(apintKensakuJouken) = 2 and CLng(apstrShiftData(P_CON_IDX_TAISHOKUFLG, xRow*2)) = 1 Then
				        xTaishoku = "退職者"
				    Else
				        xTaishoku = ""
				    End If
				    If CLng(apintKensakuJouken) = 2 and CLng(apstrShiftData(P_CON_IDX_OUEN_NG, xRow*2)) = 1 Then
				        If xTaishoku <> "" Then
    				        xTaishoku = xTaishoku & "・応援不可"
    				    Else
    				        xTaishoku = "応援不可"
    				    End If
				    End If
				    If xTaishoku <> "" Then
				        xTaishoku = "(" & xTaishoku & ")"
				    End If
				%>
				<td class="<%= xAlertClass %> cell_left" width="<%=xTitleWidth%>%" style="height:<%= P_CON_FIELD_HEIGHT %>;">
<%					If (CLng(apintKensakuJouken) = 1 or CLng(apintKensakuJouken) = 2) and CLng(apintHyojiJouken) = 1 Then%>
					<img src="<%= G_CON_IMG_BTN_ARROW_DOUBLE %>" class="img_button img_left" id="imgShainChange<%=xRow%>" alt="従業員を<%=xIrekaeText %>出来ます"
					 onclick="afShainAddExecute(<%= apstrShiftData(P_CON_IDX_SYAINCD, xRow*2) %>,<%=xRow%>);">
<%						'ﾀﾌﾞﾚｯﾄの場合、空白表示
						If cfEqDeviceType(G_CON_DEVICE_TABLET) Then Response.Write ("&nbsp;&nbsp;") End If

						'ﾘﾝｸ表示非表示設定
						If CStr(apstrShiftData(P_CON_IDX_OWNER_FLG, xRow*2)) = "0" and CLng(apintKensakuJouken) = 1 Then
							'ﾘﾝｸ表示%>
					<span class="forLinkText" onclick="asSwitchDateToShain('<%= apintHyojiJouken %>',<%= apstrShiftData(P_CON_IDX_HYOJISYAINCD, xRow*2) %>,'')"
					 onMouseOver="window.status='<%= apstrShiftData(P_CON_IDX_TENPO_NM, xRow*2) %>';" onmouseout="window.status=''">
						<%= apstrShiftData(apstrItemDisplay(xIdx,2), xRow*2) %><%=xTaishoku %>
					</span>
<%						Else
							'ﾘﾝｸ非表示%>
					<span onMouseOver="window.status='<%= apstrShiftData(P_CON_IDX_TENPO_NM, xRow*2) %>';" onmouseout="window.status=''">
						<%= apstrShiftData(apstrItemDisplay(xIdx,2), xRow*2) %><%=xTaishoku %>
					</span>
<%						End If

					Else%>
					<span onMouseOver="window.status='<%= apstrShiftData(P_CON_IDX_TENPO_NM, xRow*2) %>';" onmouseout="window.status=''">
						<%= apstrShiftData(apstrItemDisplay(xIdx,2), xRow*2) %><%=xTaishoku %>
					</span>
<%					End If%>
				</td>

<%				Case CStr(P_CON_IDX_KANRI_1)
				'管理区分1～3
					xKanriKubun = ""
					For xIndex = 0 To 2
						If CStr(apstrShiftData(P_CON_IDX_KANRI_1 + xIndex, xRow*2)) <> "" Then
							If xKanriKubun = "" Then
								xKanriKubun = xKanriKubun & CStr(apstrShiftData(P_CON_IDX_KANRI_1 + xIndex, xRow*2))
							Else
								xKanriKubun = xKanriKubun & "<br>" & CStr(apstrShiftData(P_CON_IDX_KANRI_1 + xIndex, xRow*2))
							End If
						End If
					Next
					If xKanriKubun = "" Then
						xKanriKubun = "&nbsp;"
					End If%>
				<td class="<%= xColorClass %> cell_center" id="idKanriKbn<%= xRow %>" width="<%=xTitleWidth%>%" style="height:<%= P_CON_FIELD_HEIGHT %>;">
					<%= xKanriKubun %>
				</td>

<%				Case CStr(P_CON_IDX_SHINSEI)
				'申請%>
				<td class="<%= xColorClass %> cell_center" id="idShinsei<%= xRow %>" width="<%=xTitleWidth%>%" style="height:<%= P_CON_FIELD_HEIGHT %>;">
					<span id="idShinseiText<%=xRow%>"><%= apstrShiftData(apstrItemDisplay(xIdx,2), xRow*2) %></span>
				</td>

<%				Case "入力"
				'入力%>
				<td class="<%= xColorClass %> cell_center" width="<%=xTitleWidth%>%" style="height:<%= P_CON_FIELD_HEIGHT %>;">
					<img src="<%= G_CON_IMG_BTN_TEXT_INPUT %>" class="img_button" onclick="afShiftSetExecute(<%=xRow%>);">
				</td>

<%				Case CStr(P_CON_IDX_SENTAKU)
				'選択%>
				<td class="<%= xColorClass %> cell_center" width="<%=xTitleWidth%>%" style="height:<%= P_CON_FIELD_HEIGHT %>;">
			        <select id="idShiftPattern_<%=xRow%>" name="selShiftPattern" class="selNum2" onchange="afChangePattern(<%=xRow%>);" onfocus="afFocusOn(<%=xRow%>);">
			        </select>
			        <input type="hidden" id="hidBeforePatten_<%=xRow%>" value="<%=apstrShiftData(P_CON_IDX_SENTAKU, xRow*2) %>" />
					<input type="hidden" id="idShiftPattern_<% = xRow %>_InitValue" name="selShiftPattern_<% = xRow %>_InitValue" value="<%=apstrShiftData(P_CON_IDX_SENTAKU, xRow*2) %>" />
					<input type="hidden" id="idShiftPattern_<% = xRow %>_InitFlag" name="selShiftPattern_<% = xRow %>_InitFlag" value="true" />
					<input type="hidden" id="idShiftPattern_<% = xRow %>_FlagNoSelect" name="selShiftPattern_<% = xRow %>_FlagNoSelect" value="1" />
				</td>

<%				Case CStr(P_CON_IDX_ROUDOTIME)
				'労働
			        If IsNull(apstrShiftData(P_CON_IDX_ROUDOTIME,xRow*2)) Or apstrShiftData(P_CON_IDX_ROUDOTIME,xRow*2) = "" Then
				        xTemp = "　"
			        Else
                        If (apintTimeDisp = P_CON_TIMEDISP_10) Then
                            xTemp = FormatNumber(apstrShiftData(P_CON_IDX_ROUDOTIME,xRow*2),2,-1)
                        Else
                            xTemp = cfConvertDecimalToSexagesimal(apstrShiftData(P_CON_IDX_ROUDOTIME,xRow*2))
                        End If
					End If%>
				<td class="<%= xColorClass %> cell_right" id="idTime<%=xRow%>" width="<%=xTitleWidth%>%" style="height:<%= P_CON_FIELD_HEIGHT %>;">
<%				If xTemp <> "　" Then%>
					<div style="text-align:center;margin-left:auto;margin-right:auto;">
                    <%=xTemp %><br />
					<img src="<%= G_CON_IMG_BTN_MEISAI_KAIJO %>" id="idTimeKaijoImage<%=xRow%>" class="img_button"
					 alt="自店舗情報が破棄されます" onclick="afAutoKinmuSet(<%=xRow%>, 0);">
					</div>
<%				Else%>
					<div style="text-align:center;margin-left:auto;margin-right:auto;">
					<img src="<%= G_CON_IMG_BTN_MEISAI_HANEI %>" id="idTimeRoudouImage<%=xRow%>" class="img_button"
					 alt="申請予定データを反映します" onclick="afAutoKinmuSet(<%=xRow%>, 1);">
					</div>
<%				End If%>
				</td>

<%				Case CStr(P_CON_IDX_KINMUKBN)
				'勤務区分%>
				    <td class="<%= xColorClass %> cell_center" id="idKinmuKubun<%=xRow%>" width="<%=xTitleWidth%>%" style="height:<%= P_CON_FIELD_HEIGHT %>;">
					    <%= cfSetSpace(apstrShiftData(P_CON_IDX_KINMUNAME, xRow*2)) %>
				    </td>

<%				End Select
			End If
		Next%>
				<!--hidden項目-->
				<input type="hidden" id="hidDay<%=xRow%>"     value="<%= apstrShiftData(P_CON_IDX_DATE, xRow*2) %>">
				<input type="hidden" id="hidOuen<%=xRow%>"    value="<%=xOuen%>">
				<input type="hidden" id="hidSyaiCd<%=xRow%>"  value="<%= apstrShiftData(P_CON_IDX_HYOJISYAINCD, xRow*2)%>">
				<input type="hidden" id="hidSyainNm<%=xRow%>" value="<%= apstrShiftData(P_CON_IDX_SYAINNM, xRow*2) %>">
				<input type="hidden" id="hidKigyo<%=xRow%>"   value="<%= aplngSelKigyoCd %>">
				<input type="hidden" id="hidTenpo<%=xRow%>"   value="<%= aplngSelTenpoCd %>">
<%		If aplngSelBusyoCd="NOSELECT" Then%>
				<input type="hidden" id="hidBusyo<%=xRow%>"   value="<%= apstrShiftData(P_CON_IDX_BUSYO, xRow*2) %>">
<%		Else%>
				<input type="hidden" id="hidBusyo<%=xRow%>"   value="<%= aplngSelBusyoCd %>">
<%		End If%>
				<!--労働時間計算用-->
				<input type="hidden" id="hidShainAddFlg<%=xRow%>" value="<%= CStr(apstrShiftData(P_CON_IDX_ADD_FLG, xRow*2)) %>">
				<%'入力ﾁｪｯｸ用hidden項目%>
				<input type="hidden" id="hidShainCode_ForCheck<%=xRow%>" value="<%= apstrShiftData(P_CON_IDX_SYAINCD, xRow*2) %>">
				<input type="hidden" id="hidShainName_ForCheck<%=xRow%>" value="<%= apstrShiftData(P_CON_IDX_SYAINNM, xRow*2) %>">
				<input type="hidden" id="hidDate_ForCheck<%=xRow%>"      value="<%= Right(apstrShiftData(P_CON_IDX_DATE, xRow*2), 5) %>">
				<input type="hidden" id="hidPatternCD<%=xRow%>" value="<%= apstrShiftData(P_CON_IDX_SENTAKU, xRow*2) %>">
				<input type="hidden" id="hidOuenDataOn<%=xRow%>"    value="0"><!--応援データ有(1)無(0)-->
		<!-- ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
		<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
		<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd%>">
		<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
		<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="9"><!--全店舗取得-->
		<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= Request("hidKitenbi") %>">
<%		'他店の勤務区分を取得
		Dim xOtherKinmuKubun
		Call afGetOtherData(aplngSelKigyoCd, apstrShiftData(P_CON_IDX_SYAINCD, xRow*2), apstrShiftData(P_CON_IDX_DATE, xRow*2), aplngSelTenpoCd, Request("selBusyo"), xOtherKinmuKubun)%>
				<input type="hidden" id="hidOtherKinmuKubun<%=xRow%>" value="<%= xOtherKinmuKubun %>">
		<%If CLng(apintKensakuJouken) = 2 Then%>
		    <input type="hidden" id="hidKinmuKbnTextCopyTo<%=xRow%>" value="<%= cfSetSpace(apstrShiftDataCopyTo(P_CON_IDX_KINMUNAME, xRow*2)) %>">
		    <input type="hidden" id="hidKinmuKbnTextCopyFrom<%=xRow%>" value="<%= cfSetSpace(apstrShiftDataCopyFrom(P_CON_IDX_KINMUNAME, xRow*2)) %>">
		    <input type="hidden" id="hidKinmuKbnDefaultCopyTo<%=xRow%>" value="<%= apstrShiftDataCopyTo(P_CON_IDX_KINMUKBN, xRow*2) %>">
		    <input type="hidden" id="hidKinmuKbnDefaultCopyFrom<%=xRow%>" value="<%= apstrShiftDataCopyFrom(P_CON_IDX_KINMUKBN, xRow*2) %>">

			<input type="hidden" id="hidSyaiCdCopyTo<%=xRow%>"   value="<%= apstrShiftDataCopyTo(P_CON_IDX_HYOJISYAINCD, xRow*2)%>">
			<input type="hidden" id="hidSyaiCdCopyFrom<%=xRow%>" value="<%= apstrShiftDataCopyFrom(P_CON_IDX_HYOJISYAINCD, xRow*2)%>">

			<input type="hidden" id="hidPatternCDCopyTo<%=xRow%>" value="<%= apstrShiftDataCopyTo(P_CON_IDX_SENTAKU, xRow*2) %>">
			<input type="hidden" id="hidPatternCDCopyFrom<%=xRow%>" value="<%= apstrShiftDataCopyFrom(P_CON_IDX_SENTAKU, xRow*2) %>">
	    <%End If%>
			<input type="hidden" id="hidKinmuKubun<%=xRow%>" value="<%= apstrShiftData(P_CON_IDX_KINMUKBN, xRow*2) %>">
			<input type="hidden" id="hidShinseiType<%=xRow%>" value="<%= apstrShiftData(P_CON_IDX_SHINSEITYPE, xRow*2) %>" />
			<input type="hidden" id="hidShinseiKbn<%=xRow%>" value="<%= apstrShiftData(P_CON_IDX_SHINSEIKBN, xRow*2) %>" />
			<input type="hidden" id="hidShinsei_OuenKbn<%=xRow%>" value="<%= apstrShiftData(P_CON_IDX_SHINSEI_OUEN_KBN, xRow*2) %>" />
            <input type="hidden" id="hidShinseiText<%=xRow%>" value="<%= apstrShiftData(P_CON_IDX_SHINSEI, xRow*2) %>" />
<%        If  CLng(apintKensakuJouken) = 2 and CLng(apstrShiftData(P_CON_IDX_TAISHOKUFLG, xRow*2)) = 1 Then '退職者ﾌﾗｸﾞ%>
            <input type="hidden" id="hidTaishokusha<%=xRow%>" value="1" />
<%        Else%>
            <input type="hidden" id="hidTaishokusha<%=xRow%>" value="" />
<%        End If %>
<%        If  CLng(apintKensakuJouken) = 2 and CLng(apstrShiftData(P_CON_IDX_OUEN_NG, xRow*2)) = 1 Then '応援不可ﾌﾗｸﾞ%>
            <input type="hidden" id="hidOuenNG<%=xRow%>" value="1" />
<%        Else%>
            <input type="hidden" id="hidOuenNG<%=xRow%>" value="" />
<%        End If %>
            <input type="hidden" id="hidShukkinShiftPatternCD<%=xRow%>" value="<%= apstrShiftData(P_CON_IDX_KINMU_SHIFT_PT, xRow*2) %>">
			</tr>
<%		xBackDate    = CStr(apstrShiftData(P_CON_IDX_DATE, xRow*2))
		xBackTenpoCd = CStr(apstrShiftData(P_CON_IDX_TENPO, xRow*2))
		xBackBushoCd = CStr(apstrShiftData(P_CON_IDX_BUSYO, xRow*2))
		xBackAddCd   = CStr(apstrShiftData(P_CON_IDX_ADD_FLG, xRow*2))
	Next%>
	<%'明細行数を保持 %>
	<input type="hidden" id="idHiddenMeisaiRow" value="<%=xRow*2%>"/>
	            <%'ｼﾌﾄﾊﾟﾀｰﾝリストの内容を保持 %>
		        <input type="hidden" id="idShiftTime_Code_0" value="0" />
		        <input type="hidden" id="idShiftTime_Start_0" value="" />
		        <input type="hidden" id="idShiftTime_End_0" value="" />

		        <input type="hidden" id="idShiftRestTime_1_Start_0" value="" />
		        <input type="hidden" id="idShiftRestTime_1_End_0" value="" />
		        
		        <input type="hidden" id="idShiftRestTime_2_Start_0" value="" />
		        <input type="hidden" id="idShiftRestTime_2_End_0" value="" />
		        
		        <input type="hidden" id="idShiftRestTime_3_Start_0" value="" />
		        <input type="hidden" id="idShiftRestTime_3_End_0" value="" />
			</table>
<%
End Sub
%>

<%
Sub asMakeHtml_DataTime()
'************************************************************************
'*  関数名      : Sub asMakeHtml_DataTime()
'*  機能概要    : 時間データ[右下]HTML文作成(共通)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.12.13 新規作成 by 神田
'*              : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*              : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No12 by 吉村
'************************************************************************
Dim xRow
Dim xCol
Dim xCol2
Dim xClassIdx
Dim xTime
Dim xTemp
Dim xTempColor		'ｶﾗｰ
Dim xTempClass
Dim xBackDate
Dim xBackTenpoCd
Dim xBackBushoCd
Dim xBackAddCd
Dim xCellText		'cellTxt値
Dim xJitudouFlg		'(0:実働時間ｾﾞﾛ / 1:実働時間有り)
Dim xAutoYoteiKbn	'(0:自店舗申請時間なし / 1:自店舗申請時間有り)
Dim xAutoYoteiOuenKbn	'(0:応援申請時間なし / 1:応援申請時間有り)
Dim xAutoKinmuKbn	'(0:自店舗実働時間なし / 1:自店舗実働時間有り)
Dim xAllRoudouTime	'全労働時間
Dim xYoteiClass1	'申請・予定クラス
Dim xYoteiClass2	'申請・予定クラス
Dim xYoteiCollapse	'申請・予定
Dim xHeaderHeightClass

Dim xJitudouFlgCopyTo		'(0:実働時間ｾﾞﾛ / 1:実働時間有り)(複写先)
Dim xAutoKinmuKbnCopyTo	    '(0:自店舗実働時間なし / 1:自店舗実働時間有り)(複写先)
Dim xAllRoudouTimeCopyTo	'全労働時間(複写先)

Dim xJitudouFlgCopyFrom		'(0:実働時間ｾﾞﾛ / 1:実働時間有り)(複写元)
Dim xAutoKinmuKbnCopyFrom	'(0:自店舗実働時間なし / 1:自店舗実働時間有り)(複写元)
Dim xAllRoudouTimeCopyFrom	'全労働時間(複写元)
Dim xCellTextCopyFrom		'cellTxt値(複写元)
Dim xArrCellTextCopyFrom    'cellTxt配列
Dim xstrTimeData()          'ｼﾌﾄ時間配列
Dim xstrTimeDataCnt
Dim xstrTimeText            'ｼﾌﾄ時間
Dim xIdx

Dim xJitudouVal             '(0:実働時間ｾﾞﾛ / 1:実働時間有り)(ワーク)
Dim xAutoKinmuKbnVal        '(0:自店舗実働時間なし / 1:自店舗実働時間有り)(ワーク)
Dim xAllRoudouTimeVal       '全労働時間(ワーク)
Dim xTempColorVal           'ｶﾗｰ(ワーク)
Dim xCopyFromToFlgVal       '複写元・先判定ﾌﾗｸﾞ(ワーク)
Dim xYusenFlg               '優先判定ﾌﾗｸﾞ(ワーク)

Dim xTempColorShinsei		'ｶﾗｰ(申請)
Dim xJitudouFlgShinsei		'(0:実働時間ｾﾞﾛ / 1:実働時間有り)(申請)
Dim xAutoKinmuKbnShinsei	'(0:自店舗実働時間なし / 1:自店舗実働時間有り)(申請)
Dim xAllRoudouTimeShinsei	'全労働時間(申請)

Dim xShukkinCellPos         '出勤時間セル位置
Dim xTaikinCelPos           '退勤時間セル位置

Dim xConfirmFlg     'ｼﾌﾄﾊﾟﾀｰﾝ変更時確認ﾌﾗｸﾞ

    If cfEqDeviceType(G_CON_DEVICE_PC) Then
        xYoteiClass1 = "border_Schedule_bold"
        xYoteiClass2 = "border_Schedule"
        xYoteiCollapse = "collapse"
    Else
        'PC以外の場合
        xYoteiClass1 = "border_Yotei backcolor_Yotei"
        xYoteiClass2 = "border_Yotei"
        xYoteiCollapse = "separate"
    End If

	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		'PCの場合
		xHeaderHeightClass = "tdHeaderColorHeight_PC"
	End If
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄの場合
		xHeaderHeightClass = "tdHeaderColorHeight_TABLET"
	End If

	xClassIdx = 0
%>

			<table width="<%= P_CON_TIMETABLE_WIDTH %>" id="tbl_Meisai">
<%	xBackDate    = ""
	xBackTenpoCd = ""
	xBackBushoCd = ""
	xBackAddCd   = "0"
	For xRow = 0 To cfArrayCount(apstrShiftData,2) / 2 - 1
		'** 年月日ヘッダ **
		If CLng(apintKensakuJouken) = 3 _
		   And _
		   CStr(apstrShiftData(P_CON_IDX_DATE, xRow*2)) <> xBackDate _
		   And _
		   CStr(apstrShiftData(P_CON_IDX_ADD_FLG, xRow*2)) = "0" Then
			'店舗ヘッダ・部署ヘッダ変数をリセット
			xBackTenpoCd = ""
			xBackBushoCd = ""%>
			<tr>
				<td colspan="25" class="tdDateHeaderColor <%= xHeaderHeightClass %>"><span>&nbsp;</span></td>
			</tr>
<%		End If
		'** 店舗ヘッダ **
		If CStr(apstrShiftData(P_CON_IDX_TENPO, xRow*2)) <> xBackTenpoCd _
		   And _
		   CStr(apintShokuzaiTanni_Tenpo) = "1" _
		   And _
		   CStr(apstrShiftData(P_CON_IDX_ADD_FLG, xRow*2)) = "0" Then%>
			<tr>
				<td colspan="25" class="tdTenpoHeaderColor <%= xHeaderHeightClass %>">&nbsp;</td>
			</tr>
<%		End If
		'** 部署ヘッダ **
		If (CStr(apstrShiftData(P_CON_IDX_BUSYO, xRow*2)) <> xBackBushoCd _
		    Or _
		    (CStr(apintShokuzaiTanni_Tenpo) = "1" And CStr(apstrShiftData(P_CON_IDX_TENPO, xRow*2)) <> xBackTenpoCd)) _
		   And _
		   CStr(apintShokuzaiTanni_Busho) = "1" _
		   And _
		   CStr(apstrShiftData(P_CON_IDX_ADD_FLG, xRow*2)) = "0" Then%>
			<tr>
				<td colspan="25" class="tdBushoHeaderColor <%= xHeaderHeightClass %>">&nbsp;</td>
			</tr>
<%		End If
		'** 社員追加・変更ヘッダ **
		If CStr(apstrShiftData(P_CON_IDX_ADD_FLG, xRow*2)) = "1" _
		   And _
		   xBackAddCd <> "1" Then%>
			<tr>
				<td colspan="25" class="tdTenpoHeaderColor <%= xHeaderHeightClass %>">&nbsp;</td>
			</tr>
<%		End If%>
			<tr class="trField_Time" id="trField_Time_<%=xClassIdx%>">
<%		xClassIdx = xClassIdx + 1%>
			
			<td style="padding:0px;">
			<table width="100%" height="100%">
			<tr class="trField_Time_ShinseiYotei">
<%'--------予定-------------------------%>
<%		xAutoYoteiKbn = 0
        xAutoYoteiOuenKbn = 0
		For xCol2 = 0 To P_CON_DAY_HOURS%>
				<td style="height:10px" width="4%" style="cursor:text;" class="<%= xYoteiClass1 %>">
					<table height="100%" width="100%" style="border-collapse:<%= xYoteiCollapse %>;">
					<tr>
<%			For xCol = 0 To P_CON_QUARTER_HOURS
				Select Case apstrShiftData(xCol+xCol2*4+P_CON_IDX_LEFTTIME, xRow*2)
				Case "1" 
					xTempColor = P_CON_COLOR_YOTEI
					xAutoYoteiKbn = 1
				Case "2"
					xTempColor = P_CON_COLOR_YOTEI_OUEN
					xAutoYoteiOuenKbn = 1
				Case "3"
					xTempColor = P_CON_COLOR_YOTEI_TENPO
					xAutoYoteiOuenKbn = 1
				Case "4"
					xTempColor = P_CON_COLOR_KINMU
					xAutoYoteiKbn = 1
				Case Else
					xTempColor = P_CON_COLOR_NULL
				End Select 
%>
					<td class="<%= xYoteiClass2 %>" style="height:10px" width="25%" bgcolor="<%=xTempColor%>">&nbsp;
						<input type="hidden" name="hidYoteiCel<%=xRow%>" value="<%=apstrShiftData(xCol+xCol2*4+P_CON_IDX_LEFTTIME, xRow*2)%>">
					</td>
<%			Next%>
					</tr>
					</table>
				</td>
<%		Next

		'応援判定
		If CStr(apstrShiftData(P_CON_IDX_TENPO,xRow*2)) = CStr(aplngSelTenpoCd) Then
			'部署CD比較
			If aplngSelBusyoCd <> "NOSELECT" And CStr(apstrShiftData(P_CON_IDX_BUSYO,xRow*2)) <> CStr(aplngSelBusyoCd) Then
				xTemp = "応援"
				xTempClass = "cell_ouen"
			Else
				xTemp = "　"
				xTempClass = "cell_field"
			End If
		Else
			xTemp = "応援"
			xTempClass = "cell_ouen"
		End If
%>
				<td rowspan="2" class="<%= xTempClass %> cell_center" width="4%" style="display:none;"><%=xTemp%></td>

			</tr>
<%'--------実働-------------------------%>
			<tr>
<%		'celtext初期化
		xCellText = ""
		'実働ﾌﾗｸﾞ初期化(実働時間ｾﾞﾛ)
		xJitudouFlg = 0
		xJitudouFlgCopyTo = 0
		xJitudouFlgCopyFrom = 0
		'勤務時間自動ｾｯﾄﾌﾗｸﾞ初期化(実働時間ｾﾞﾛ)
		xAutoKinmuKbn = 0
		xAutoKinmuKbnCopyTo = 0
		xAutoKinmuKbnCopyFrom = 0
		'全労働時間初期化
		xAllRoudouTime = 0
		xAllRoudouTimeCopyTo = 0
		xAllRoudouTimeCopyFrom = 0

        xShukkinCellPos  = -1     '出勤時間セル位置
        xTaikinCelPos = -1        '退勤時間セル位置
        xCellTextCopyFrom = ""

		xTime = CLng(apstrKaisiTime)
		For xCol2 = 0 To P_CON_DAY_HOURS%>
				<td bgcolor="white" width="4%" style="cursor:default;" class="border_Shift_bold">
					<table height="100%" width="100%" style="border-collapse:collapse;" class="border_Shift">
					<tr>
<%			For xCol = 0 To P_CON_QUARTER_HOURS
				Select Case apstrShiftData(xCol+xCol2*4+P_CON_IDX_LEFTTIME, xRow*2+1)
				Case "1" 
					xTempColor = P_CON_COLOR_SHIFT
					xJitudouFlg = 1
					xAutoKinmuKbn = 1
					xAllRoudouTime = xAllRoudouTime + 1
				Case "2"
					xTempColor = P_CON_COLOR_SHIFT_OUEN
					xJitudouFlg = 1
					xAllRoudouTime = xAllRoudouTime + 1
				Case "3"
					xTempColor = P_CON_COLOR_SHIFT_TENPO
					xJitudouFlg = 1
					xAllRoudouTime = xAllRoudouTime + 1
				Case Else
					xTempColor = P_CON_COLOR_NULL 
				End Select
				
				If CLng(apintKensakuJouken) = 2 Then
				    '複写先情報を設定
				    Select Case apstrShiftDataCopyTo(xCol+xCol2*4+P_CON_IDX_LEFTTIME, xRow*2+1)
				    Case "1" 
					    xJitudouFlgCopyTo = 1
					    xAutoKinmuKbnCopyTo = 1
					    xAllRoudouTimeCopyTo = xAllRoudouTimeCopyTo + 1
				    Case "2"
					    xJitudouFlgCopyTo = 1
					    xAllRoudouTimeCopyTo = xAllRoudouTimeCopyTo + 1
				    Case "3"
					    xJitudouFlgCopyTo = 1
					    xAllRoudouTimeCopyTo = xAllRoudouTimeCopyTo + 1
				    Case Else

				    End Select

				    '複写元情報を設定
				    Select Case apstrShiftDataCopyFrom(xCol+xCol2*4+P_CON_IDX_LEFTTIME, xRow*2+1)
				    Case "1" 
					    xJitudouFlgCopyFrom = 1
					    xAutoKinmuKbnCopyFrom = 1
					    xAllRoudouTimeCopyFrom = xAllRoudouTimeCopyFrom + 1
				    Case "2"
					    xJitudouFlgCopyFrom = 1
					    xAllRoudouTimeCopyFrom = xAllRoudouTimeCopyFrom + 1
				    Case "3"
					    xJitudouFlgCopyFrom = 1
					    xAllRoudouTimeCopyFrom = xAllRoudouTimeCopyFrom + 1
				    Case Else

				    End Select

			        If xCol2 = 0 And xCol = 0 Then
				        xCellTextCopyFrom = apstrShiftDataCopyFrom(xCol+xCol2*4+P_CON_IDX_LEFTTIME, xRow*2+1)
			        Else
				        xCellTextCopyFrom = xCellTextCopyFrom & "," & apstrShiftDataCopyFrom(xCol+xCol2*4+P_CON_IDX_LEFTTIME, xRow*2+1)
			        End If
				    
				End If

				xTime = xTime + 0.25
				If xTime >= 24 Then
					xTime = 0
				End If

			    If xCol2 = 0 And xCol = 0 Then
				    xCellText = apstrShiftData(xCol+xCol2*4+P_CON_IDX_LEFTTIME, xRow*2+1)
			    Else
				    xCellText = xCellText & "," & apstrShiftData(xCol+xCol2*4+P_CON_IDX_LEFTTIME, xRow*2+1)
			    End If
			    
			    If xTempColor = P_CON_COLOR_SHIFT Then
			        If xShukkinCellPos = -1 Then
			            '出勤時間セル位置を設定
			            xShukkinCellPos = xCol+xCol2*4
			        End If
			        '退勤時間セル位置を設定
			        xTaikinCelPos = xCol+xCol2*4
			    End If
				%>
					<td class="border_Shift" width="25%" name="celName<%=xRow%>" id="cel<%=xRow%>_<%=xCol+xCol2*4%>" alt="<%=xRow%>" bgcolor="<% = xTempColor %>"
					onclick="asSetJitudouTime(<%=xRow%>,<%=xCol+xCol2*4%>);"
					onMouseOver="window.status='<%=apstrShiftData(1, xRow*2)%>(<%=afTime(xTime)%>)';" onmouseout="window.status=''">&nbsp;
						<input type="hidden" style="width:100%"name="hidcel<%=xRow%>" value="<%=apstrShiftData(xCol+xCol2*4+P_CON_IDX_LEFTTIME, xRow*2+1)%>">
						<%If CLng(apintKensakuJouken) = 2 Then %>
    						<input type="hidden" style="width:100%"name="hidDefaultCelCopyTo<%=xRow%>" value="<%=apstrShiftDataCopyTo(xCol+xCol2*4+P_CON_IDX_LEFTTIME, xRow*2+1)%>">
    						<input type="hidden" style="width:100%"name="hidDefaultCelCopyFrom<%=xRow%>" value="<%=apstrShiftDataCopyFrom(xCol+xCol2*4+P_CON_IDX_LEFTTIME, xRow*2+1)%>">
    					<%End If %>
					</td>
<%			Next%>
					</tr>
					</table>
				</td>
<%		Next%>

			</tr>
			</table>
			</td>

			</tr>

			<input type="hidden" id="hidCellText<%=xRow%>"            value="<%= xCellText %>">		<%'cellText%>
			<input type="hidden" id="hidJitudouTimeExistFlg<%=xRow%>" value="<%= xJitudouFlg %>">	<%'実働時間ﾌﾗｸﾞ%>
			<input type="hidden" id="idHidAutoKinmuKubunFlg<%=xRow%>" value="<%= xAutoKinmuKbn %>">	<%'勤務時間自動ｾｯﾄﾌﾗｸﾞ%>
			<input type="hidden" id="hidRoudouTimeValue<%=xRow%>"     value="<%= xAllRoudouTime/4 %>"><%'全労働時間%>
			<input type="hidden" id="idHidAutoYoteiKubunFlg<%=xRow%>" value="<%= xAutoYoteiKbn %>">	<%'予定時間自動ｾｯﾄﾌﾗｸﾞ%>
			<input type="hidden" id="idHidAutoYoteiOuenKubunFlg<%=xRow%>" value="<%= xAutoYoteiOuenKbn %>">	<%'予定時間自動ｾｯﾄﾌﾗｸﾞ(応援)%>

			<%If CLng(apintKensakuJouken) = 2 Then %>
			    <input type="hidden" id="hidJitudouTimeExistFlgDefaultCopyTo<%=xRow%>" value="<%= xJitudouFlgCopyTo %>">	<%'実働時間ﾌﾗｸﾞ%>
			    <input type="hidden" id="idHidAutoKinmuKubunFlgDefaultCopyTo<%=xRow%>" value="<%= xAutoKinmuKbnCopyTo %>">	<%'勤務時間自動ｾｯﾄﾌﾗｸﾞ%>
			    <input type="hidden" id="hidJitudouTimeExistFlgDefaultCopyFrom<%=xRow%>" value="<%= xJitudouFlgCopyFrom %>">	<%'実働時間ﾌﾗｸﾞ%>
			    <input type="hidden" id="idHidAutoKinmuKubunFlgDefaultCopyFrom<%=xRow%>" value="<%= xAutoKinmuKbnCopyFrom %>">	<%'勤務時間自動ｾｯﾄﾌﾗｸﾞ%>
		        
		      <%xArrCellTextCopyFrom = Split(xCellTextCopyFrom,",")
		        '時間をセット
	            Call asSetTimeData(xArrCellTextCopyFrom , apstrKaisiTime , xstrTimeData)
	            xstrTimeDataCnt = cfArrayCount(xstrTimeData, 2)
	            If xstrTimeDataCnt > 0 Then
	                For xIdx = 0 To UBound(xstrTimeData,2)
	                    If xIdx = 0 Then
	                        xstrTimeText = xstrTimeData(P_CON_TIME_START, xIdx) & " ～ " & xstrTimeData(P_CON_TIME_END, xIdx)
	                    Else
	                        xstrTimeText = xstrTimeText & "、" & xstrTimeData(P_CON_TIME_START, xIdx) & " ～ " & xstrTimeData(P_CON_TIME_END, xIdx)
	                    End If
	                Next
	            Else
	                xstrTimeText = ""
	            End If
	            Erase xstrTimeData
		         %>
		        <input type="hidden" id="hidCellTextcopyfrom<%=xRow%>"            value="<%= xstrTimeText %>">
		    <%End If %>
            <input type="hidden" id="hidCopyFromToFlg<%=xRow%>"     value="<%=apstrShiftData(P_CON_IDX_FUKUSHAFLG, xRow*2) %>" />
	        <input type="hidden" id="hidShukkinCellPos<%=xRow%>"    value="<%=xShukkinCellPos %>" />
	        <input type="hidden" id="hidTaikinCelPos<%=xRow%>"      value="<%=xTaikinCelPos %>" />
			<%'ｼﾌﾄﾊﾟﾀｰﾝ変更時の確認メッセージ表示ﾌﾗｸﾞ
		        If xShukkinCellPos = -1 and xTaikinCelPos = -1 Then
		            'ｼﾌﾄﾊﾟﾀｰﾝ変更時に確認メッセージ表示しない
		            xConfirmFlg = "0"
		        Else
		            'ｼﾌﾄﾊﾟﾀｰﾝ変更時に確認メッセージ表示する
		            xConfirmFlg = "1"
		        End If
			%>
			<input type="hidden" id="hidPatternChangeConfirmFlg<%=xRow%>" value="<%= xConfirmFlg %>">

<%		xBackDate    = CStr(apstrShiftData(P_CON_IDX_DATE, xRow*2))
		xBackTenpoCd = CStr(apstrShiftData(P_CON_IDX_TENPO, xRow*2))
		xBackBushoCd = CStr(apstrShiftData(P_CON_IDX_BUSYO, xRow*2))
		xBackAddCd   = CStr(apstrShiftData(P_CON_IDX_ADD_FLG, xRow*2))
	Next%>
			</table>
<%
End Sub
%>

<%
Sub asCommonHidden()
'************************************************************************
'*  関数名　　: Sub asCommonHidden()
'*  機能概要　: 共通引渡し値セット
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*  　　　　　: Rev 15.8.24 部署管理単位の引き継ぎ値の追加 by 藤本
'************************************************************************
%>
<!-- 検索画面からの引継 -->
	<!-- 検索条件 -->
	<input type="hidden" name="radKensakuJyouken" value="<%= Request("radKensakuJyouken")%>"><%'検索条件%>
	<input type="hidden" name="radHyojiJyouken"   value="<%= Request("radHyojiJyouken")%>"> <%'表示条件%>
	<input type="hidden" name="selKigyo"          value="<%= Request("selKigyo") %>">		<%'企業CD%>
	<input type="hidden" name="selTenpo"          value="<%= Request("selTenpo")%>">		<%'店舗CD%>
	<input type="hidden" name="selBusyo"          value="<%= Request("selBusyo")%>">		<%'部署CD%>
	<input type="hidden" name="rdoSyainKbn"       value="<%= Request("rdoSyainKbn")%>">		<%'従業員区分%>
	<input type="hidden" name="txtSyainCd"        value="<%= Request("txtSyainCd")%>">		<%'従業員CD%>
	<input type="hidden" name="rdoBirthDay"       value="<%= Request("rdoBirthDay") %>">	<%'年齢%>
	<input type="hidden" name="hidDateFrom"       value="<%= Request("hidDateFrom")%>">		<%'年月日From%>
	<input type="hidden" name="hidDateTo"         value="<%= Request("hidDateTo")%>">		<%'年月日To%>
	<input type="hidden" name="hidDateCopyS"      value="<%= Request("hidDateCopyS")%>">	<%'対象先対象日付From%>
	<input type="hidden" name="hidDateCopyE"      value="<%= Request("hidDateCopyE")%>">	<%'複写先対象日付To%>
	<input type="hidden" name="selKanriKubun_1"   value="<%= Request("selKanriKubun_1")%>">	<%'管理区分1%>
	<input type="hidden" name="selKanriKubun_2"   value="<%= Request("selKanriKubun_2")%>">	<%'管理区分2%>
	<input type="hidden" name="selKanriKubun_3"   value="<%= Request("selKanriKubun_3")%>">	<%'管理区分3%>
	<input type="hidden" name="hidSort"           value="<%= Request("hidSort")%>">			<%'ｿｰﾄ順%>
	<input type="hidden" name="chkShinseiYotei"   value="<%= Request("chkShinseiYotei") %>"><%'申請・予定表示%>
	<input type="hidden" name="chkJinkenhi"       value="<%= Request("chkJinkenhi") %>">    <%'人件費予算/予測表示%>
	<input type="hidden" name="chkHituyoNinzu"    value="<%= Request("chkHituyoNinzu") %>"> <%'必要合計人数表示%>
	<input type="hidden" name="chkKeikokusha"     value="<%= Request("chkKeikokusha") %>">  <%'警告者のみ表示%>
	<input type="hidden" name="chkShozokuTanni_Tenpo" value="<%= Request("chkShozokuTanni_Tenpo") %>"><%'所属単位表示(店舗)%>
	<input type="hidden" name="chkShozokuTanni_Busho" value="<%= Request("chkShozokuTanni_Busho") %>"><%'所属単位表示(部署)%>
	<input type="hidden" name="rdoNyuryoku"       value="<%= Request("rdoNyuryoku")%>">     <%'入力方法%>
	<input type="hidden" name="rdoCopyToDisplay"  value="<%= Request("rdoCopyToDisplay")%>"><%'複写先表示内容%>
	<input type="hidden" name="txtTimeFrom"       value="<%= Request("txtTimeFrom")%>">		<%'時間指定From%>
	<input type="hidden" name="txtTimeTo"         value="<%= Request("txtTimeTo")%>">		<%'時間指定To%>
	<input type="hidden" name="txtWorkTimeFrom"   value="<%= Request("txtWorkTimeFrom")%>">	<%'労働時間From%>
	<input type="hidden" name="txtWorkTimeTo"     value="<%= Request("txtWorkTimeTo")%>">	<%'労働時間%>
	<input type="hidden" name="txtRestTime"       value="<%= Request("txtRestTime")%>">		<%'休憩時間%>
	<input type="hidden" name="hidShiftRestCheck" value="<%= Request("hidShiftRestCheck")%>"><%'休憩加味%>
	<!-- 引継項目 -->
	<input type="hidden" name="hidKitenbi"        value="<%= Request("hidKitenbi")%>">		<%'基点日(閉店店舗取得用)%>
	<input type="hidden" name="hidFlagManageBusho" value="<%= Request("hidFlagManageBusho")%>">		<%'部署管理単位%>
<!-- 明細画面からの引継 -->
	<input type="hidden" name="hidPhase"        value="<%= apintPhase %>">
	<input type="hidden" name="hidShiftTime"    value="<%= CLng(apstrKaisiTime) %>">
	<input type="hidden" name="hidafTimeShiftTime" value="<%= afTime(apstrKaisiTime) %>">
	<input type="hidden" name="hidMaxRow"       value="<%= cfArrayCount(apstrShiftData,2) / 2 - 1%>">
	<input type="hidden" name="hidSessionId"    value="<%= apstrSessionId%>">			<%'SESSIONID%>
	<input type="hidden" name="hidCreateDate"   value="<%= apstrCreateDate%>">			<%'ﾜｰｸ作成日時%>
	<input type="hidden" name="hidChangeMotoCode">	<%'入替元社員CD%>
	<input type="hidden" name="hidChangeMotoDate">	<%'入替元年月日%>
	<input type="hidden" name="hidChangeSakiCode">	<%'入替先社員CD%>
	<input type="hidden" name="hidChangeMotoDateCopyTo">	<%'入替元年月日(複写先)%>
	<input type="hidden" name="hidDateSpanFrom"     value="<%= apstrDateSpanFrom %>">				<%'『年月日⇔従業員』用日付(From)%>
	<input type="hidden" name="hidDateSpanTo"       value="<%= apstrDateSpanTo %>">					<%'『年月日⇔従業員』用日付(To)%>
	<input type="hidden" name="hidRadHyojiJouken"   value="<%= Request("hidRadHyojiJouken") %>">	<%'『年月日⇔従業員』用表示条件%>
	<input type="hidden" name="hidSwitchShainCd"    value="<%= Request("hidSwitchShainCd") %>">		<%'『年月日⇔従業員』用社員CD%>
	<input type="hidden" name="hidSwitchDate"       value="<%= Request("hidSwitchDate") %>">		<%'『年月日⇔従業員』用年月日%>
	<input type="hidden" name="selTenpoCd"          value="<%= aplngSelTenpoCd %>">
<!-- 処理用hidden項目【※値は引き継がない】 -->
	<input type="hidden" name="hidItemDisplay"    value="<%= aplngItemDisplayCnt %>">		<%'項目タイトル数%>
	<input type="hidden" id="hidKensakuJouken_ForCheck" value="<%= apintKensakuJouken %>">	<%'入力ﾁｪｯｸ用項目%>
	<input type="hidden" id="hidHyojiJouken_ForCheck"   value="<%= apintHyojiJouken %>">	<%'入力ﾁｪｯｸ用項目%>
	<input type="hidden" id="hidselBusyo"               value="<%= aplngSelBusyoCd %>">
<%
End Sub
%>

<%
Function afFormatHiritsu(vValue)
'************************************************************************
'*  関数名　　: Function afFormatHiritsu()
'*  機能概要　: 人件費率のﾌｫｰﾏｯﾄ処理
'*  引数　　　: vValue:変換する値
'*  戻り値　　: 変換後値
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xSeisuu
Dim xShousuu
Dim xReturn

	If InStr(1,vValue,".") > 0 Then
	'小数点有り
		xSeisuu  = Left(vValue,InStr(1,vValue,".")-1)
		xShousuu = Right(vValue,Len(vValue)-InStr(1,vValue,"."))
		xReturn  = cfFormatCommaNumber(xSeisuu,0) & "." & Left(xShousuu & "00",2)
	Else
	'小数点無し
		xReturn = cfFormatCommaNumber(vValue,0) & ".00"
	End If

	afFormatHiritsu = xReturn

End Function
%>

<%
Function afSetKoumokuWidth(vFlg, vIndex)
'************************************************************************
'*  関数名　　: Function afSetKoumokuWidth() 
'*  機能概要　: 項目幅をセット
'*  引数　　　: 無し
'*  戻り値　　: vFlg=0:テーブル幅(px) / vFlg=1:各項目幅(％)
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
Dim xIdx
Dim xSumWidth
Dim xPercent
Dim xReturn

	'初期値
	xReturn = ""

	If vFlg = 0 Then
		xSumWidth = 0
		'テーブル幅を取得の場合
		For xIdx = 0 To Ubound(apstrItemDisplay,1)
			If CStr(apstrItemDisplay(xIdx,1)) <> "0" Then
				Select Case CStr(apstrItemDisplay(xIdx,2))
				Case ""
				'年月日 ※「従業員」検索の場合のみ
					xSumWidth = xSumWidth + P_CON_WIDTH_NENGAPPI

				Case CStr(P_CON_IDX_SYAINKBN), CStr(P_CON_IDX_RANK), "切替"
				'区分・ランク・切替
					xSumWidth = xSumWidth + P_CON_WIDTH_JYUGYOINKBN

				Case CStr(P_CON_IDX_SHINSEI)
				'申請
					xSumWidth = xSumWidth + P_CON_WIDTH_SHINSEI
				
				Case CStr(P_CON_IDX_PATTERN)
				'ﾊﾟﾀｰﾝ
					xSumWidth = xSumWidth + P_CON_WIDTH_PATTERN
		
				Case CStr(P_CON_IDX_BIRTHDAY), CStr(P_CON_IDX_SENTAKU)
				'年少者・選択
					xSumWidth = xSumWidth + P_CON_WIDTH_SEINENGAPPI
				
				Case CStr(P_CON_IDX_HYOJISYAINCD)
				'従業員CD
					xSumWidth = xSumWidth + P_CON_WIDTH_JUGYOINCD

				Case  CStr(P_CON_IDX_KINMUKBN)
				'勤務区分
					xSumWidth = xSumWidth + P_CON_WIDTH_KINMUKBN

				Case CStr(P_CON_IDX_HYOUKA)
				'評価
					xSumWidth = xSumWidth + P_CON_WIDTH_HYOUKA

				Case CStr(P_CON_IDX_KANRI_1)
				'管理区分
					xSumWidth = xSumWidth + P_CON_WIDTH_KANRIKBN

				Case CStr(P_CON_IDX_SYAINNM)
				'氏名
					xSumWidth = xSumWidth + P_CON_WIDTH_SHIMEI

				Case "入力", CStr(P_CON_IDX_ROUDOTIME)
				'入力・労働
					xSumWidth = xSumWidth + P_CON_WIDTH_NYUURYOKU

				End Select
			End If
		Next
		xReturn = xSumWidth
	Else
		'各項目幅を取得の場合
		If CStr(apstrItemDisplay(vIndex,1)) <> "0" Then
			Select Case CStr(apstrItemDisplay(vIndex,2))
			Case ""
			'年月日 ※「従業員」検索の場合のみ
				xPercent = P_CON_WIDTH_NENGAPPI / aplngItemTableWidth

			Case CStr(P_CON_IDX_SYAINKBN), CStr(P_CON_IDX_RANK), "切替"
			'区分・ランク・切替
				xPercent = P_CON_WIDTH_JYUGYOINKBN / aplngItemTableWidth

			Case CStr(P_CON_IDX_SHINSEI)
			'申請
				xPercent = P_CON_WIDTH_SHINSEI / aplngItemTableWidth
				
			Case CStr(P_CON_IDX_PATTERN)
			'ﾊﾟﾀｰﾝ
				xPercent = P_CON_WIDTH_PATTERN / aplngItemTableWidth

			Case CStr(P_CON_IDX_BIRTHDAY), CStr(P_CON_IDX_SENTAKU)
			'年少者・選択
				xPercent = P_CON_WIDTH_SEINENGAPPI / aplngItemTableWidth

			Case CStr(P_CON_IDX_HYOJISYAINCD)
			'従業員CD
				xPercent = P_CON_WIDTH_JUGYOINCD / aplngItemTableWidth

			Case CStr(P_CON_IDX_KINMUKBN)
			'勤務区分
				xPercent = P_CON_WIDTH_KINMUKBN / aplngItemTableWidth

			Case CStr(P_CON_IDX_HYOUKA)
			'評価
				xPercent = P_CON_WIDTH_HYOUKA / aplngItemTableWidth

			Case CStr(P_CON_IDX_KANRI_1)
			'管理区分
				xPercent = P_CON_WIDTH_KANRIKBN / aplngItemTableWidth

			Case CStr(P_CON_IDX_SYAINNM)
			'氏名
				xPercent = P_CON_WIDTH_SHIMEI / aplngItemTableWidth

			Case "入力", CStr(P_CON_IDX_ROUDOTIME)
			'入力・労働
				xPercent = P_CON_WIDTH_NYUURYOKU / aplngItemTableWidth

			End Select
			xReturn = cfRoundFormatNumber(xPercent * 100,2)
		End If
	End If

	afSetKoumokuWidth = xReturn

End Function
%>

<%
Sub asMakeHtml_HiddenToTEF210()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_HiddenToTEF210() 
'*  機能概要　: 期間シフト入力へ渡す引数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.14 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xDateFor
Dim xAgeKbn
Dim xSyainKbn
Dim xSyainCode
    
    '対象期間日数を算出
    xDateFor = DateDiff("D", apstrDateFrom, apstrDateTo)
    
    '年齢はシフト入力と期間シフト入力でValue値が違うため調整
    If CStr(apstrBirthDay) = "3" Then
        xAgeKbn = "9"
    Else
        xAgeKbn = CStr(apstrBirthDay)
    End If
    
    '『年月日⇔従業員』を行って「従業員指定」状態の場合は表示の従業員CDを渡す
    If CLng(apintHyojiJouken) = 2 and CStr(apintPhase) = "3" Then
        xSyainCode = aplngSwitchShainCd
    Else
        xSyainCode = aplngSyainCd
    End If
    
    '従業員区分はシフト入力と期間シフト入力でValue値が違うため調整
    Select Case CLng(aplngSyainKbn)
    Case 0
        xSyainKbn = 1   '社員
    Case 1
        xSyainKbn = 2   'PA
    Case Else
        xSyainKbn = 9   '全員
    End Select
%>

<form action="<%=LCase("../../te/tef21" & apintFcMode & "/default.asp")%>" method="post" id="idfrmMoveToTEF210" name="frmMoveToTEF210">
	<input type="hidden" name="hidPageMove"     value="1">                          <%'画面遷移モード%>
	<input type="hidden" name="intExecKubun"    value="1">			                <%'処理区分(1:通常)%>
	<input type="hidden" name="intTargetKikanKubun" value="4">			            <%'対象期間区分(4:範囲指定)%>
	<input type="hidden" name="dateTargetDate"  value="<%=apstrDateFrom %>">		<%'対象期間(年月日)%>
	<input type="hidden" name="intTargetDays"   value="<%=xDateFor + 1 %>">			<%'対象期間(日数)%>
	<input type="hidden" name="lngKigyo"        value="<%=aplngSelKigyoCd %>">		<%'選択企業CD%>
	<input type="hidden" name="intTenpo"        value="<%=aplngSelTenpoIdx %>">		<%'選択店舗INDEX%>
	<input type="hidden" name="intBusho"        value="<%=CLng(Request("selBusyo")) %>">	<%'選択部署CD%>
	<input type="hidden" name="intJugyoinKubun" value="<%=xSyainKbn %>">		    <%'従業員区分%>
	<input type="hidden" name="strJugyoinCd"    value="<%=xSyainCode %>">			<%'従業員CD%>
	<input type="hidden" name="intAgeKubun"     value="<%=xAgeKbn %>">		        <%'年齢%>
	<input type="hidden" name="intKanrikubun1"  value="<%=CLng(Right(Request("selKanriKubun_1"),2)) %>">	<%'管理区分1%>
	<input type="hidden" name="intKanrikubun2"  value="<%=CLng(Right(Request("selKanriKubun_2"),2)) %>">	<%'管理区分2%>
	<input type="hidden" name="intKanrikubun3"  value="<%=CLng(Right(Request("selKanriKubun_3"),2)) %>">	<%'管理区分3%>
	<input type="hidden" name="intSortOrder"    value="<%=apintSort + 1 %>">		<%'表示順(1:ｼﾌﾄﾊﾟﾀｰﾝ順 2:入力順 3:部署順)%>
    <input type="hidden" name="hidBackUrl"      value="<%=LCase("../../te/tef06" & apintFcMode & "/default.asp")%>">
    <input type="hidden" name="hidBackInfo"     value="<% cwStr(apPageMoveUtil.GetStringPageInfo()) %>">    
    <%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>
</form>
<%
End Sub
%>

<%
Sub asMakeHtml_HiddenToTEF050()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_HiddenToTEF050() 
'*  機能概要　: シフト申請入力へ渡す引数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.14 新規作成 by 神田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
<%'申請ｺﾒﾝﾄﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳ引渡し項目%>
<form name="frmShinseiComment" method="post" action="../tef050/default.asp">
	<input type="hidden" name="hidTEF06"    value="1">
	<input type="hidden" name="selKigyo"    value="<%= Request("selKigyo") %>">
	<input type="hidden" name="selTenpo"    value="<%= Request("selTenpo") %>">
	<input type="hidden" name="selBusyo"    value="<%= Request("selBusyo") %>">
	<%If CLng(apintKensakuJouken) = 2 Then %>
	    <input type="hidden" name="hidDateFrom" value="<%= apstrDateCopyS %>">
	    <input type="hidden" name="hidDateTo"   value="<%= apstrDateCopyE %>">
	<%Else%>
	    <input type="hidden" name="hidDateFrom" value="<%= apstrDateFrom %>">
	    <input type="hidden" name="hidDateTo"   value="<%= apstrDateTo %>">
	<%End If%>
	<input type="hidden" name="txtSyainCd"  value="">
</form>
<%
End Sub
%>