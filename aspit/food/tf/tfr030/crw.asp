<!-- crw.asp -->
<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴　      : Rev 13.4.23 新規作成 by 江崎
'*          　      : Rev 13.8.8  人件費複数計上バグ対応 by 土井
'*                  : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'*                  : Rev 16.1.4   応援先交通費データが同一店舗、部署、月度内で複数日存在すると乗算されてしまうバグ対応 by tamura
'*          　      : Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'*                  : Rev 19.2.4 No.17_088 勤怠大改修PJ_2次（s-682） by 岩武
'*                  : Rev 19.3.20 勤怠基本マスタ未登録時のバグ対応 by 岩武
'*                  : Rev 21.5.18  No.175 FC機能の強化  by 倉元
'*                  : Rev 23.2.21 【保守対応】help-9082 店舗別日時損益表が表示されない件に対応 by 田坂
'*                  : Rev 23.3.6  V2A9-502 日次損益表と勤怠一覧表（日別）の人件費が合わない不具合対応(help-8899) by 末永
'************************************************************************
%>
Response.Charset = "Shift_JIS"
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="crw_js.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
Response.Buffer = TRUE 

'----------------------------------------------
'　レポート情報
'----------------------------------------------
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'----------------------------------------------
'　画面情報
'----------------------------------------------
Dim apintDispMode				'表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
Dim apintWkCreate				'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
Dim apstrSelectSysDate			'Wk作成日付

Dim apstrTaisyo_Year			'対象年月日(年)
Dim apstrTaisyo_Month			'対象年月日(月)
Dim apstrTaisyo_Day				'対象年月日(日)
Dim apstrTaisyoDate				'対象年月日(年＋月＋日)
Dim apstrTaisyoMonth			'対象年月(年＋月)
Dim apstrTaisyoDateFrom			'対象年月日From
Dim apstrTaisyoDateTo			'対象年月日To
Dim apstrTaisyoDateCount		'対象日数

Dim apstrKensakuJoken			'検索条件
Dim apstrKeihiHyoujiKbn			'経費表示区分
Dim apstrJinkenhiHyoujiKbn		'人件費表示区分
Dim apstrKingakuKbn				'金額表示区分
Dim apstrKoutuuhi				'交通費表示
Dim apstrCountMoney				'カウント金額
Dim apintFurikaeHyoji		    '社内間振替金額
Dim apstrHiritsu                '各比率計算対象
Dim apstrKensakuJokenName		'検索条件
Dim apstrKeihiHyoujiKbnName		'経費表示区分
Dim apstrJinkenhiHyoujiKbnName	'人件費表示区分
Dim apstrKingakuKbnName			'金額表示区分
Dim apstrKoutuuhiName			'交通費表示
Dim apstrCountMoneyName			'カウント金額
Dim apstrFurikaeKbnName		    '社内間振替金額
Dim apstrHiritsuName            '各比率計算対象

'----------------------------------------------
'　その他必要な情報
'----------------------------------------------
Dim apstrSessionId				'セッションID
Dim apstrSysDate				'起動日時
Dim apstrServerName             'ｻｰﾊﾞｰ名
Dim apstrPGID					'プログラムID
Dim apstrLogonKigyoCd			'ログイン企業CD
Dim apstrLogonTenpoCd			'ログイン店舗CD
Dim apstrLogonUserId			'ログインユーザID

Dim apintFcKbn					'FC区分
Dim apintTenpoKbn				'店舗区分【0:店舗 1:本部】
Dim apstrSelTenpo				'選択店舗
Dim apstrSelKigyo				'選択企業
Dim apintKingakuDispKbn			'金額表示区分
Dim aparrDispKigyoNm()			'企業名リスト(ｼﾞｰ、ｻﾞｰのときのみ)
Dim aparrDispKigyoCnt			'企業カウント(ｼﾞｰ、ｻﾞｰのときのみ)
Dim apintTyohyoMinusKbn			'帳票マイナス表示区分

Dim aparrKigyoData()			'表示対象企業配列
Dim aparrKigyoCnt				'表示対象企業カウント

Dim apstrSql					'表示用SQL
Dim apstrMeisaiData()			'明細表示用取得データ

Dim apblnKigyoSel				'企業CDを条件に含めるか？(全データ出力以外はTrue)

Dim apstrKintaiUseKubun			'勤怠使用区分

'----------------------------------------------
'　明細データセル
'----------------------------------------------
Const P_CON_COL_GYOTIKU_CD      = 9				'業態地区CD
Const P_CON_COL_GYOTIKU_NAME    = 10			'業態地区名称
Const P_CON_COL_TENPO_CD        = 7				'店舗CD
Const P_CON_COL_TENPO_NAME      = 8				'店舗名称
Const P_CON_COL_URI_KINGAKU     = 14			'純売上
Const P_CON_COL_URI_RUIKEI      = 15			'純売上累計
Const P_CON_COL_SIRE_KINGAKU    = 16			'伝票合計金額
Const P_CON_COL_SIRE_RUIKEI     = 17			'伝票合計金額累計
Const P_CON_COL_JIN_KINGAKU     = 18			'人件費
Const P_CON_COL_JIN_RUIKEI      = 19			'人件費累計
Const P_CON_COL_KEI_KINGAKU     = 20			'予算金額
Const P_CON_COL_KEI_RUIKEI      = 21			'予算金額累計
Const P_CON_COL_BUNSEKI_KBN     = 25			'分析金額区分

'勤怠使用区分
Const P_CON_KINTAI_USE_KUBUN_BOTH        = "0"   '勤怠2018以前と勤怠2018移行済みが混在する場合(FCｼﾞｰ, FCｻﾞｰ, SVR)
Const P_CON_KINTAI_USE_KUBUN_BEFORE_2018 = "1"   '勤怠2018以前
Const P_CON_KINTAI_USE_KUBUN_AFTER_2018  = "2"   '勤怠2018移行済み

%>

<%

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	Call asMain

	'----------------------------------------------
	'　DB接続解除
	'----------------------------------------------
	Call cfCloseDatabase

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.4.23 新規作成 by 江崎
'*          　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'*            : Rev 21.5.18  No.175 FC機能の強化  by 倉元
'************************************************************************
	
	'----------------------------------------------
	'　セッションチェック
	'----------------------------------------------
    If Not cfValidateSessionConnection() Then
		Exit Sub
	End If
	apstrSessionId	    = Session.SessionID
    apstrServerName     = cfGetServerName()
	apstrLogonUserId    = Trim(Session("LogonId"))
	apstrPGID           = SESSION("PROCID")
	apstrLogonKigyoCd   = Session("wk_ComCD")
	apstrLogonTenpoCd   = Session("wk_BrcCD")


	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	apintDispMode       = Request("dispMode")			'表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
	apintWkCreate       = Request("wkCreateFlg")		'Wk作成フラグ【0:作成しない 1:作成する】
	apstrSelectSysDate  = Request("wkCreateDate")		'Wk作成日付
	apintDispMode       = Request("dispMode")			'表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
	apstrTaisyo_Year    = Request("Taisho_Year")
	apstrTaisyo_Month   = Request("Taisho_Month")
	apstrTaisyo_Day     = Request("Taisho_Day")
	apstrTaisyoDate     = apstrTaisyo_Year & "/" & _
				          Right("00" & apstrTaisyo_Month,2) & "/" & _
				          Right("00" & apstrTaisyo_Day,2)

	If CInt(apintDispMode) = 1 Then
        Call csCollectOperationLog("検索実行")
    Else
        Call csCollectOperationLog("プレビュー")
    End If
	'検索条件
	apstrKensakuJoken = Request("KensakuJoken")
	If Request("KensakuJoken") = "1" Then
		apstrKensakuJokenName = "地区別"
	Else
		apstrKensakuJokenName = "業態別"
	End If

	'経費表示区分
	apstrKeihiHyoujiKbn = Request("KeihiHyoujiKbn")
	If Request("KeihiHyoujiKbn") = "1" Then
		apstrKeihiHyoujiKbnName = "実績"
	Else
		apstrKeihiHyoujiKbnName = "予算"
	End If

	'人件費表示区分
	apstrJinkenhiHyoujiKbn = Request("JinkenhiHyoujiKbn")
	If Request("JinkenhiHyoujiKbn") = "1" Then
		apstrJinkenhiHyoujiKbnName = "経費"
	Else
		apstrJinkenhiHyoujiKbnName = "勤怠"
	End If

	'金額表示区分
	apstrKingakuKbn = Request("KingakuKbn")
	If Request("KingakuKbn") = "1" Then
		apstrKingakuKbnName = "店舗仕入金額"
	Else
		apstrKingakuKbnName = "本部仕入金額"
	End If

	'交通費表示
	apstrKoutuuhi = Request("Koutuuhi")
	If Request("Koutuuhi") = "1" Then
		apstrKoutuuhiName = "表示しない"
	Else
		apstrKoutuuhiName = "人件費に含む"
	End If

	'カウント金額
	apstrCountMoney = Request("CountMoney")
	If Request("CountMoney") = "1" Then
		apstrCountMoneyName = "表示しない"
	Else
		apstrCountMoneyName = "人件費に含む"
	End If

	'社内間振替金額
	apintFurikaeHyoji = Clng(Request("FurikaeHyoji"))
	If Clng(Request("FurikaeHyoji")) = 0 Then
		apstrFurikaeKbnName = "仕入に含む"
	ElseIf Clng(Request("FurikaeHyoji")) = 1 Then
		apstrFurikaeKbnName = "表示しない"
	Else
		apstrFurikaeKbnName = ""
	End If

    '各比率計算対象
    apstrHiritsu = Request("Hiritsu")
	If Request("Hiritsu") = "1" Then
		apstrHiritsuName = "各比率は、累計売上金額に対する比率となります"
	Else
		apstrHiritsuName = "各比率は、単日売上金額に対する比率となります"
	End If
	
	apintFcKbn      = Request("FcKbn")
	apstrSelTenpo   = Request("SelTenpo") 
	apstrSelKigyo   = Request("SelKigyo")

	If apstrPGID = "TFR033" Then
		'SVRの場合は全ての企業対象
		apblnKigyoSel = false
	Else
		'検索実行時(ジー・ザーのときは最初の一企業のみ選択)
		If (CInt(apintDispMode) = 1) And (CInt(apintWkCreate) = 1) Then
			apblnKigyoSel = true
		Else
			'企業選択なしの場合
			If (apstrSelKigyo = "0") Then
				apblnKigyoSel = false
			Else
				apblnKigyoSel = true
			End If
		End If
	End If
	
	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	If cfConnectDatabase = False Then Exit Sub

	If CStr(apstrSelectSysDate) <> "" Then
		'引継時は引継日付を入れる
		apstrSysDate = apstrSelectSysDate
	Else
		apstrSysDate = cfSetDatetime()
	End If
	
	'----------------------------------------------
	'　画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False,apstrSysDate)
	End If

	'W_バッチ連携抽出条件_選択店舗に選択店舗データを追加
	If Not afInsertSelectTenpo() then
		Exit Sub
	End If

	'----------------------------------------------
	'　出力データ作成
	'----------------------------------------------
	'Wk作成フラグがONの場合のみWk作成処理を実施
	If CInt(apintWkCreate) = 1 Then
		If (afCreateWorkData = False) Then
			Exit Sub
		End If

		'企業CDL,企業名称L,企業名称R更新
		If Not afUpdateWorkDataDisplayName Then
		    Exit Sub
		End If
	End If

	'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時、企業名設定
	If (CInt(apintFcKbn) = 1 or CInt(apintFcKbn) = 2) Then
		If Not(afGetKigyoNm(Right("00000000" & apstrSelKigyo, 8))) Then
			Exit Sub
		End If
	End If

	'帳票マイナス表示区分取得
	If Not(afGetSonekiKihonM(apstrLogonKigyoCd)) Then
		Exit Sub
	End If

	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------
	'明細取得SQL作成 & 実行
	If Not (afCreateSQL) Then Exit Sub

	'表示モードがONの場合、明細表示
	If CInt(apintDispMode) = 1 Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(false,apstrSysDate)
		End If
		'明細作成
		Call asMakeMeisaiHTML
	Else
	'帳票表示
		If Not(afOpenReportHTML) Then Exit Sub
	End If

End Sub
%>

<%
Function afCreateWorkData()
'************************************************************************
'*  関数名　　: Function afCreateWorkData()
'*  機能概要　: 出力データ作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.4.23 新規作成 by 江崎
'*          　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************
Dim xIdx
Dim xKigyoCd
Dim xRoundKbn
Dim xstrKigyoCd

	afCreateWorkData = False

    If apintFurikaeHyoji = 0 Then
    'WF_日次損益_振替のデータ削除
       If Not afDeleteWKFrikaeData() Then
          Exit Function
       End If
    End If  
	
	'対象企業取得
	If (afGetDispKigyoInfo = False) Then
		Exit Function
	End If

	'[M_勤怠基本].[勤怠使用区分]を取得する
	If apintFcKbn = 0 Then
		'本部
		xstrKigyoCd = CStr(apstrLogonKigyoCd)
	Else
		'ジー・ザー
		xstrKigyoCd = apstrSelKigyo
	End If
	If Not afGetKintaiUseKubun(xstrKigyoCd) Then
		Exit Function
	End If

	
	'対象企業のループ
	For xIdx = 0 To (aparrKigyoCnt - 1)
		'ループ企業設定
		xKigyoCd = aparrKigyoData(0,xIdx)
		
		'月度と範囲(From～To)を、M_企業より取得する
		If (afGetKigyoInfo(xKigyoCd) = False) Then
			Exit Function
		End If
		
		'仕入伝票データ集約プロシージャの事前実行
		If Not(afExecutePreProcedure_ShiireShuuyaku()) Then
			Exit Function
		End If
		
		'丸め区分を取得
		If (afGetRoundKbn(xKigyoCd,xRoundKbn) = False) Then
			Exit Function
		End If

       'WF_日次損益_振替の作成
        If apintFurikaeHyoji = 0 Then
            If Not afCreateWkTbl_Furikae(1,xKigyoCd,apstrTaisyoDateFrom,apstrTaisyoDateTo) Then
            '仕入科目の振替実績を作成
               Exit Function
            End If  
     
            If Cint(apstrKeihiHyoujiKbn) = 1 Then
                '経費表示区分が実績の場合、経費科目の振替実績を作成
                If Not afCreateWkTbl_Furikae(3,xKigyoCd,apstrTaisyoDateFrom,apstrTaisyoDateTo) Then
                   Exit Function
                End If

                If Not afCreateWkTbl_Furikae(4,xKigyoCd,apstrTaisyoDateFrom,apstrTaisyoDateTo) Then
                   Exit Function
                End if
            End If
        End If

		'ワークデータを作成
		If (afInsertWorkData(xKigyoCd, xRoundKbn) = False) Then
			Exit Function
		End If

	Next

	afCreateWorkData = True

End Function
%>

<%
Function afGetKintaiUseKubun(ByVal vstrKigyoCd)
'************************************************************************
'*  関数名      : Function afGetKintaiUseKubun()
'*  機能概要    : [M_勤怠基本].[勤怠使用区分]を取得する
'*  引数        : ByVal vstrKigyoCd : 企業CD(IN)
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 19.2.4  No.17_088 勤怠大改修PJ_2次（s-682） by 岩武
'*              : Rev 19.3.20 勤怠基本マスタ未登録時のバグ対応 by 岩武
'************************************************************************
Dim xSql
Dim xResultCnt
Dim xResultTbl()
Dim xResultCode

	afGetKintaiUseKubun = False

	xSql = ""
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & "   勤怠使用区分"
	xSql = xSql & " FROM M_勤怠基本 WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & "   SELECT DISTINCT"
	xSql = xSql & "     企業CD"
	xSql = xSql & "   FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcKbn, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrTaisyoDate, apstrSelKigyo, 0)
	xSql = xSql & "   ) 対象店舗"
	xSql = xSql & " ) 対象企業"
	xSql = xSql & " ON 対象企業.企業CD = M_勤怠基本.企業CD"
	If vstrKigyoCd <> "0" Then
		xSql = xSql & " WHERE M_勤怠基本.企業CD = " & vstrKigyoCd
	End If

	'SQL実行
	xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xResultCnt, xResultTbl, "afGetKintaiUseKubun(crw.asp)", SESSION("PROCID"), False)
	Select Case xResultCode
	Case SQL_SUCCESS
		If xResultCnt > 1 Then
			apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH
		Else
			apstrKintaiUseKubun = CStr(xResultTbl(0, 0))
		End If
	Case SQL_DATA_NONE
		'データ無し処理
		apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018
	Case SQL_NG
		'Dbエラー時処理
		Call asEditError(SQL_NG)
		Call csOutputLogTxt(Err.Number, "afGetKintaiUseKubun(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		Exit Function
	End Select

	afGetKintaiUseKubun = True

End Function
%>

<%
Function afInsertWorkData(xKigyoCd, xRoundKbn)
'************************************************************************
'*  関数名		: afInsertWorkData() 
'*  機能概要	: ワークデータを作成
'*  引数		: 企業CD
'*  　　		: 丸め区分
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*				: Rev 13.4.23 新規作成 by 江崎
'*              : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'*              : Rev 16.1.4   応援先交通費データが同一店舗、部署、月度内で複数日存在すると乗算されてしまうバグ対応 by tamura
'*          　  : Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'*              : Rev 19.2.4 No.17_088 勤怠大改修PJ_2次（s-682） by 岩武
'*              : Rev 23.3.6  V2A9-502 日次損益表と勤怠一覧表（日別）の人件費が合わない不具合対応(help-8899) by 末永
'************************************************************************
Dim xSql
Dim xCnt
Dim xDataSumCount
Dim xResultCode
	
    afInsertWorkData = False

	'対象日数(月初め～対象年月日)
	xDataSumCount = CLng(DateDiff("d",apstrTaisyoDateFrom,apstrTaisyoDate)) + 1

	
	xSql = "INSERT INTO SVF_日次損益表_店舗別 ("
	xSql = xSql & "       SESSIONID "
	xSql = xSql & " 	, 作成日時 "
    xSql = xSql & "     , ｻｰﾊﾞｰ名"
	xSql = xSql & " 	, 企業CD "
	xSql = xSql & " 	, 店舗CD "
	xSql = xSql & " 	, 店舗名称 "
	xSql = xSql & " 	, 業態地区CD "
	xSql = xSql & " 	, 業態地区名称 "
	xSql = xSql & " 	, 対象年月 "
	xSql = xSql & " 	, 年月日 "
	xSql = xSql & " 	, 純売上 "
	xSql = xSql & " 	, 純売上累計 "
	xSql = xSql & " 	, 伝票合計金額 "
	xSql = xSql & " 	, 伝票合計金額累計 "
	xSql = xSql & " 	, 人件費 "
	xSql = xSql & " 	, 人件費累計 "
	xSql = xSql & " 	, 予算金額 "
	xSql = xSql & " 	, 予算金額累計 "
	xSql = xSql & " 	, 経費実績金額_日割用 "
	xSql = xSql & " 	, 経費実績金額_日割用累計 "
	xSql = xSql & " 	, 週計区分 "
	xSql = xSql & " 	, 分析金額区分 "
	xSql = xSql & "    , 経費実績表示ﾌﾗｸﾞ "
	xSql = xSql & " 	) "

	xSql = xSql & " SELECT "
	xSql = xSql & " 	  W_基本.SESSIONID "
	xSql = xSql & " 	, W_基本.作成日時 "
    xSql = xSql & "     , W_基本.ｻｰﾊﾞｰ名"
	xSql = xSql & " 	, W_基本.企業CD "
	xSql = xSql & " 	, W_基本.店舗CD "
	xSql = xSql & " 	, W_基本.店舗名称 "
	xSql = xSql & " 	, W_基本.業態地区CD "
	xSql = xSql & " 	, W_基本.業態地区名称 "
	xSql = xSql & " 	, W_基本.対象年月 "
	xSql = xSql & " 	, W_基本.年月日 "
	xSql = xSql & "     , CASE W_基本.分析金額 "
	xSql = xSql & "			WHEN 0 THEN ISNULL(W_売上.総売上, 0) + ISNULL(W_売上.消費税, 0) "
	xSql = xSql & "     	WHEN 1 THEN ISNULL(W_売上.総売上, 0) "
	xSql = xSql & "			WHEN 2 THEN ISNULL(W_売上.純売上, 0) + ISNULL(W_売上.消費税, 0) "
	xSql = xSql & "     	WHEN 3 THEN ISNULL(W_売上.純売上, 0) "
	xSql = xSql & "     	ELSE ISNULL(W_売上.総売上, 0) "
	xSql = xSql & "       END 純売上"
	xSql = xSql & "     , CASE W_基本.分析金額 "
	xSql = xSql & "			WHEN 0 THEN ISNULL(W_売上累計.総売上累計, 0) + ISNULL(W_売上累計.消費税累計, 0) "
	xSql = xSql & "     	WHEN 1 THEN ISNULL(W_売上累計.総売上累計, 0) "
	xSql = xSql & "			WHEN 2 THEN ISNULL(W_売上累計.純売上累計, 0) + ISNULL(W_売上累計.消費税累計, 0) "
	xSql = xSql & "     	WHEN 3 THEN ISNULL(W_売上累計.純売上累計, 0) "
	xSql = xSql & "     	ELSE ISNULL(W_売上累計.総売上累計, 0) "
	xSql = xSql & "       END 純売上累計"
	xSql = xSql & "     , CASE WHEN (W_基本.分析金額 = 0 OR W_基本.分析金額 = 2) THEN "
	xSql = xSql & "     		ISNULL(W_仕入.伝票合計金額, 0) + ISNULL(W_仕入.伝票外税消費税金額, 0)"

    If apintFurikaeHyoji = 0 Then
	    xSql = xSql & "         + ISNULL(W_振替.伝票合計金額,0)"
    End If

	xSql = xSql & "     	ELSE "
	xSql = xSql & "     		ISNULL(W_仕入.伝票合計金額, 0)"

    If apintFurikaeHyoji = 0 Then
	    xSql = xSql & "         + ISNULL(W_振替.伝票合計金額,0)"
    End If

	xSql = xSql & "       END 伝票合計金額 "
	xSql = xSql & "     , CASE WHEN (W_基本.分析金額 = 0 OR W_基本.分析金額 = 2) THEN "
	xSql = xSql & "     		ISNULL(W_仕入累計.伝票合計金額累計, 0) + ISNULL(W_仕入累計.伝票外税消費税金額累計, 0)"

    If apintFurikaeHyoji = 0 Then
	    xSql = xSql & "     	     + ISNULL(W_振替累計.伝票合計金額,0)"
    End If

	xSql = xSql & "     	ELSE "
	xSql = xSql & "     		ISNULL(W_仕入累計.伝票合計金額累計, 0)"

    If apintFurikaeHyoji = 0 Then
	    xSql = xSql & "     	     + ISNULL(W_振替累計.伝票合計金額,0)"
    End If


	xSql = xSql & "       END 伝票合計金額累計 "
	xSql = xSql & " 	, ISNULL(W_人件費.人件費, 0) AS 人件費 "
	xSql = xSql & " 	, ISNULL(W_人件費累計.人件費累計, 0) AS 人件費累計 "
	xSql = xSql & " 	, ISNULL(W_経費.予算金額, 0) + ISNULL(W_経費日割.経費日割, 0) AS 予算金額 "
	xSql = xSql & " 	, ISNULL(W_経費累計.予算金額累計, 0) + ISNULL(W_経費日割累計.経費日割累計, 0) AS 予算金額累計 "
	xSql = xSql & " 	, ISNULL(W_経費日割.経費日割, 0) AS 経費実績金額_日割用 "
	xSql = xSql & " 	, ISNULL(W_経費日割累計.経費日割累計, 0) AS 経費実績金額_日割用累計 "
	xSql = xSql & " 	, W_基本.週計区分 AS 週計区分 "
	xSql = xSql & " 	, W_基本.分析金額 AS 分析金額区分 "
	xSql = xSql & " 	, " & apstrKeihiHyoujiKbn & " AS 経費実績表示ﾌﾗｸﾞ "
	xSql = xSql & " FROM "

	'--------------------------------------------------- 基本データ
	xSql = xSql & " ( "
	xSql = xSql & "   SELECT "
	xSql = xSql & "          '" & apstrSessionId & "' AS SESSIONID "
	xSql = xSql & "         ,'" & apstrSysDate & "' AS 作成日時 "
    xSql = xSql & "         ,'" & apstrServerName & "' AS ｻｰﾊﾞｰ名"
	xSql = xSql & "         ,M_店舗.企業CD AS 企業CD "
	xSql = xSql & "         ,M_店舗.店舗CD AS 店舗CD "
	xSql = xSql & "         ,M_店舗.店舗名称 AS 店舗名称 "
	xSql = xSql & "         ,IsNull(M_売上基本.分析金額, 1) AS 分析金額 "
	If CLng(apstrKensakuJoken) = 0 Then
		' 検索条件に「業態別」が設定されている場合
		xSql = xSql & "         ,M_業態.業態CD AS 業態地区CD "
		xSql = xSql & "         ,M_業態.業態名称 AS 業態地区名称 "
	Else
		' 検索条件に「地区別」が設定されている場合
		xSql = xSql & "         ,M_地区.地区CD AS 業態地区CD "
		xSql = xSql & "         ,M_地区.地区名称 AS 業態地区名称 "
	End If
	xSql = xSql & "         ,'" & apstrTaisyoMonth & "' AS 対象年月 "
	xSql = xSql & "         ,'" & apstrTaisyoDate & "' AS 年月日 "
	xSql = xSql & "         ,'" & apstrKensakuJoken & "' AS 週計区分 "
	xSql = xSql & "         ,'" & apstrKeihiHyoujiKbn & "' AS 経費実績表示ﾌﾗｸﾞ "
	

	xSql = xSql & "     FROM M_店舗 WITH(NOLOCK) "
	xSql = xSql & "    INNER JOIN ( "
	xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcKbn, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrTaisyoDate, xKigyoCd, 0) 
	xSql = xSql & "              ) WK_選択店舗 "
	xSql = xSql & "            ON     M_店舗.企業CD = WK_選択店舗.企業CD "
	xSql = xSql & "               AND M_店舗.店舗CD = WK_選択店舗.店舗CD "

	If CLng(apstrKensakuJoken) = 0 Then
		' 検索条件に「業態別」が設定されている場合
		xSql = xSql & "    LEFT JOIN M_業態 "
		xSql = xSql & "           ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "          AND M_店舗.業態CD = M_業態.業態CD "
	Else
		' 検索条件に「地区別」が設定されている場合
		xSql = xSql & "    LEFT JOIN M_地区 "
		xSql = xSql & "           ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "          AND M_店舗.地区CD = M_地区.地区CD "
	End If

	xSql = xSql & "     LEFT JOIN M_売上基本 "
	xSql = xSql & "            ON M_店舗.企業CD = M_売上基本.企業CD "

	xSql = xSql & "    WHERE M_店舗.企業CD =  " & xKigyoCd
	xSql = xSql & " ) AS W_基本 "

	'--------------------------------------------------- 売上データ
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " ( "
	xSql = xSql & "   SELECT "
	xSql = xSql & "          A_日別売上F.企業CD "
	xSql = xSql & "         ,A_日別売上F.店舗CD "
	xSql = xSql & "         ,A_日別売上F.売上日 "
	xSql = xSql & "         ,A_日別売上F.総売上 "
	xSql = xSql & "         ,A_日別売上F.純売上 "
	xSql = xSql & "         ,A_日別売上F.消費税 "
	xSql = xSql & "     FROM A_日別売上F WITH(NOLOCK) "
	xSql = xSql & "    WHERE A_日別売上F.企業CD =  " & xKigyoCd
	xSql = xSql & " 	 AND A_日別売上F.売上日 = '" & apstrTaisyoDate & "' "
	xSql = xSql & " ) AS W_売上 ON "

	xSql = xSql & "     W_基本.企業CD = W_売上.企業CD "
	xSql = xSql & "	AND W_基本.店舗CD = W_売上.店舗CD "
	xSql = xSql & "	AND W_基本.年月日 = W_売上.売上日 "

	'--------------------------------------------------- 売上累計データ
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " ( "
	xSql = xSql & "   SELECT "
	xSql = xSql & "          A_日別売上F.企業CD "
	xSql = xSql & "         ,A_日別売上F.店舗CD "
	xSql = xSql & "         ,SUM(A_日別売上F.総売上) AS 総売上累計 "
	xSql = xSql & "         ,SUM(A_日別売上F.純売上) AS 純売上累計 "
	xSql = xSql & "         ,SUM(A_日別売上F.消費税) AS 消費税累計 "
	xSql = xSql & "     FROM A_日別売上F WITH(NOLOCK) "
	xSql = xSql & "    WHERE A_日別売上F.企業CD =  " & xKigyoCd
	xSql = xSql & " 	 AND A_日別売上F.売上日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
	xSql = xSql & " GROUP BY A_日別売上F.企業CD "
	xSql = xSql & "         ,A_日別売上F.店舗CD "
	xSql = xSql & " ) AS W_売上累計 ON "

	xSql = xSql & "     W_基本.企業CD = W_売上累計.企業CD "
	xSql = xSql & "	AND W_基本.店舗CD = W_売上累計.店舗CD "
	
	'--------------------------------------------------- 仕入データ
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " ( "
	xSql = xSql & "   SELECT "
	xSql = xSql & "          S_仕入伝票HF.企業CD "
	xSql = xSql & "         ,S_仕入伝票HF.店舗CD "
	xSql = xSql & "         ,S_仕入伝票HF.精算仕入日 "
	xSql = xSql & "         ,SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END *  "
	If apstrKingakuKbn = 0 Then '本部金額
		xSql = xSql & "          S_仕入伝票HF.伝票合計金額 "
	Else						'店舗金額
		xSql = xSql & "          S_仕入伝票HF.店舗伝票合計金額 "
	End If
	xSql = xSql & "             ) AS 伝票合計金額 "
	xSql = xSql & "         ,SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END *  "
	If apstrKingakuKbn = 0 Then '本部金額
		xSql = xSql & "          S_仕入伝票HF.伝票外税消費税金額 "
	Else						'店舗金額
		xSql = xSql & "          S_仕入伝票HF.店舗伝票外税消費税金額 "
	End If
	xSql = xSql & "             ) AS 伝票外税消費税金額 "
	xSql = xSql & "     FROM W_S_仕入伝票HF_集約参照_合算データ　AS S_仕入伝票HF WITH(NOLOCK) "
	xSql = xSql & "    WHERE S_仕入伝票HF.作成日時　= '" & apstrSysDate & "'"
	xSql = xSql & "      AND S_仕入伝票HF.AspitID = '" & CStr(Session("AspitId")) & "'"
	xSql = xSql & "      AND S_仕入伝票HF.企業CD     =  " & xKigyoCd
	xSql = xSql & " 	 AND S_仕入伝票HF.精算仕入日 = '" & apstrTaisyoDate & "' "
	xSql = xSql & " 	 AND S_仕入伝票HF.経費区分 <> 1 "
	xSql = xSql & " GROUP BY S_仕入伝票HF.企業CD "
	xSql = xSql & "         ,S_仕入伝票HF.店舗CD "
	xSql = xSql & "         ,S_仕入伝票HF.精算仕入日 "
	xSql = xSql & " ) AS W_仕入 ON "

	xSql = xSql & "     W_基本.企業CD = W_仕入.企業CD "
	xSql = xSql & "	AND W_基本.店舗CD = W_仕入.店舗CD "
	xSql = xSql & "	AND W_基本.年月日 = W_仕入.精算仕入日 "

	'--------------------------------------------------- 社内間振替データ(仕入)
    If apintFurikaeHyoji = 0 Then
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & "    SELECT 企業CD AS 企業CD"
        xSql = xSql & "         , 店舗CD AS 店舗CD"
        xSql = xSql & "         , 振替日 AS 振替日"
        xSql = xSql & "         , 伝票合計金額 AS 伝票合計金額"
        xSql = xSql & "      FROM WF_日次損益_振替 WITH(NOLOCK)"
        xSql = xSql & "     WHERE 作成日時 = '" & apstrSysDate & "' "
        xSql = xSql & "       AND SESSIONID = '" & apstrSessionId & "' "
        xSql = xSql & "       AND 企業CD = " & xKigyoCd
        xSql = xSql & "       AND 振替日 = '" & apstrTaisyoDate & "' "
        xSql = xSql & "       AND 科目 = 1"
        xSql = xSql & "           ) W_振替"
        xSql = xSql & "        ON W_基本.企業CD = W_振替.企業CD"
        xSql = xSql & "       AND W_基本.店舗CD = W_振替.店舗CD"
        xSql = xSql & "       AND W_基本.年月日 = W_振替.振替日"
    End If
	
	'--------------------------------------------------- 仕入累計データ
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " ( "
	xSql = xSql & "   SELECT "
	xSql = xSql & "          S_仕入伝票HF.企業CD "
	xSql = xSql & "         ,S_仕入伝票HF.店舗CD "
	xSql = xSql & "         ,SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END *  "
	If apstrKingakuKbn = 0 Then '本部金額
		xSql = xSql & "          S_仕入伝票HF.伝票合計金額 "
	Else						'店舗金額
		xSql = xSql & "          S_仕入伝票HF.店舗伝票合計金額 "
	End If
	xSql = xSql & "             ) AS 伝票合計金額累計 "
	xSql = xSql & "         ,SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END *  "
	If apstrKingakuKbn = 0 Then '本部金額
		xSql = xSql & "          S_仕入伝票HF.伝票外税消費税金額 "
	Else						'店舗金額
		xSql = xSql & "          S_仕入伝票HF.店舗伝票外税消費税金額 "
	End If
	xSql = xSql & "             ) AS 伝票外税消費税金額累計 "
	xSql = xSql & "     FROM W_S_仕入伝票HF_集約参照_合算データ　AS S_仕入伝票HF WITH(NOLOCK) "
	xSql = xSql & "    WHERE S_仕入伝票HF.作成日時　= '" & apstrSysDate & "'"
	xSql = xSql & "      AND S_仕入伝票HF.AspitID = '" & CStr(Session("AspitId")) & "'"
	xSql = xSql & "      AND S_仕入伝票HF.企業CD     =  " & xKigyoCd
	xSql = xSql & " 	 AND S_仕入伝票HF.精算仕入日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
	xSql = xSql & " 	 AND S_仕入伝票HF.経費区分 <> 1 "
	xSql = xSql & " GROUP BY S_仕入伝票HF.企業CD "
	xSql = xSql & "         ,S_仕入伝票HF.店舗CD "
	xSql = xSql & " ) AS W_仕入累計 ON "

	xSql = xSql & "     W_基本.企業CD = W_仕入累計.企業CD "
	xSql = xSql & "	AND W_基本.店舗CD = W_仕入累計.店舗CD "

	'--------------------------------------------------- 社内間振替データ(仕入累計)
    If apintFurikaeHyoji = 0 Then
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & "    SELECT 企業CD AS 企業CD"
        xSql = xSql & "         , 店舗CD AS 店舗CD"
        xSql = xSql & "         , SUM(伝票合計金額) AS 伝票合計金額"
        xSql = xSql & "      FROM WF_日次損益_振替 WITH(NOLOCK)"
        xSql = xSql & "     WHERE 作成日時 = '" & apstrSysDate & "'"
        xSql = xSql & "       AND SESSIONID = '" & apstrSessionID & "' "
        xSql = xSql & "       AND 企業CD = " & xKigyoCd
        xSql = xSql & "       AND 振替日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
        xSql = xSql & "       AND 科目 = 1"
        xSql = xSql & "  GROUP BY 企業CD"
        xSql = xSql & "         , 店舗CD"
        xSql = xSql & "            ) W_振替累計"
        xSql = xSql & "        ON W_基本.企業CD = W_振替累計.企業CD"
        xSql = xSql & "       AND W_基本.店舗CD = W_振替累計.店舗CD"
    End If

	'--------------------------------------------------- 人件費データ
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " ( "

	If Cint(apstrJinkenhiHyoujiKbn) = 0 Then
		'----------------------------------------------------------------------人件費表示区分が「勤怠」
		xSql = xSql & "SELECT TMP_人件費.企業CD"
		xSql = xSql & "     , TMP_人件費.店舗CD"
		xSql = xSql & "     , TMP_人件費.年月日"
		xSql = xSql & "     , SUM(TMP_人件費.人件費) AS 人件費"
		xSql = xSql & "  FROM ("
		If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
			'勤怠2018以前
			xSql = xSql & "   SELECT "
			xSql = xSql & "          MAIN.企業CD AS 企業CD "
			xSql = xSql & "         ,MAIN.店舗CD AS 店舗CD "
			xSql = xSql & "         ,MAIN.年月日 AS 年月日 "
			xSql = xSql & "         ,SUM(ISNULL(SUB.人件費,0)) + SUM(ISNULL(MAIN.月給人件費,0)) "
			If apstrKoutuuhi = 0 Then '交通費表示
				xSql = xSql & "          + SUM(ISNULL(MAIN.交通費,0)) "
				xSql = xSql & "          + SUM(ISNULL(MAIN.応援交通費,0)) + SUM(ISNULL(SUB_応援先.応援交通費,0)) "
			End If
			If apstrCountMoney = 0 Then 'カウント金額
				xSql = xSql & "          + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額1,0)) + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額2,0)) + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額3,0)) "
			End If
			xSql = xSql & "          AS 人件費 "
			xSql = xSql & "     FROM ( "
			xSql = xSql & "                 SELECT "
			xSql = xSql & "                        B_勤怠F.企業CD AS 企業CD "
			xSql = xSql & "                       ,B_勤怠F.年月日 AS 年月日 "
			xSql = xSql & "                       ,B_勤怠F.店舗CD AS 店舗CD "
			xSql = xSql & "                       ,B_勤怠F.部署CD AS 部署CD "
			xSql = xSql & "                       ,SUM(CASE WHEN B_勤怠F.実労働時間 = 0 THEN B_勤怠ｻﾌﾞF.月給人件費 ELSE 0 END) AS 月給人件費 "
			xSql = xSql & "                       ,SUM(B_勤怠ｻﾌﾞF.交通費) AS 交通費 "
			xSql = xSql & "                       ,SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1) AS ｶｳﾝﾄ金額1 "
			xSql = xSql & "                       ,SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2) AS ｶｳﾝﾄ金額2 "
			xSql = xSql & "                       ,SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3) AS ｶｳﾝﾄ金額3 "
			xSql = xSql & "                       ,SUM(ISNULL(B_応援F.応援交通費,0)) AS 応援交通費 "
			xSql = xSql & "                   FROM B_勤怠F "
			xSql = xSql & "                   LEFT JOIN B_勤怠ｻﾌﾞF "
			xSql = xSql & "                     ON B_勤怠F.企業CD = B_勤怠ｻﾌﾞF.企業CD "
			xSql = xSql & "                    AND B_勤怠F.社員CD = B_勤怠ｻﾌﾞF.社員CD "
			xSql = xSql & "                    AND B_勤怠F.年月日 = B_勤怠ｻﾌﾞF.年月日 "
			xSql = xSql & "                   LEFT JOIN B_応援F "
			xSql = xSql & "                     ON B_勤怠F.企業CD = B_応援F.企業CD "
			xSql = xSql & "                    AND B_勤怠F.社員CD = B_応援F.社員CD "
			xSql = xSql & "                    AND B_勤怠F.年月日 = B_応援F.年月日 "
			xSql = xSql & "                    AND B_応援F.交通費支払元 = 0 "
			xSql = xSql & "                   INNER JOIN M_社員 WITH(NOLOCK) "
			xSql = xSql & "                     ON B_勤怠F.企業CD = M_社員.企業CD"
			xSql = xSql & "                    AND B_勤怠F.社員CD = M_社員.社員CD"
			xSql = xSql & "                  WHERE B_勤怠F.企業CD =  " & xKigyoCd 
			xSql = xSql & " 	               AND B_勤怠F.年月日 = '" & apstrTaisyoDate & "' "
			' 勤怠2018以前の仕様により日給および時給の従業員は公休時の交通費が加算されておらず、仕様を一致させる必要があるため。
			xSql = xSql & "                    AND (B_勤怠F.勤務区分 <> 2 OR M_社員.給与区分 = 0) "
			xSql = xSql & "               GROUP BY B_勤怠F.企業CD "
			xSql = xSql & "                       ,B_勤怠F.年月日 "
			xSql = xSql & "                       ,B_勤怠F.店舗CD "
			xSql = xSql & "                       ,B_勤怠F.部署CD "
			xSql = xSql & "               ) AS MAIN "
			xSql = xSql & "     INNER JOIN M_勤怠基本 WITH(NOLOCK)"
			xSql = xSql & "     ON MAIN.企業CD = M_勤怠基本.企業CD"
			xSql = xSql & "     AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
			xSql = xSql & "     LEFT JOIN B_日別実働時間F AS SUB WITH(NOLOCK) "
			xSql = xSql & "       ON MAIN.企業CD = SUB.企業CD  "
			xSql = xSql & "      AND MAIN.店舗CD = SUB.店舗CD  "
			xSql = xSql & "      AND MAIN.部署CD = SUB.部署CD  "
			xSql = xSql & "      AND MAIN.年月日 = SUB.年月日  "
			'Rev 13.8.8 edit 交通費支払元店舗が複数存在した場合に人件費が複数計上されてしまうバグ対応
			'--Start
			'xSql = xSql & "  LEFT JOIN B_応援F SUB_応援先 ON "
			xSql = xSql & "  LEFT JOIN ("
			xSql = xSql & "       SELECT 企業CD, 店舗CD, 年月日, 部署CD, SUM(応援交通費) AS 応援交通費"
			xSql = xSql & "         FROM B_応援F"
			xSql = xSql & "        WHERE 交通費支払元 = 1"
			xSql = xSql & "        GROUP BY 企業CD, 店舗CD, 年月日, 部署CD"
			xSql = xSql & "       ) SUB_応援先 ON "
			'--End
			xSql = xSql & "          MAIN.企業CD = SUB_応援先.企業CD  "
			xSql = xSql & "      AND MAIN.店舗CD = SUB_応援先.店舗CD  "
			xSql = xSql & "      AND MAIN.年月日 = SUB_応援先.年月日  "
			xSql = xSql & "      AND MAIN.部署CD = SUB_応援先.部署CD  "
			'Reb 13.8.8 edit
			'xSql = xSql & "      AND SUB_応援先.交通費支払元 = 1  "
			xSql = xSql & "    WHERE MAIN.企業CD =  " & xKigyoCd
			xSql = xSql & " 	 AND MAIN.年月日 = '" & apstrTaisyoDate & "' "
			xSql = xSql & " GROUP BY MAIN.企業CD "
			xSql = xSql & "         ,MAIN.店舗CD "
			xSql = xSql & "         ,MAIN.年月日 "
		End If
		If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
			xSql = xSql & " UNION ALL "
		End If
		If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
			'勤怠2018移行済み
			xSql = xSql & "   SELECT "
			xSql = xSql & "          MAIN.企業CD AS 企業CD "
			xSql = xSql & "         ,MAIN.店舗CD AS 店舗CD "
			xSql = xSql & "         ,MAIN.年月日 AS 年月日 "
			xSql = xSql & "         ,SUM(ISNULL(SUB.人件費,0)) + SUM(ISNULL(MAIN.月給人件費,0)) "
			If apstrKoutuuhi = 0 Then '交通費表示
				xSql = xSql & "          + SUM(ISNULL(MAIN.交通費,0)) "
				xSql = xSql & "          + SUM(ISNULL(MAIN.応援交通費,0)) + SUM(ISNULL(SUB_応援先.応援交通費,0)) "
			End If
			If apstrCountMoney = 0 Then 'カウント金額
				xSql = xSql & "          + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額1,0)) + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額2,0)) + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額3,0)) "
				xSql = xSql & "          + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額4,0)) + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額5,0)) "
				xSql = xSql & "          + SUM(ISNULL(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額1,0)) + SUM(ISNULL(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額2,0)) + SUM(ISNULL(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額3,0)) "
				xSql = xSql & "          + SUM(ISNULL(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額4,0)) + SUM(ISNULL(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額5,0)) "
			End If
			xSql = xSql & "          AS 人件費 "

			xSql = xSql & "     FROM ( "
			xSql = xSql & "                 SELECT "
			xSql = xSql & "                        B_勤怠実績F.企業CD AS 企業CD "
			xSql = xSql & "                       ,B_勤怠実績F.年月日 AS 年月日 "
			xSql = xSql & "                       ,B_勤怠実績F.店舗CD AS 店舗CD "
			xSql = xSql & "                       ,B_勤怠実績F.部署CD AS 部署CD "
			xSql = xSql & "                       ,SUM(B_勤怠実績F.交通費) AS 交通費 "
			xSql = xSql & "                       ,SUM(B_勤怠実績F.ｶｳﾝﾄ金額1) AS ｶｳﾝﾄ金額1 "
			xSql = xSql & "                       ,SUM(B_勤怠実績F.ｶｳﾝﾄ金額2) AS ｶｳﾝﾄ金額2 "
			xSql = xSql & "                       ,SUM(B_勤怠実績F.ｶｳﾝﾄ金額3) AS ｶｳﾝﾄ金額3 "
			xSql = xSql & "                       ,SUM(B_勤怠実績F.ｶｳﾝﾄ金額4) AS ｶｳﾝﾄ金額4 "
			xSql = xSql & "                       ,SUM(B_勤怠実績F.ｶｳﾝﾄ金額5) AS ｶｳﾝﾄ金額5 "
			xSql = xSql & "                       ,SUM(ISNULL(B_応援実績F.応援交通費,0)) AS 応援交通費 "
			xSql = xSql & "                       ,SUM(CASE WHEN B_勤怠実績F.実労働時間 = 0 THEN B_勤怠ｻﾌﾞF.月給人件費 ELSE 0 END) AS 月給人件費 "
			xSql = xSql & "                   FROM B_勤怠実績F "
			xSql = xSql & "                   LEFT JOIN B_応援実績F "
			xSql = xSql & "                     ON B_勤怠実績F.企業CD = B_応援実績F.企業CD "
			xSql = xSql & "                    AND B_勤怠実績F.社員CD = B_応援実績F.社員CD "
			xSql = xSql & "                    AND B_勤怠実績F.年月日 = B_応援実績F.年月日 "
			xSql = xSql & "                    AND B_応援実績F.交通費支払元 = 0 "
			xSql = xSql & "                   LEFT JOIN B_勤怠ｻﾌﾞF "
			xSql = xSql & "                     ON B_勤怠実績F.企業CD = B_勤怠ｻﾌﾞF.企業CD "
			xSql = xSql & "                    AND B_勤怠実績F.社員CD = B_勤怠ｻﾌﾞF.社員CD "
			xSql = xSql & "                    AND B_勤怠実績F.年月日 = B_勤怠ｻﾌﾞF.年月日 "
			xSql = xSql & "                   INNER JOIN M_社員 WITH(NOLOCK) "
			xSql = xSql & "                     ON B_勤怠実績F.企業CD = M_社員.企業CD"
			xSql = xSql & "                    AND B_勤怠実績F.社員CD = M_社員.社員CD"
			xSql = xSql & "                  WHERE B_勤怠実績F.企業CD =  " & xKigyoCd 
			xSql = xSql & " 	               AND B_勤怠実績F.年月日 = '" & apstrTaisyoDate & "' "
			' 勤怠2018機能の仕様により日給および時給の従業員は公休時の交通費が加算されておらず、仕様を一致させる必要があるため。
			xSql = xSql & "                    AND (B_勤怠実績F.勤務区分 <> 2 OR M_社員.給与区分 = 0) "
			xSql = xSql & "               GROUP BY B_勤怠実績F.企業CD "
			xSql = xSql & "                       ,B_勤怠実績F.年月日 "
			xSql = xSql & "                       ,B_勤怠実績F.店舗CD "
			xSql = xSql & "                       ,B_勤怠実績F.部署CD "
			xSql = xSql & "               ) AS MAIN  "
			xSql = xSql & "     INNER JOIN M_勤怠基本 WITH(NOLOCK)"
			xSql = xSql & "     ON MAIN.企業CD = M_勤怠基本.企業CD"
			xSql = xSql & "     AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
			xSql = xSql & "     LEFT JOIN B_日別実働時間F AS SUB WITH(NOLOCK) "
			xSql = xSql & "       ON MAIN.企業CD = SUB.企業CD  "
			xSql = xSql & "      AND MAIN.店舗CD = SUB.店舗CD  "
			xSql = xSql & "      AND MAIN.部署CD = SUB.部署CD  "
			xSql = xSql & "      AND MAIN.年月日 = SUB.年月日  "
			xSql = xSql & "  LEFT JOIN ("
			xSql = xSql & "       SELECT 企業CD, 店舗CD, 年月日, 部署CD, SUM(応援交通費) AS 応援交通費"
			xSql = xSql & "         FROM B_応援実績F"
			xSql = xSql & "        WHERE 交通費支払元 = 1"
			xSql = xSql & "        GROUP BY 企業CD, 店舗CD, 年月日, 部署CD"
			xSql = xSql & "       ) SUB_応援先 ON "
			xSql = xSql & "          MAIN.企業CD = SUB_応援先.企業CD  "
			xSql = xSql & "      AND MAIN.店舗CD = SUB_応援先.店舗CD  "
			xSql = xSql & "      AND MAIN.年月日 = SUB_応援先.年月日  "
			xSql = xSql & "      AND MAIN.部署CD = SUB_応援先.部署CD  "
			xSql = xSql & "  LEFT JOIN ("
			xSql = xSql & "       SELECT 企業CD, 店舗CD, 年月日, 部署CD"
			xSql = xSql & "             ,SUM(ｶｳﾝﾄ金額1) AS ｶｳﾝﾄ金額1 "
			xSql = xSql & "             ,SUM(ｶｳﾝﾄ金額2) AS ｶｳﾝﾄ金額2 "
			xSql = xSql & "             ,SUM(ｶｳﾝﾄ金額3) AS ｶｳﾝﾄ金額3 "
			xSql = xSql & "             ,SUM(ｶｳﾝﾄ金額4) AS ｶｳﾝﾄ金額4 "
			xSql = xSql & "             ,SUM(ｶｳﾝﾄ金額5) AS ｶｳﾝﾄ金額5 "
			xSql = xSql & "         FROM B_応援実績F"
			xSql = xSql & "        GROUP BY 企業CD, 店舗CD, 年月日, 部署CD"
			xSql = xSql & "       ) SUB_応援ｶｳﾝﾄ金額 ON "
			xSql = xSql & "          MAIN.企業CD = SUB_応援ｶｳﾝﾄ金額.企業CD  "
			xSql = xSql & "      AND MAIN.店舗CD = SUB_応援ｶｳﾝﾄ金額.店舗CD  "
			xSql = xSql & "      AND MAIN.年月日 = SUB_応援ｶｳﾝﾄ金額.年月日  "
			xSql = xSql & "      AND MAIN.部署CD = SUB_応援ｶｳﾝﾄ金額.部署CD  "
			xSql = xSql & "    WHERE MAIN.企業CD =  " & xKigyoCd
			xSql = xSql & " 	 AND MAIN.年月日 = '" & apstrTaisyoDate & "' "
			xSql = xSql & " GROUP BY MAIN.企業CD "
			xSql = xSql & "         ,MAIN.店舗CD "
			xSql = xSql & "         ,MAIN.年月日 "
		End If
		xSql = xSql & " ) TMP_人件費"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       TMP_人件費.企業CD"
		xSql = xSql & "     , TMP_人件費.店舗CD"
		xSql = xSql & "     , TMP_人件費.年月日"
	Else
		'----------------------------------------------------------------------人件費表示区分が「経費」
		If Cint(apstrKeihiHyoujiKbn) = 1 Then
		   '------------------------------------------------------------------------------------------経費表示区分が「実績」
			xSql = xSql & "   SELECT "
			xSql = xSql & "          F_経費実績F.企業CD "
			xSql = xSql & "         ,F_経費実績F.店舗CD "
			xSql = xSql & "         ,F_経費実績F.年月日 "
			xSql = xSql & "         ,SUM(F_経費実績F.実績金額) AS 人件費 "
			xSql = xSql & "     FROM F_経費実績F WITH(NOLOCK) "
			xSql = xSql & "    INNER JOIN ( "
			xSql = xSql & "                 SELECT * "
			xSql = xSql & "                   FROM M_科目 "
			xSql = xSql & "                  WHERE M_科目.企業CD =  " & xKigyoCd 
			xSql = xSql & "                    AND 経費区分      = 1 "
			xSql = xSql & "                    AND 人件費区分    = 1 "
			xSql = xSql & "               ) AS M_科目 ON  "
			xSql = xSql & "          F_経費実績F.企業CD = M_科目.企業CD  "
			xSql = xSql & "      AND F_経費実績F.科目CD = M_科目.科目CD  "
			xSql = xSql & "    WHERE F_経費実績F.企業CD     =  " & xKigyoCd
			xSql = xSql & " 	 AND F_経費実績F.年月日 = '" & apstrTaisyoDate & "' "
			xSql = xSql & " GROUP BY F_経費実績F.企業CD "
			xSql = xSql & "         ,F_経費実績F.店舗CD "
			xSql = xSql & "         ,F_経費実績F.年月日 "
		Else
		   '------------------------------------------------------------------------------------------経費表示区分が「予算」
			xSql = xSql & "   SELECT "
			xSql = xSql & "          F_経費予算F.企業CD "
			xSql = xSql & "         ,F_経費予算F.店舗CD "
			xSql = xSql & "         ,'" & apstrTaisyoDate & "' AS 年月日 "
			If apstrTaisyoDate = apstrTaisyoDateTo Then
				'対象年月日＝【対象期間To】の場合
				xSql = xSql & "          ,CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
				xSql = xSql & "                ELSE SUM(F_経費予算F.予算金額) - ( "
				Select Case CLng(xRoundKbn)
				Case 0
					'四捨五入
					xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ", 0, 0) "
				Case 1
					'切り上げ
					xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ") "
				Case 2
					'切り捨て
					xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ", 0, 1) "
				End Select
				xSql = xSql & "                  * " & apstrTaisyoDateCount - 1 & " ) END AS 人件費 "
			Else
				'対象年月日≠【対象期間To】の場合
				xSql = xSql & "          ,CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
				xSql = xSql & "                ELSE ( "
				Select Case CLng(xRoundKbn)
				Case 0
					'四捨五入
					xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ", 0, 0) "
				Case 1
					'切り上げ
					xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ") "
				Case 2
					'切り捨て
					xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ", 0, 1) "
				End Select
				xSql = xSql & "           ) END AS 人件費 "
			End If		
			xSql = xSql & "     FROM F_経費予算F WITH(NOLOCK) "
			xSql = xSql & "    INNER JOIN ( "
			xSql = xSql & "                 SELECT * "
			xSql = xSql & "                   FROM M_科目 "
			xSql = xSql & "                  WHERE M_科目.企業CD =  " & xKigyoCd 
			xSql = xSql & "                    AND 経費区分      = 1 "
			xSql = xSql & "                    AND 人件費区分    = 1 "
			xSql = xSql & "               ) AS M_科目 ON  "
			xSql = xSql & "          F_経費予算F.企業CD = M_科目.企業CD  "
			xSql = xSql & "      AND F_経費予算F.科目CD = M_科目.科目CD  "
			xSql = xSql & "    WHERE F_経費予算F.企業CD =  " & xKigyoCd
			xSql = xSql & " 	 AND F_経費予算F.年月   = '" & apstrTaisyoMonth & "' "
			xSql = xSql & " GROUP BY F_経費予算F.企業CD "
			xSql = xSql & "         ,F_経費予算F.店舗CD "
		End If
	End If

	xSql = xSql & " ) AS W_人件費 ON "

	xSql = xSql & "     W_基本.企業CD = W_人件費.企業CD "
	xSql = xSql & "	AND W_基本.店舗CD = W_人件費.店舗CD "
	xSql = xSql & "	AND W_基本.年月日 = W_人件費.年月日 "

	'--------------------------------------------------- 人件費累計データ
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " ( "

	If Cint(apstrJinkenhiHyoujiKbn) = 0 Then
		'----------------------------------------------------------------------人件費表示区分が「勤怠」
		xSql = xSql & "SELECT TMP_人件費累計.企業CD"
		xSql = xSql & "     , TMP_人件費累計.店舗CD"
		xSql = xSql & "     , SUM(TMP_人件費累計.人件費累計) AS 人件費累計"
		xSql = xSql & "  FROM ("
		If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
			'勤怠2018以前
			xSql = xSql & "   SELECT "
			xSql = xSql & "          MAIN.企業CD AS 企業CD "
			xSql = xSql & "         ,MAIN.店舗CD AS 店舗CD "
			xSql = xSql & "         ,SUM(ISNULL(SUB.人件費,0)) + SUM(ISNULL(MAIN.月給人件費,0)) "
			If apstrKoutuuhi = 0 Then '交通費表示
				xSql = xSql & "          + SUM(ISNULL(MAIN.交通費,0)) "
				xSql = xSql & "          + SUM(ISNULL(MAIN.応援交通費,0)) + SUM(ISNULL(SUB_応援先.応援交通費,0)) "
			End If
			If apstrCountMoney = 0 Then 'カウント金額
				xSql = xSql & "          + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額1,0)) + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額2,0)) + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額3,0)) "
			End If
			xSql = xSql & "          AS 人件費累計 "
			xSql = xSql & "     FROM ( "
			xSql = xSql & "                 SELECT "
			xSql = xSql & "                        B_勤怠F.企業CD AS 企業CD "
			xSql = xSql & "                       ,B_勤怠F.店舗CD AS 店舗CD "
			xSql = xSql & "                       ,B_勤怠F.部署CD AS 部署CD "
			xSql = xSql & "                       ,SUM(CASE WHEN B_勤怠F.実労働時間 = 0 THEN B_勤怠ｻﾌﾞF.月給人件費 ELSE 0 END) AS 月給人件費 "
			xSql = xSql & "                       ,SUM(B_勤怠ｻﾌﾞF.交通費) AS 交通費 "
			xSql = xSql & "                       ,SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1) AS ｶｳﾝﾄ金額1 "
			xSql = xSql & "                       ,SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2) AS ｶｳﾝﾄ金額2 "
			xSql = xSql & "                       ,SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3) AS ｶｳﾝﾄ金額3 "
			xSql = xSql & "                       ,SUM(B_応援F.応援交通費) AS 応援交通費 "
			xSql = xSql & "                   FROM B_勤怠F "
			xSql = xSql & "                   LEFT JOIN B_勤怠ｻﾌﾞF "
			xSql = xSql & "                     ON B_勤怠F.企業CD = B_勤怠ｻﾌﾞF.企業CD "
			xSql = xSql & "                    AND B_勤怠F.社員CD = B_勤怠ｻﾌﾞF.社員CD "
			xSql = xSql & "                    AND B_勤怠F.年月日 = B_勤怠ｻﾌﾞF.年月日 "
			xSql = xSql & "                   LEFT JOIN B_応援F "
			xSql = xSql & "                     ON B_勤怠F.企業CD = B_応援F.企業CD "
			xSql = xSql & "                    AND B_勤怠F.社員CD = B_応援F.社員CD "
			xSql = xSql & "                    AND B_勤怠F.年月日 = B_応援F.年月日 "
			xSql = xSql & "                    AND B_応援F.交通費支払元 = 0 "
			xSql = xSql & "                   INNER JOIN M_社員 WITH(NOLOCK) "
			xSql = xSql & "                     ON B_勤怠F.企業CD = M_社員.企業CD"
			xSql = xSql & "                    AND B_勤怠F.社員CD = M_社員.社員CD"
			xSql = xSql & "                  WHERE B_勤怠F.企業CD =  " & xKigyoCd 
			xSql = xSql & " 	               AND B_勤怠F.年月日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
			' 勤怠2018以前の仕様により日給および時給の従業員は公休時の交通費が加算されておらず、仕様を一致させる必要があるため。
			xSql = xSql & "                    AND (B_勤怠F.勤務区分 <> 2 OR M_社員.給与区分 = 0) "
			xSql = xSql & "               GROUP BY B_勤怠F.企業CD "
			xSql = xSql & "                       ,B_勤怠F.店舗CD "
			xSql = xSql & "                       ,B_勤怠F.部署CD "
			xSql = xSql & "               ) AS MAIN "
			xSql = xSql & "        LEFT JOIN  ( "
			xSql = xSql & "            SELECT "
			xSql = xSql & "                   B_日別実働時間F.企業CD AS 企業CD "
			xSql = xSql & "                  ,B_日別実働時間F.店舗CD AS 店舗CD "
			xSql = xSql & "                  ,B_日別実働時間F.部署CD AS 部署CD "
			xSql = xSql & "                  ,SUM( B_日別実働時間F.人件費 ) AS 人件費 "
			xSql = xSql & "            FROM B_日別実働時間F "
			xSql = xSql & "            INNER JOIN M_勤怠基本 WITH(NOLOCK)"
			xSql = xSql & "            ON B_日別実働時間F.企業CD = M_勤怠基本.企業CD"
			xSql = xSql & "            AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_BEFORE_2018
			xSql = xSql & "           WHERE B_日別実働時間F.企業CD =  " & xKigyoCd
			xSql = xSql & " 	        AND B_日別実働時間F.年月日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
			xSql = xSql & "        GROUP BY B_日別実働時間F.企業CD "
			xSql = xSql & "                ,B_日別実働時間F.店舗CD "
			xSql = xSql & "                ,B_日別実働時間F.部署CD "
			xSql = xSql & "          ) AS SUB "
			xSql = xSql & "       ON MAIN.企業CD = SUB.企業CD  "
			xSql = xSql & "      AND MAIN.店舗CD = SUB.店舗CD  "
			xSql = xSql & "      AND MAIN.部署CD = SUB.部署CD  "
			'Rev 13.8.8 edit 交通費支払元店舗が複数存在した場合に人件費が複数計上されてしまうバグ対応
			'--Start
			'xSql = xSql & "     LEFT JOIN B_応援F SUB_応援先 ON "
			xSql = xSql & "  LEFT JOIN ("
			xSql = xSql & "       SELECT 企業CD, 店舗CD, 部署CD, SUM(応援交通費) AS 応援交通費"
			xSql = xSql & "         FROM B_応援F"
			xSql = xSql & "        WHERE 企業CD =  " & xKigyoCd 
			xSql = xSql & " 	     AND 年月日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
			xSql = xSql & "          AND 交通費支払元 = 1"
			xSql = xSql & "        GROUP BY 企業CD, 店舗CD, 部署CD"
			xSql = xSql & "       ) SUB_応援先 ON "
			'--End
			xSql = xSql & "          MAIN.企業CD = SUB_応援先.企業CD  "
			xSql = xSql & "      AND MAIN.店舗CD = SUB_応援先.店舗CD  "
			xSql = xSql & "      AND MAIN.部署CD = SUB_応援先.部署CD  "
			'Reb 13.8.8 edit		
			'xSql = xSql & "      AND SUB_応援先.交通費支払元 = 1  "
			xSql = xSql & " GROUP BY MAIN.企業CD "
			xSql = xSql & "         ,MAIN.店舗CD "
		End If
		If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Then
			xSql = xSql & " UNION ALL "
		End If
		If apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BOTH Or apstrKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then
			'勤怠2018移行済み
			xSql = xSql & "   SELECT "
			xSql = xSql & "          MAIN.企業CD AS 企業CD "
			xSql = xSql & "         ,MAIN.店舗CD AS 店舗CD "
			xSql = xSql & "         ,SUM(ISNULL(SUB.人件費,0)) + SUM(ISNULL(MAIN.月給人件費,0)) "
			If apstrKoutuuhi = 0 Then '交通費表示
				xSql = xSql & "          + SUM(ISNULL(MAIN.交通費,0)) "
				xSql = xSql & "          + SUM(ISNULL(MAIN.応援交通費,0)) + SUM(ISNULL(SUB_応援先.応援交通費,0)) "
			End If
			If apstrCountMoney = 0 Then 'カウント金額
				xSql = xSql & "          + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額1,0)) + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額2,0)) + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額3,0)) "
				xSql = xSql & "          + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額4,0)) + SUM(ISNULL(MAIN.ｶｳﾝﾄ金額5,0)) "
				xSql = xSql & "          + SUM(ISNULL(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額1,0)) + SUM(ISNULL(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額2,0)) + SUM(ISNULL(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額3,0)) "
				xSql = xSql & "          + SUM(ISNULL(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額4,0)) + SUM(ISNULL(SUB_応援ｶｳﾝﾄ金額.ｶｳﾝﾄ金額5,0)) "
			End If
			xSql = xSql & "          AS 人件費累計 "
			xSql = xSql & "     FROM ( "
			xSql = xSql & "                 SELECT "
			xSql = xSql & "                        B_勤怠実績F.企業CD AS 企業CD "
			xSql = xSql & "                       ,B_勤怠実績F.店舗CD AS 店舗CD "
			xSql = xSql & "                       ,B_勤怠実績F.部署CD AS 部署CD "
			xSql = xSql & "                       ,SUM(B_勤怠実績F.交通費) AS 交通費 "
			xSql = xSql & "                       ,SUM(B_勤怠実績F.ｶｳﾝﾄ金額1) AS ｶｳﾝﾄ金額1 "
			xSql = xSql & "                       ,SUM(B_勤怠実績F.ｶｳﾝﾄ金額2) AS ｶｳﾝﾄ金額2 "
			xSql = xSql & "                       ,SUM(B_勤怠実績F.ｶｳﾝﾄ金額3) AS ｶｳﾝﾄ金額3 "
			xSql = xSql & "                       ,SUM(B_勤怠実績F.ｶｳﾝﾄ金額4) AS ｶｳﾝﾄ金額4 "
			xSql = xSql & "                       ,SUM(B_勤怠実績F.ｶｳﾝﾄ金額5) AS ｶｳﾝﾄ金額5 "
			xSql = xSql & "                       ,SUM(B_応援実績F.応援交通費) AS 応援交通費 "
			xSql = xSql & "                       ,SUM(CASE WHEN B_勤怠実績F.実労働時間 = 0 THEN B_勤怠ｻﾌﾞF.月給人件費 ELSE 0 END) AS 月給人件費 "
			xSql = xSql & "                   FROM B_勤怠実績F "
			xSql = xSql & "                   LEFT JOIN B_応援実績F "
			xSql = xSql & "                     ON B_勤怠実績F.企業CD = B_応援実績F.企業CD "
			xSql = xSql & "                    AND B_勤怠実績F.社員CD = B_応援実績F.社員CD "
			xSql = xSql & "                    AND B_勤怠実績F.年月日 = B_応援実績F.年月日 "
			xSql = xSql & "                    AND B_応援実績F.交通費支払元 = 0 "
			xSql = xSql & "                   LEFT JOIN B_勤怠ｻﾌﾞF "
			xSql = xSql & "                     ON B_勤怠実績F.企業CD = B_勤怠ｻﾌﾞF.企業CD "
			xSql = xSql & "                    AND B_勤怠実績F.社員CD = B_勤怠ｻﾌﾞF.社員CD "
			xSql = xSql & "                    AND B_勤怠実績F.年月日 = B_勤怠ｻﾌﾞF.年月日 "
			xSql = xSql & "                   INNER JOIN M_社員 WITH(NOLOCK) "
			xSql = xSql & "                     ON B_勤怠実績F.企業CD = M_社員.企業CD"
			xSql = xSql & "                    AND B_勤怠実績F.社員CD = M_社員.社員CD"
			xSql = xSql & "                  WHERE B_勤怠実績F.企業CD =  " & xKigyoCd 
			xSql = xSql & " 	               AND B_勤怠実績F.年月日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
			' 勤怠2018機能の仕様により日給および時給の従業員は公休時の交通費が加算されておらず、仕様を一致させる必要があるため。
			xSql = xSql & "                    AND (B_勤怠実績F.勤務区分 <> 2 OR M_社員.給与区分 = 0) "
			xSql = xSql & "               GROUP BY B_勤怠実績F.企業CD "
			xSql = xSql & "                       ,B_勤怠実績F.店舗CD "
			xSql = xSql & "                       ,B_勤怠実績F.部署CD "
			xSql = xSql & "               ) AS MAIN  "
			xSql = xSql & "        LEFT JOIN ( "
			xSql = xSql & "            SELECT "
			xSql = xSql & "                   B_日別実働時間F.企業CD AS 企業CD "
			xSql = xSql & "                  ,B_日別実働時間F.店舗CD AS 店舗CD "
			xSql = xSql & "                  ,B_日別実働時間F.部署CD AS 部署CD "
			xSql = xSql & "                  ,SUM( B_日別実働時間F.人件費 ) AS 人件費 "
			xSql = xSql & "            FROM B_日別実働時間F "
			xSql = xSql & "            INNER JOIN M_勤怠基本 WITH(NOLOCK)"
			xSql = xSql & "            ON B_日別実働時間F.企業CD = M_勤怠基本.企業CD"
			xSql = xSql & "            AND M_勤怠基本.勤怠使用区分 = " & P_CON_KINTAI_USE_KUBUN_AFTER_2018
			xSql = xSql & "           WHERE B_日別実働時間F.企業CD =  " & xKigyoCd
			xSql = xSql & " 	        AND B_日別実働時間F.年月日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
			xSql = xSql & "        GROUP BY B_日別実働時間F.企業CD "
			xSql = xSql & "                ,B_日別実働時間F.店舗CD "
			xSql = xSql & "                ,B_日別実働時間F.部署CD "
			xSql = xSql & "          ) AS SUB "
			xSql = xSql & "       ON MAIN.企業CD = SUB.企業CD  "
			xSql = xSql & "      AND MAIN.店舗CD = SUB.店舗CD  "
			xSql = xSql & "      AND MAIN.部署CD = SUB.部署CD  "
			xSql = xSql & "  LEFT JOIN ("
			xSql = xSql & "       SELECT 企業CD, 店舗CD, 部署CD, SUM(応援交通費) AS 応援交通費"
			xSql = xSql & "         FROM B_応援実績F"
			xSql = xSql & "        WHERE 企業CD =  " & xKigyoCd 
			xSql = xSql & " 	     AND 年月日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
			xSql = xSql & "          AND 交通費支払元 = 1"
			xSql = xSql & "        GROUP BY 企業CD, 店舗CD, 部署CD"
			xSql = xSql & "       ) SUB_応援先 ON "
			xSql = xSql & "          MAIN.企業CD = SUB_応援先.企業CD  "
			xSql = xSql & "      AND MAIN.店舗CD = SUB_応援先.店舗CD  "
			xSql = xSql & "      AND MAIN.部署CD = SUB_応援先.部署CD  "
			xSql = xSql & "  LEFT JOIN ("
			xSql = xSql & "       SELECT 企業CD, 店舗CD, 部署CD"
			xSql = xSql & "             ,SUM(ｶｳﾝﾄ金額1) AS ｶｳﾝﾄ金額1 "
			xSql = xSql & "             ,SUM(ｶｳﾝﾄ金額2) AS ｶｳﾝﾄ金額2 "
			xSql = xSql & "             ,SUM(ｶｳﾝﾄ金額3) AS ｶｳﾝﾄ金額3 "
			xSql = xSql & "             ,SUM(ｶｳﾝﾄ金額4) AS ｶｳﾝﾄ金額4 "
			xSql = xSql & "             ,SUM(ｶｳﾝﾄ金額5) AS ｶｳﾝﾄ金額5 "
			xSql = xSql & "         FROM B_応援実績F"
			xSql = xSql & "        WHERE 企業CD =  " & xKigyoCd 
			xSql = xSql & " 	     AND 年月日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
			xSql = xSql & "        GROUP BY 企業CD, 店舗CD, 部署CD"
			xSql = xSql & "       ) SUB_応援ｶｳﾝﾄ金額 ON "
			xSql = xSql & "          MAIN.企業CD = SUB_応援ｶｳﾝﾄ金額.企業CD  "
			xSql = xSql & "      AND MAIN.店舗CD = SUB_応援ｶｳﾝﾄ金額.店舗CD  "
			xSql = xSql & "      AND MAIN.部署CD = SUB_応援ｶｳﾝﾄ金額.部署CD  "
			xSql = xSql & " GROUP BY MAIN.企業CD "
			xSql = xSql & "         ,MAIN.店舗CD "
		End If
		xSql = xSql & " ) TMP_人件費累計"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       TMP_人件費累計.企業CD"
		xSql = xSql & "     , TMP_人件費累計.店舗CD"
	Else
		'----------------------------------------------------------------------人件費表示区分が「経費」
		If Cint(apstrKeihiHyoujiKbn) = 1 Then
		   '------------------------------------------------------------------------------------------経費表示区分が「実績」
			xSql = xSql & "   SELECT "
			xSql = xSql & "          F_経費実績F.企業CD "
			xSql = xSql & "         ,F_経費実績F.店舗CD "
			xSql = xSql & "         ,SUM(F_経費実績F.実績金額) AS 人件費累計 "
			xSql = xSql & "     FROM F_経費実績F WITH(NOLOCK) "
			xSql = xSql & "    INNER JOIN ( "
			xSql = xSql & "                 SELECT * "
			xSql = xSql & "                   FROM M_科目 "
			xSql = xSql & "                  WHERE M_科目.企業CD =  " & xKigyoCd 
			xSql = xSql & "                    AND 経費区分      = 1 "
			xSql = xSql & "                    AND 人件費区分    = 1 "
			xSql = xSql & "               ) AS M_科目 ON  "
			xSql = xSql & "          F_経費実績F.企業CD = M_科目.企業CD  "
			xSql = xSql & "      AND F_経費実績F.科目CD = M_科目.科目CD  "
			xSql = xSql & "    WHERE F_経費実績F.企業CD     =  " & xKigyoCd
			xSql = xSql & " 	 AND F_経費実績F.年月日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
			xSql = xSql & " GROUP BY F_経費実績F.企業CD "
			xSql = xSql & "         ,F_経費実績F.店舗CD "
		Else
		   '------------------------------------------------------------------------------------------経費表示区分が「予算」
			xSql = xSql & "   SELECT "
			xSql = xSql & "          F_経費予算F.企業CD "
			xSql = xSql & "         ,F_経費予算F.店舗CD "
			If apstrTaisyoDate = apstrTaisyoDateTo Then
				'対象年月日＝【対象期間To】の場合
				xSql = xSql & "          ,CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
				xSql = xSql & "                ELSE SUM(F_経費予算F.予算金額) "
				xSql = xSql & "           END AS 人件費累計 "
			Else
				'対象年月日≠【対象期間To】の場合
				xSql = xSql & "          ,CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
				xSql = xSql & "                ELSE ( "
				Select Case CLng(xRoundKbn)
				Case 0
					'四捨五入
					xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ", 0, 0) "
				Case 1
					'切り上げ
					xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ") "
				Case 2
					'切り捨て
					xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ", 0, 1) "
				End Select
				xSql = xSql & " * " & CLng(DateDiff("d", apstrTaisyoDateFrom, apstrTaisyoDate)) + 1
				xSql = xSql & "           ) END AS 人件費累計 "
			End If		
			xSql = xSql & "     FROM F_経費予算F WITH(NOLOCK) "
			xSql = xSql & "    INNER JOIN ( "
			xSql = xSql & "                 SELECT * "
			xSql = xSql & "                   FROM M_科目 "
			xSql = xSql & "                  WHERE M_科目.企業CD =  " & xKigyoCd 
			xSql = xSql & "                    AND 経費区分      = 1 "
			xSql = xSql & "                    AND 人件費区分    = 1 "
			xSql = xSql & "               ) AS M_科目 ON  "
			xSql = xSql & "          F_経費予算F.企業CD = M_科目.企業CD  "
			xSql = xSql & "      AND F_経費予算F.科目CD = M_科目.科目CD  "
			xSql = xSql & "    WHERE F_経費予算F.企業CD =  " & xKigyoCd
			xSql = xSql & " 	 AND F_経費予算F.年月   = '" & apstrTaisyoMonth & "' "
			xSql = xSql & " GROUP BY F_経費予算F.企業CD "
			xSql = xSql & "         ,F_経費予算F.店舗CD "
		End If
	End If

	xSql = xSql & " ) AS W_人件費累計 ON "

	xSql = xSql & "     W_基本.企業CD = W_人件費累計.企業CD "
	xSql = xSql & "	AND W_基本.店舗CD = W_人件費累計.店舗CD "

	'--------------------------------------------------- 経費データ
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " ( "

	If Cint(apstrKeihiHyoujiKbn) = 1 Then
		'----------------------------------------------------------------------経費表示区分が「実績」
		xSql = xSql & "   SELECT "
		xSql = xSql & "          MAIN.企業CD AS 企業CD "
		xSql = xSql & "         ,MAIN.店舗CD AS 店舗CD "
		xSql = xSql & "         ,MAIN.年月日 AS 年月日 "
		xSql = xSql & "         ,SUM(MAIN.実績金額) AS 予算金額 "
		xSql = xSql & "     FROM "
		xSql = xSql & "          ( "
		xSql = xSql & "            SELECT "
		xSql = xSql & "                   S_仕入伝票HF.企業CD AS 企業CD "
		xSql = xSql & "                  ,S_仕入伝票HF.店舗CD AS 店舗CD "
		xSql = xSql & "                  ,S_仕入伝票HF.精算仕入日 AS 年月日 "
		xSql = xSql & "                  ,SUM(CASE WHEN (M_売上基本.分析金額 = 0 OR M_売上基本.分析金額 = 2) THEN "
		xSql = xSql & "                                  CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
		If apstrKingakuKbn = 0 Then '本部金額
			xSql = xSql & "                                        (S_仕入伝票HF.伝票合計金額 + S_仕入伝票HF.伝票外税消費税金額) "
		Else						'店舗金額
			xSql = xSql & "                                        (S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額) "
		End If
		xSql = xSql & "                       ELSE  "
		xSql = xSql & "                                  CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
		If apstrKingakuKbn = 0 Then '本部金額
			xSql = xSql & "                                        S_仕入伝票HF.伝票合計金額 "
		Else						'店舗金額
			xSql = xSql & "                                        S_仕入伝票HF.店舗伝票合計金額 "
		End If
		xSql = xSql & "                       END) AS 実績金額 "
		xSql = xSql & "            FROM W_S_仕入伝票HF_集約参照_合算データ AS S_仕入伝票HF WITH(NOLOCK) "

		xSql = xSql & "             LEFT JOIN M_売上基本 ON "
		xSql = xSql & "                  S_仕入伝票HF.企業CD = M_売上基本.企業CD  "

		xSql = xSql & "           WHERE S_仕入伝票HF.作成日時　= '" & apstrSysDate & "'"
		xSql = xSql & "             AND S_仕入伝票HF.AspitID = '" & CStr(Session("AspitId")) & "'"
		xSql = xSql & "             AND S_仕入伝票HF.企業CD     =  " & xKigyoCd
		xSql = xSql & " 	        AND S_仕入伝票HF.精算仕入日 = '" & apstrTaisyoDate & "' "
		xSql = xSql & "           　AND S_仕入伝票HF.経費区分 = 1  "
		xSql = xSql & "           　AND S_仕入伝票HF.人件費区分 = 0 "
		xSql = xSql & "           　AND S_仕入伝票HF.予算区分 <> 1 "
		xSql = xSql & "        GROUP BY S_仕入伝票HF.企業CD "
		xSql = xSql & "                ,S_仕入伝票HF.店舗CD "
		xSql = xSql & "                ,S_仕入伝票HF.精算仕入日 "

		xSql = xSql & "        UNION ALL "

		xSql = xSql & "            SELECT "
		xSql = xSql & "                   F_経費実績F.企業CD AS 企業CD "
		xSql = xSql & "                  ,F_経費実績F.店舗CD AS 店舗CD "
		xSql = xSql & "                  ,F_経費実績F.年月日 AS 年月日 "
		xSql = xSql & "                  ,SUM(F_経費実績F.実績金額) AS 実績金額 "
		xSql = xSql & "              FROM F_経費実績F WITH(NOLOCK) "
		xSql = xSql & "             INNER JOIN ( "
		xSql = xSql & "                          SELECT * "
		xSql = xSql & "                            FROM M_科目 "
		xSql = xSql & "                           WHERE M_科目.企業CD =  " & xKigyoCd 
		xSql = xSql & "                             AND 経費区分      = 1 "
		xSql = xSql & "                             AND 人件費区分    = 0 "
		xSql = xSql & "                             AND 予算区分     <> 1 "
		xSql = xSql & "                        ) AS M_科目 ON  "
		xSql = xSql & "                    F_経費実績F.企業CD = M_科目.企業CD  "
		xSql = xSql & "                AND F_経費実績F.科目CD = M_科目.科目CD  "
		xSql = xSql & "              WHERE F_経費実績F.企業CD =  " & xKigyoCd
		xSql = xSql & " 	           AND F_経費実績F.年月日 = '" & apstrTaisyoDate & "' "
		xSql = xSql & "           GROUP BY F_経費実績F.企業CD "
		xSql = xSql & "                   ,F_経費実績F.店舗CD "
		xSql = xSql & "                   ,F_経費実績F.年月日 "

		'----------------------------------------------------------------------社内間振替金額(含む)
        If apintFurikaeHyoji = 0 Then
            xSql = xSql & " UNION ALL ("
            xSql = xSql & "     SELECT 企業CD"
            xSql = xSql & "          , 店舗CD"
            xSql = xSql & "          , 振替日 年月日"
            xSql = xSql & "          , 伝票合計金額 実績金額"
            xSql = xSql & "       FROM WF_日次損益_振替 WITH(NOLOCK)"
            xSql = xSql & "      WHERE 作成日時 =  '" & apstrSysDate & "'"
            xSql = xSql & "        AND SESSIONID = '" & apstrSessionID & "' " 
            xSql = xSql & "        AND 企業CD = " & xKigyoCd
            xSql = xSql & "        AND 振替日 = '" & apstrTaisyoDate & "' "
            xSql = xSql & "        AND 科目 = 3" 
            xSql = xSql & "            )" 
        End If

		xSql = xSql & "          ) AS MAIN "
		xSql = xSql & " GROUP BY MAIN.企業CD "
		xSql = xSql & "         ,MAIN.店舗CD "
		xSql = xSql & "         ,MAIN.年月日 "
		
	Else
		'----------------------------------------------------------------------経費表示区分が「予算」
		xSql = xSql & "   SELECT "
		xSql = xSql & "          F_経費予算F.企業CD "
		xSql = xSql & "         ,F_経費予算F.店舗CD "
		xSql = xSql & "         ,'" & apstrTaisyoDate & "' AS 年月日 "
		If apstrTaisyoDate = apstrTaisyoDateTo Then
			'対象年月日＝【対象期間To】の場合
			xSql = xSql & "          ,CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
			xSql = xSql & "                ELSE SUM(F_経費予算F.予算金額) - ( "
			Select Case CLng(xRoundKbn)
			Case 0
				'四捨五入
				xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ", 0, 0) "
			Case 1
				'切り上げ
				xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ") "
			Case 2
				'切り捨て
				xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ", 0, 1) "
			End Select
			xSql = xSql & "                  * " & apstrTaisyoDateCount - 1 & " ) END AS 予算金額 "
		Else
			'対象年月日≠【対象期間To】の場合
			xSql = xSql & "          ,CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
			xSql = xSql & "                ELSE ( "
			Select Case CLng(xRoundKbn)
			Case 0
				'四捨五入
				xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ", 0, 0) "
			Case 1
				'切り上げ
				xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ") "
			Case 2
				'切り捨て
				xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ", 0, 1) "
			End Select
			xSql = xSql & "           ) END AS 予算金額 "
		End If		
		xSql = xSql & "     FROM F_経費予算F WITH(NOLOCK) "
		xSql = xSql & "    INNER JOIN ( "
		xSql = xSql & "                 SELECT * "
		xSql = xSql & "                   FROM M_科目 "
		xSql = xSql & "                  WHERE M_科目.企業CD =  " & xKigyoCd 
		xSql = xSql & "                    AND 経費区分      = 1 "
		xSql = xSql & "                    AND 人件費区分    = 0 "
		xSql = xSql & "               ) AS M_科目 ON  "
		xSql = xSql & "          F_経費予算F.企業CD = M_科目.企業CD  "
		xSql = xSql & "      AND F_経費予算F.科目CD = M_科目.科目CD  "
		xSql = xSql & "    WHERE F_経費予算F.企業CD =  " & xKigyoCd
		xSql = xSql & " 	 AND F_経費予算F.年月   = '" & apstrTaisyoMonth & "' "
		xSql = xSql & " GROUP BY F_経費予算F.企業CD "
		xSql = xSql & "         ,F_経費予算F.店舗CD "
	
	End If

	xSql = xSql & " ) AS W_経費 ON "

	xSql = xSql & "     W_基本.企業CD = W_経費.企業CD "
	xSql = xSql & "	AND W_基本.店舗CD = W_経費.店舗CD "
	xSql = xSql & "	AND W_基本.年月日 = W_経費.年月日 "

	'--------------------------------------------------- 経費累計データ
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " ( "

	If Cint(apstrKeihiHyoujiKbn) = 1 Then
		'----------------------------------------------------------------------経費表示区分が「実績」
		xSql = xSql & "   SELECT "
		xSql = xSql & "          MAIN.企業CD AS 企業CD "
		xSql = xSql & "         ,MAIN.店舗CD AS 店舗CD "
		xSql = xSql & "         ,SUM(MAIN.実績金額) AS 予算金額累計 "
		xSql = xSql & "     FROM "
		xSql = xSql & "          ( "
		xSql = xSql & "            SELECT "
		xSql = xSql & "                   S_仕入伝票HF.企業CD AS 企業CD "
		xSql = xSql & "                  ,S_仕入伝票HF.店舗CD AS 店舗CD "
		xSql = xSql & "                  ,SUM(CASE WHEN (M_売上基本.分析金額 = 0 OR M_売上基本.分析金額 = 2) THEN "
		xSql = xSql & "                                  CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
		If apstrKingakuKbn = 0 Then '本部金額
			xSql = xSql & "                                        (S_仕入伝票HF.伝票合計金額 + S_仕入伝票HF.伝票外税消費税金額) "
		Else						'店舗金額
			xSql = xSql & "                                        (S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額) "
		End If
		xSql = xSql & "                       ELSE  "
		xSql = xSql & "                                  CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
		If apstrKingakuKbn = 0 Then '本部金額
			xSql = xSql & "                                        S_仕入伝票HF.伝票合計金額 "
		Else						'店舗金額
			xSql = xSql & "                                        S_仕入伝票HF.店舗伝票合計金額 "
		End If
		xSql = xSql & "                       END) AS 実績金額 "
		xSql = xSql & "            FROM W_S_仕入伝票HF_集約参照_合算データ AS S_仕入伝票HF WITH(NOLOCK) "

		xSql = xSql & "             LEFT JOIN M_売上基本 WITH(NOLOCK) ON "
		xSql = xSql & "                  S_仕入伝票HF.企業CD = M_売上基本.企業CD  "

		xSql = xSql & "           WHERE S_仕入伝票HF.作成日時　= '" & apstrSysDate & "'"
		xSql = xSql & "             AND S_仕入伝票HF.AspitID = '" & CStr(Session("AspitId")) & "'"
		xSql = xSql & "             AND S_仕入伝票HF.企業CD     =  " & xKigyoCd
		xSql = xSql & " 	        AND S_仕入伝票HF.精算仕入日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
		xSql = xSql & "           　AND S_仕入伝票HF.経費区分 = 1 "
		xSql = xSql & "           　AND S_仕入伝票HF.人件費区分 = 0 "
		xSql = xSql & "           　AND S_仕入伝票HF.予算区分 <> 1 "
		xSql = xSql & "        GROUP BY S_仕入伝票HF.企業CD "
		xSql = xSql & "                ,S_仕入伝票HF.店舗CD "

		xSql = xSql & "        UNION ALL "

		xSql = xSql & "            SELECT "
		xSql = xSql & "                   F_経費実績F.企業CD AS 企業CD "
		xSql = xSql & "                  ,F_経費実績F.店舗CD AS 店舗CD "
		xSql = xSql & "                  ,SUM(F_経費実績F.実績金額) AS 実績金額 "
		xSql = xSql & "              FROM F_経費実績F WITH(NOLOCK) "
		xSql = xSql & "             INNER JOIN ( "
		xSql = xSql & "                          SELECT * "
		xSql = xSql & "                            FROM M_科目 WITH(NOLOCK)"
		xSql = xSql & "                           WHERE M_科目.企業CD =  " & xKigyoCd 
		xSql = xSql & "                             AND 経費区分      = 1 "
		xSql = xSql & "                             AND 人件費区分    = 0 "
		xSql = xSql & "                             AND 予算区分     <> 1 "
		xSql = xSql & "                        ) AS M_科目 ON  "
		xSql = xSql & "                    F_経費実績F.企業CD = M_科目.企業CD  "
		xSql = xSql & "                AND F_経費実績F.科目CD = M_科目.科目CD  "
		xSql = xSql & "              WHERE F_経費実績F.企業CD =  " & xKigyoCd
		xSql = xSql & " 	           AND F_経費実績F.年月日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
		xSql = xSql & "           GROUP BY F_経費実績F.企業CD "
		xSql = xSql & "                   ,F_経費実績F.店舗CD "

		'----------------------------------------------------------------------社内間振替金額(含む)
        If apintFurikaeHyoji = 0 Then
            xSql = xSql & " UNION ALL ("
            xSql = xSql & "     SELECT 企業CD"
            xSql = xSql & "          , 店舗CD"
            xSql = xSql & "          , SUM(伝票合計金額) 実績金額"
            xSql = xSql & "       FROM WF_日次損益_振替 WITH(NOLOCK)"
            xSql = xSql & "      WHERE 作成日時 =  '" & apstrSysDate & "'"
            xSql = xSql & "        AND SESSIONID = '" & apstrSessionID & "' " 
            xSql = xSql & "        AND 企業CD = " & xKigyoCd
            xSql = xSql & "        AND 振替日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDate & "' "
            xSql = xSql & "        AND 科目 = 3" 
            xSql = xSql & "   GROUP BY WF_日次損益_振替.企業CD"
            xSql = xSql & "          , WF_日次損益_振替.店舗CD"
            xSql = xSql & "            )" 
        End If

		xSql = xSql & "          ) AS MAIN "
		xSql = xSql & " GROUP BY MAIN.企業CD "
		xSql = xSql & "         ,MAIN.店舗CD "
		
	Else
		'----------------------------------------------------------------------経費表示区分が「予算」
		xSql = xSql & "   SELECT "
		xSql = xSql & "          F_経費予算F.企業CD "
		xSql = xSql & "         ,F_経費予算F.店舗CD "
		If apstrTaisyoDate = apstrTaisyoDateTo Then
			'対象年月日＝【対象期間To】の場合
			xSql = xSql & "          ,CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
			xSql = xSql & "                ELSE SUM(F_経費予算F.予算金額) "
			xSql = xSql & "           END AS 予算金額累計 "
		Else
			'対象年月日≠【対象期間To】の場合
			xSql = xSql & "          ,CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
			xSql = xSql & "                ELSE ( "
			Select Case CLng(xRoundKbn)
			Case 0
				'四捨五入
				xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ", 0, 0) "
			Case 1
				'切り上げ
				xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ") "
			Case 2
				'切り捨て
				xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & apstrTaisyoDateCount & ", 0, 1) "
			End Select
			xSql = xSql & " * " & CLng(DateDiff("d", apstrTaisyoDateFrom, apstrTaisyoDate)) + 1
			xSql = xSql & "           ) END AS 予算金額累計 "
		End If		
		xSql = xSql & "     FROM F_経費予算F WITH(NOLOCK) "
		xSql = xSql & "    INNER JOIN ( "
		xSql = xSql & "                 SELECT * "
		xSql = xSql & "                   FROM M_科目 "
		xSql = xSql & "                  WHERE M_科目.企業CD =  " & xKigyoCd 
		xSql = xSql & "                    AND 経費区分      = 1 "
		xSql = xSql & "                    AND 人件費区分    = 0 "
		xSql = xSql & "               ) AS M_科目 ON  "
		xSql = xSql & "          F_経費予算F.企業CD = M_科目.企業CD  "
		xSql = xSql & "      AND F_経費予算F.科目CD = M_科目.科目CD  "
		xSql = xSql & "    WHERE F_経費予算F.企業CD =  " & xKigyoCd
		xSql = xSql & " 	 AND F_経費予算F.年月   = '" & apstrTaisyoMonth & "' "
		xSql = xSql & " GROUP BY F_経費予算F.企業CD "
		xSql = xSql & "         ,F_経費予算F.店舗CD "
	End If

	xSql = xSql & " ) AS W_経費累計 ON "

	xSql = xSql & "     W_基本.企業CD = W_経費累計.企業CD "
	xSql = xSql & "	AND W_基本.店舗CD = W_経費累計.店舗CD "

	'--------------------------------------------------- 経費日割データ
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " ( "

	If Cint(apstrKeihiHyoujiKbn) = 1 Then
		'----------------------------------------------------------------------経費表示区分が「実績」
		xSql = xSql & "   SELECT "
		xSql = xSql & "          MAIN.企業CD AS 企業CD "
		xSql = xSql & "         ,MAIN.店舗CD AS 店舗CD "

		If apstrTaisyoDate = apstrTaisyoDateTo Then
			'対象年月日＝【対象期間To】の場合
			xSql = xSql & "          ,CASE WHEN SUM(MAIN.実績金額) IS NULL THEN 0 "
			xSql = xSql & "                ELSE SUM(MAIN.実績金額) - ( "
			Select Case CLng(xRoundKbn)
			Case 0
				'四捨五入
				xSql = xSql & "            ROUND(SUM(MAIN.実績金額) / " & apstrTaisyoDateCount & ", 0, 0) "
			Case 1
				'切り上げ
				xSql = xSql & "            CEILING(SUM(MAIN.実績金額) / " & apstrTaisyoDateCount & ") "
			Case 2
				'切り捨て
				xSql = xSql & "            ROUND(SUM(MAIN.実績金額) / " & apstrTaisyoDateCount & ", 0, 1) "
			End Select
			xSql = xSql & "                  * " & apstrTaisyoDateCount - 1 & " ) END AS 経費日割 "
		Else
			'対象年月日≠【対象期間To】の場合
			xSql = xSql & "          ,CASE WHEN SUM(MAIN.実績金額) IS NULL THEN 0 "
			xSql = xSql & "                ELSE ( "
			Select Case CLng(xRoundKbn)
			Case 0
				'四捨五入
				xSql = xSql & "            ROUND(SUM(MAIN.実績金額) / " & apstrTaisyoDateCount & ", 0, 0) "
			Case 1
				'切り上げ
				xSql = xSql & "            CEILING(SUM(MAIN.実績金額) / " & apstrTaisyoDateCount & ") "
			Case 2
				'切り捨て
				xSql = xSql & "            ROUND(SUM(MAIN.実績金額) / " & apstrTaisyoDateCount & ", 0, 1) "
			End Select
			xSql = xSql & "              ) END AS 経費日割 "
		End If		

		xSql = xSql & "     FROM "
		xSql = xSql & "          ( "
		xSql = xSql & "            SELECT "
		xSql = xSql & "                   S_仕入伝票HF.企業CD AS 企業CD "
		xSql = xSql & "                  ,S_仕入伝票HF.店舗CD AS 店舗CD "
		xSql = xSql & "                  ,SUM(CASE WHEN (M_売上基本.分析金額 = 0 OR M_売上基本.分析金額 = 2) THEN "
		xSql = xSql & "                                  CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
		If apstrKingakuKbn = 0 Then '本部金額
			xSql = xSql & "                                        (S_仕入伝票HF.伝票合計金額 + S_仕入伝票HF.伝票外税消費税金額) "
		Else						'店舗金額
			xSql = xSql & "                                        (S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額) "
		End If
		xSql = xSql & "                       ELSE  "
		xSql = xSql & "                                  CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
		If apstrKingakuKbn = 0 Then '本部金額
			xSql = xSql & "                                        S_仕入伝票HF.伝票合計金額 "
		Else						'店舗金額
			xSql = xSql & "                                        S_仕入伝票HF.店舗伝票合計金額 "
		End If
		xSql = xSql & "                       END) AS 実績金額 "
		xSql = xSql & "            FROM W_S_仕入伝票HF_集約参照_合算データ AS S_仕入伝票HF "

		xSql = xSql & "             LEFT JOIN M_売上基本 WITH(NOLOCK) ON "
		xSql = xSql & "                  S_仕入伝票HF.企業CD = M_売上基本.企業CD  "

		xSql = xSql & "           WHERE S_仕入伝票HF.作成日時　= '" & apstrSysDate & "'"
		xSql = xSql & "             AND S_仕入伝票HF.AspitID = '" & CStr(Session("AspitId")) & "'"
		xSql = xSql & "             AND S_仕入伝票HF.企業CD     =  " & xKigyoCd
		xSql = xSql & " 	        AND S_仕入伝票HF.精算仕入日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDateTo & "' "
		xSql = xSql & "           　AND S_仕入伝票HF.経費区分 = 1 "
		xSql = xSql & "           　AND S_仕入伝票HF.人件費区分 = 0 "
		xSql = xSql & "           　AND S_仕入伝票HF.予算区分 = 1 "
		xSql = xSql & "        GROUP BY S_仕入伝票HF.企業CD "
		xSql = xSql & "                ,S_仕入伝票HF.店舗CD "

		xSql = xSql & "        UNION ALL "

		xSql = xSql & "            SELECT "
		xSql = xSql & "                   F_経費実績F.企業CD AS 企業CD "
		xSql = xSql & "                  ,F_経費実績F.店舗CD AS 店舗CD "
		xSql = xSql & "                  ,SUM(F_経費実績F.実績金額) AS 実績金額 "
		xSql = xSql & "              FROM F_経費実績F WITH(NOLOCK) "
		xSql = xSql & "             INNER JOIN ( "
		xSql = xSql & "                          SELECT * "
		xSql = xSql & "                            FROM M_科目 WITH(NOLOCK)"
		xSql = xSql & "                           WHERE M_科目.企業CD =  " & xKigyoCd 
		xSql = xSql & "                             AND 経費区分      = 1 "
		xSql = xSql & "                             AND 人件費区分    = 0 "
		xSql = xSql & "                             AND 予算区分      = 1 "
		xSql = xSql & "                        ) AS M_科目 ON  "
		xSql = xSql & "                    F_経費実績F.企業CD = M_科目.企業CD  "
		xSql = xSql & "                AND F_経費実績F.科目CD = M_科目.科目CD  "
		xSql = xSql & "              WHERE F_経費実績F.企業CD =  " & xKigyoCd
		xSql = xSql & " 	           AND F_経費実績F.年月日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDateTo & "' "
		xSql = xSql & "           GROUP BY F_経費実績F.企業CD "
		xSql = xSql & "                   ,F_経費実績F.店舗CD "

	'--------------------------------------------------- 社内間振替金額(経費)
       If apintFurikaeHyoji = 0 Then
            xSql = xSql & " UNION ALL ("
            xSql = xSql & "     SELECT 企業CD"
            xSql = xSql & "          , 店舗CD"
            xSql = xSql & "          , SUM(伝票合計金額) 実績金額"
            xSql = xSql & "       FROM WF_日次損益_振替 WITH(NOLOCK)"
            xSql = xSql & "      WHERE 作成日時 =  '" & apstrSysDate & "'"
            xSql = xSql & "        AND SESSIONID = '" & apstrSessionID & "' " 
            xSql = xSql & "        AND 企業CD = " & xKigyoCd
            xSql = xSql & "        AND 振替日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDateTo & "' "
            xSql = xSql & "        AND 科目 = 4" 
            xSql = xSql & "   GROUP BY WF_日次損益_振替.企業CD"
            xSql = xSql & "          , WF_日次損益_振替.店舗CD"
            xSql = xSql & "            )" 
        End If


		xSql = xSql & "          ) AS MAIN "
		xSql = xSql & " GROUP BY MAIN.企業CD "
		xSql = xSql & "         ,MAIN.店舗CD "
	Else
		'----------------------------------------------------------------------経費表示区分が「予算」
		xSql = xSql & "   SELECT "
		xSql = xSql & "          M_店舗.企業CD AS 企業CD "
		xSql = xSql & "         ,M_店舗.店舗CD AS 店舗CD "
		xSql = xSql & "         ,0 AS 経費日割 "
		xSql = xSql & "     FROM M_店舗 WITH(NOLOCK) "
		xSql = xSql & "    WHERE M_店舗.企業CD = " & xKigyoCd
	
	End If

	xSql = xSql & " ) AS W_経費日割 ON "

	xSql = xSql & "     W_基本.企業CD = W_経費日割.企業CD "
	xSql = xSql & "	AND W_基本.店舗CD = W_経費日割.店舗CD "

	'--------------------------------------------------- 経費日割累計データ
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " ( "

	If Cint(apstrKeihiHyoujiKbn) = 1 Then
		'----------------------------------------------------------------------経費表示区分が「実績」
		xSql = xSql & "   SELECT "
		xSql = xSql & "          MAIN.企業CD AS 企業CD "
		xSql = xSql & "         ,MAIN.店舗CD AS 店舗CD "
		If apstrTaisyoDate = apstrTaisyoDateTo Then
			'対象年月日＝【対象期間To】の場合
			xSql = xSql & "         ,SUM(MAIN.実績金額) AS 経費日割累計 "
		Else
			'対象年月日≠【対象期間To】の場合
			xSql = xSql & "         ,( "
			xSql = xSql & "          CASE WHEN SUM(MAIN.実績金額) IS NULL THEN 0 "
			xSql = xSql & "               ELSE ( "
			Select Case CLng(xRoundKbn)
			Case 0
				'四捨五入
				xSql = xSql & "          ROUND(SUM(MAIN.実績金額) / " & apstrTaisyoDateCount & ", 0, 0) "
			Case 1
				'切り上げ
				xSql = xSql & "          CEILING(SUM(MAIN.実績金額) / " & apstrTaisyoDateCount & ") "
			Case 2
				'切り捨て
				xSql = xSql & "          ROUND(SUM(MAIN.実績金額) / " & apstrTaisyoDateCount & ", 0, 1) "
			End Select
			xSql = xSql & "                  * " & xDataSumCount & ") END "
			xSql = xSql & "           )  AS 経費日割累計 "
		End If		
		xSql = xSql & "     FROM "
		xSql = xSql & "          ( "
		xSql = xSql & "            SELECT "
		xSql = xSql & "                   S_仕入伝票HF.企業CD AS 企業CD "
		xSql = xSql & "                  ,S_仕入伝票HF.店舗CD AS 店舗CD "
		xSql = xSql & "                  ,SUM(CASE WHEN (M_売上基本.分析金額 = 0 OR M_売上基本.分析金額 = 2) THEN "
		xSql = xSql & "                                  CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
		If apstrKingakuKbn = 0 Then '本部金額
			xSql = xSql & "                                        (S_仕入伝票HF.伝票合計金額 + S_仕入伝票HF.伝票外税消費税金額) "
		Else						'店舗金額
			xSql = xSql & "                                        (S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額) "
		End If
		xSql = xSql & "                       ELSE  "
		xSql = xSql & "                                  CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
		If apstrKingakuKbn = 0 Then '本部金額
			xSql = xSql & "                                        S_仕入伝票HF.伝票合計金額 "
		Else						'店舗金額
			xSql = xSql & "                                        S_仕入伝票HF.店舗伝票合計金額 "
		End If
		xSql = xSql & "                       END) AS 実績金額 "
		xSql = xSql & "            FROM W_S_仕入伝票HF_集約参照_合算データ AS S_仕入伝票HF "

		xSql = xSql & "             LEFT JOIN M_売上基本 ON "
		xSql = xSql & "                  S_仕入伝票HF.企業CD = M_売上基本.企業CD  "

		xSql = xSql & "           WHERE S_仕入伝票HF.作成日時　= '" & apstrSysDate & "'"
		xSql = xSql & "             AND S_仕入伝票HF.AspitID = '" & CStr(Session("AspitId")) & "'"
		xSql = xSql & "             AND S_仕入伝票HF.企業CD     =  " & xKigyoCd
		xSql = xSql & " 	        AND S_仕入伝票HF.精算仕入日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDateTo & "' "
		xSql = xSql & "           　AND S_仕入伝票HF.経費区分 = 1 "
		xSql = xSql & "           　AND S_仕入伝票HF.人件費区分 = 0 "
		xSql = xSql & "           　AND S_仕入伝票HF.予算区分 = 1 "
		xSql = xSql & "        GROUP BY S_仕入伝票HF.企業CD "
		xSql = xSql & "                ,S_仕入伝票HF.店舗CD "

		xSql = xSql & "        UNION ALL "

		xSql = xSql & "            SELECT "
		xSql = xSql & "                   F_経費実績F.企業CD AS 企業CD "
		xSql = xSql & "                  ,F_経費実績F.店舗CD AS 店舗CD "
		xSql = xSql & "                  ,SUM(F_経費実績F.実績金額) AS 実績金額 "
		xSql = xSql & "              FROM F_経費実績F WITH(NOLOCK) "
		xSql = xSql & "             INNER JOIN ( "
		xSql = xSql & "                          SELECT * "
		xSql = xSql & "                            FROM M_科目 "
		xSql = xSql & "                           WHERE M_科目.企業CD =  " & xKigyoCd 
		xSql = xSql & "                             AND 経費区分      = 1 "
		xSql = xSql & "                             AND 人件費区分    = 0 "
		xSql = xSql & "                             AND 予算区分      = 1 "
		xSql = xSql & "                        ) AS M_科目 ON  "
		xSql = xSql & "                    F_経費実績F.企業CD = M_科目.企業CD  "
		xSql = xSql & "                AND F_経費実績F.科目CD = M_科目.科目CD  "
		xSql = xSql & "              WHERE F_経費実績F.企業CD =  " & xKigyoCd
		xSql = xSql & " 	           AND F_経費実績F.年月日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDateTo & "' "
		xSql = xSql & "           GROUP BY F_経費実績F.企業CD "
		xSql = xSql & "                   ,F_経費実績F.店舗CD "

	'--------------------------------------------------- 振替実績データ
       If apintFurikaeHyoji = 0 Then
            xSql = xSql & " UNION ALL ("
            xSql = xSql & "     SELECT 企業CD"
            xSql = xSql & "          , 店舗CD"
            xSql = xSql & "          , SUM(伝票合計金額) 実績金額"
            xSql = xSql & "       FROM WF_日次損益_振替 WITH(NOLOCK)"
            xSql = xSql & "      WHERE 作成日時 =  '" & apstrSysDate & "'"
            xSql = xSql & "        AND SESSIONID = '" & apstrSessionID & "' " 
            xSql = xSql & "        AND 企業CD = " & xKigyoCd
            xSql = xSql & "        AND 振替日 BETWEEN '" & apstrTaisyoDateFrom & "' AND '" & apstrTaisyoDateTo & "' "
            xSql = xSql & "        AND 科目 = 4" 
            xSql = xSql & "   GROUP BY WF_日次損益_振替.企業CD"
            xSql = xSql & "          , WF_日次損益_振替.店舗CD"
            xSql = xSql & "            )" 
        End If

		xSql = xSql & "          ) AS MAIN "
		xSql = xSql & " GROUP BY MAIN.企業CD "
		xSql = xSql & "         ,MAIN.店舗CD "
	Else
		'----------------------------------------------------------------------経費表示区分が「予算」
		xSql = xSql & "   SELECT "
		xSql = xSql & "          M_店舗.企業CD AS 企業CD "
		xSql = xSql & "         ,M_店舗.店舗CD AS 店舗CD "
		xSql = xSql & "         ,'" & apstrTaisyoDate & "' AS 年月日 "
		xSql = xSql & "         ,0 AS 経費日割累計 "
		xSql = xSql & "     FROM M_店舗 WITH(NOLOCK) "
		xSql = xSql & "    WHERE M_店舗.企業CD = " & xKigyoCd
	
	End If

	xSql = xSql & " ) AS W_経費日割累計 ON "

	xSql = xSql & "       W_基本.企業CD = W_経費日割累計.企業CD "
	xSql = xSql & "	  AND W_基本.店舗CD = W_経費日割累計.店舗CD "

	xSql = xSql & " WHERE ( "
	xSql = xSql & "            純売上累計 > 0 "
	xSql = xSql & "         OR 伝票合計金額累計 > 0 "
	xSql = xSql & "         OR 人件費累計 > 0 "
	xSql = xSql & "         OR 予算金額累計 > 0 "
	xSql = xSql & "         OR 経費日割累計 > 0 "
	xSql = xSql & "       ) "

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afInsertWorkData(crw.asp)", apstrPGID, False)
    If xResultCode <> SQL_SUCCESS Then
		'エラー
		Call asErrorHTML(xResultCode)
		Exit Function
    End If

	'正常終了
	afInsertWorkData = True
	
End Function
%>

<%
Function afUpdateWorkDataDisplayName()
'************************************************************************
'*  関数名		: afUpdateWorkDataDisplayName() 
'*  版数		: 001
'*  機能概要	: ワークデータの表示企業/店舗名を更新
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*				: Rev 13.4.23 新規作成 by 江崎
'*              : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'************************************************************************
Dim xSql
Dim xCnt
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
Dim xResultCode
	
    afUpdateWorkDataDisplayName = False

	'帳票表示設定を取得
	If Not cfGetRptDispConf(apstrLogonKigyoCd, apstrLogonTenpoCd, Session("wk_ComType"), "SVF_日次損益表_店舗別", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",apstrPGID)
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVF_日次損益表_店舗別"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVF_日次損益表_店舗別"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
    xSql = xSql & "   AND ｻｰﾊﾞｰ名   = '" & apstrServerName & "'"
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afUpdateWorkDataDisplayName(crw.asp)", apstrPGID, False)
    If xResultCode <> SQL_SUCCESS Then
		'エラー
		Call asErrorHTML(xResultCode)
		Exit Function
    End If
	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function
%>

<%
Function afCreateSQL()
'************************************************************************
'*  関数名     : Function afCreateSQL()
'*  機能概要   : 明細取得SQLの作成
'*  引数       : 無し
'*  備考       :
'*  更新履歴   : Rev 13.4.23 新規作成 by 江崎
'*             : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'*             : Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************
Dim xCnt
Dim xResult			'結果
Dim xResultCode

	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------

	apstrSql = " SELECT * "
	apstrSql = apstrSql & ",'" & Format(apstrTaisyoDate,"yyyy年mm月dd日") & "(" & Format(apstrTaisyoDate,"aaa") & ")' AS 対象日 "

	If CInt(apintDispMode) = 2 Then

'       SVF表示文の分岐(交通費とカウント金額)
        If apstrKoutuuhi = 0 AND apstrCountMoney = 0 Then
            apstrSql = apstrSql & "		, ' 交通費：[人件費に含む]  カウント金額：[人件費に含む] ' AS 人件費表示情報 "
        ElseIf apstrKoutuuhi = 0 AND apstrCountMoney = 1 Then
            apstrSql = apstrSql & "		, ' 交通費：[人件費に含む]  カウント金額：[人件費に含まない] ' AS 人件費表示情報 "
        ElseIf apstrKoutuuhi = 1 AND apstrCountMoney = 0 Then
            apstrSql = apstrSql & "		, ' 交通費：[人件費に含まない]  カウント金額：[人件費に含む] ' AS 人件費表示情報 "
        Else 
            apstrSql = apstrSql & "		, ' 交通費：[人件費に含まない]  カウント金額：[人件費に含まない] ' AS 人件費表示情報 "
        End If

'       SVF表示文の分岐(社内間振替金額)
        If apintFurikaeHyoji = 0 Then 
            apstrSql = apstrSql & "		, ' 社内間振替金額：[仕入金額に含む] ' AS 振替表示情報 "
        ElseIf apintFurikaeHyoji = 1 Then 
            apstrSql = apstrSql & "		, ' 社内間振替金額：[仕入金額に含まない] ' AS 振替表示情報 "
        Else 
            apstrSql = apstrSql & "		, '' AS 振替表示情報 "
        End If

		If apstrPGID = "TFR033" Then
			apstrSql = apstrSql & ", RIGHT('00000000' + CONVERT(VARCHAR,企業CDL), 8) AS 改ページキー "
		Else
			apstrSql = apstrSql & ", RIGHT('00000000' + CONVERT(VARCHAR,企業CD), 8) AS 改ページキー "
		End If
	End If
		
	Select Case apstrPGID
	Case "TFR030", "TFR033"
		apstrSql = apstrSql & ", '0' as ERFLG "
	Case "TFR031", "TFR032"
		apstrSql = apstrSql & ", '1' as ERFLG "
	End Select
    apstrSql = apstrSql & ",'" & apstrHiritsu & "' AS 各比率計算対象"
	apstrSql = apstrSql & "  FROM SVF_日次損益表_店舗別 "
	apstrSql = apstrSql & " WHERE SESSIONID = '" & apstrSessionId & "' "
	apstrSql = apstrSql & "   AND 作成日時 = '" & apstrSysDate & "' "
    apstrSql = apstrSql & "   AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "' "
		
	If apblnKigyoSel = true Then
		apstrSql = apstrSql & "   AND 企業CD = " & apstrSelKigyo
	End If
		
	apstrSql = apstrSql & " ORDER BY 企業CD "
	apstrSql = apstrSql & "         ,業態地区CD "
	apstrSql = apstrSql & "         ,店舗CD "

	If apintDispMode = 1 Then
	'明細の場合ﾃﾞｰﾀを取得
        xResultCode = cfSelectArrayData_CPT(apstrSql, Nothing, xCnt, apstrMeisaiData, "afCreateSQL(crw.asp)", apstrPGID, False)
        If xResultCode <> SQL_SUCCESS Then
			Call asErrorHTML(xResultCode)
			Exit Function       
        End If
	Else
		'帳票データの存在チェック
		xResult = csIsReportDataExist(apstrSql, False)
		Select Case xResult
			Case SQL_NG
				'SQLエラー
				Call asErrorHTML(SQL_NG)
				Exit Function
			Case SQL_DATA_NONE
				'データ無し
				Call asErrorHTML(SQL_DATA_NONE)
				Exit Function
		End Select
	End If

	afCreateSQL = True

End Function

Function afInsertSelectTenpo()
'************************************************************************
'*  関数名　　: Function afInsertSelectTenpo()
'*  版数　　　: 001
'*  機能概要　: W_バッチ連携抽出条件_選択店舗に選択店舗データを追加
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 21.5.18 新規作成 by 倉元
'************************************************************************
	Dim xCnt
	
	afInsertSelectTenpo = False

'エラー時も次のステップへ進む
On Error Resume Next
	
    '事前削除
    agstrSQL =""
    agstrSQL = agstrSQL & "DELETE "
    agstrSQL = agstrSQL & "FROM W_バッチ連携抽出条件_選択店舗 "
	agstrSQL = agstrSQL & " WHERE 作成日時 = '" & apstrSysDate & "'"
	agstrSQL = agstrSQL & "   AND AspitID  = '" & CStr(Session("AspitId")) & "'"

    objConn.Execute agstrSQL, xCnt

    If err <> 0 Then
	    'エラー時、ログ出力
	    Call csOutputLogTxt(err.number, "afInsertSelectTenpo(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",SESSION("PROCID"))
	    Call asErrorHTML(SQL_NG)
	    Exit Function
    End If

    '登録実行
	agstrSQL =""
	agstrSQL = agstrSQL & "INSERT INTO W_バッチ連携抽出条件_選択店舗 "
	agstrSQL = agstrSQL & "     ( 作成日時"
	agstrSQL = agstrSQL & "     , AspitID"
	agstrSQL = agstrSQL & "     , 企業CD"
	agstrSQL = agstrSQL & "     , 店舗CD"
	agstrSQL = agstrSQL & "     ) "
	If CStr(SESSION("wk_ComType")) = CON_TENPO Then
		agstrSQL = agstrSQL & " VALUES ("
		agstrSQL = agstrSQL & "  '" & apstrSysDate & "'"
		agstrSQL = agstrSQL & ", '" & CStr(Session("AspitId")) & "'"
		agstrSQL = agstrSQL & ", " & SESSION("wk_ComCD")
		agstrSQL = agstrSQL & ", " & SESSION("wk_BrcCD")
		agstrSQL = agstrSQL & " )"
	Else
		agstrSQL = agstrSQL & "SELECT '" & apstrSysDate & "'"
		agstrSQL = agstrSQL & "     , '" & CStr(Session("AspitId")) & "'"
		agstrSQL = agstrSQL & "     , 企業CD"
		agstrSQL = agstrSQL & "     , 店舗CD"
		agstrSQL = agstrSQL & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcKbn, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrTaisyoDate, apstrSelKigyo, 0)
		agstrSQL = agstrSQL & "       ) TMP_店舗"
	End If

	objConn.Execute agstrSQL, xCnt

	If err <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogTxt(err.number, "afInsertSelectTenpo(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	If xCnt = 0 Then
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End If

	afInsertSelectTenpo = True
End Function

Function afExecutePreProcedure_ShiireShuuyaku()
'************************************************************************
'* 関数名     : Function afExecutePreProcedure_ShiireShuuyaku
'* 機能概要   : 事前プロシージャ実行（仕入伝票集約）
'* 引数       : 無し
'* 戻り値     : True:正常時、False:異常時
'* 備考       : 
'* 更新履歴   : Rev 21.5.18 新規作成 by 倉元
'************************************************************************
	Dim xCnt
	
	afExecutePreProcedure_ShiireShuuyaku = False
	
On Error Resume Next

	'プロシージャを実行
	agstrSQL = ""
	agstrSQL = agstrSQL & "EXEC [dbo].[PS_仕入伝票_集約参照_合算データ作成] "
	agstrSQL = agstrSQL & " @CreateDateTime='" & apstrSysDate & "'"
	agstrSQL = agstrSQL & ",@AspitId='" & CStr(Session("AspitId")) & "'"
	agstrSQL = agstrSQL & ",@JyokenDateKbn=1"
	agstrSQL = agstrSQL & ",@JyokenDate='" & apstrTaisyoDateFrom & apstrTaisyoDateTo & "'"
	agstrSQL = agstrSQL & ",@JyokenGetsudo=''"
	agstrSQL = agstrSQL & ",@TargetKbn=1"
	'クエリ実行
	objConn.execute agstrSQL, xCnt
	'DBエラー発生時処理
	If err<>0 Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afExecutePreProcedure_ShiireShuuyaku(crw.asp):" & err.Description & "【SQL】" & agstrSQL
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	
	afExecutePreProcedure_ShiireShuuyaku = True
	
End Function

%>

<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML()
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.4.23 新規作成 by 江崎
'************************************************************************
Dim xobjSvf		'帳票エンジン
Dim xSql
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	xobjSvf.pLayoutFileName = "tfr030.xml"
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'項目追加
	xobjSvf.AddItemAssign "帳票ﾏｲﾅｽ表示区分", apintTyohyoMinusKbn

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(false, apstrSysDate)
	End If
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
			var jOption
			jOption = ''
			jOption = jOption +  'width = 900'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tfr030/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
		//-->
		</script>

<%		
	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If

	afOpenReportHTML = True
	
	
End Function
%>

<%
Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.4.23 新規作成 by 江崎
'*          　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************	
Dim xSelectIdx
Dim xYobi
Dim xDispPDFTbl
Dim xDispPDFAll
Dim xDispPDF
Dim xDispPDFTenpo
Dim xIdx

Dim xblnBackBtn
Dim xblnNextBtn
Dim xblnBtnTable

	'個別JavaScript読み込み
	Call asCreateJavascriptForMeisai
	
	
	'曜日取得
	xYobi = afGetWeekDay(apstrTaisyoDate)

	'次へ/前へボタン表示制御
	'初期化
	xblnBackBtn = "hidden"
	xblnNextBtn = "hidden"
	xblnBtnTable = "display:none;"	

	If Cint(aparrDispKigyoCnt) > 1 Then
		For xIdx = 0 To Ubound(aparrDispKigyoNm, 2)
			If Right("00000000" & aparrDispKigyoNm(0,xIdx), 8) = apstrSelKigyo Then
				xSelectIdx = xIdx
			End If
		Next

		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		If 0 < xSelectIdx Then
			xblnBackBtn = "visible"
		End If 
	
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		If xSelectIdx < CInt(aparrDispKigyoCnt) - 1 Then
			xblnNextBtn = "visible"
		End If
	End If
	
	'いずれかのボタンが表示されている場合はボタン領域を表示
	if xblnBackBtn = "visible" or xblnNextBtn = "visible" then
		xblnBtnTable = "display:block;"
	end if

	
	'PDF出力ﾎﾞﾀﾝ表示制御
	xDispPDFTbl = "display:none;"
	xDispPDFAll = "display:none;"
	xDispPDF = "display:none;"
	xDispPDFTenpo = "display:none;"
	
	'対象企業が複数存在する場合、「全データ」ﾎﾞﾀﾝを表示
	If Cint(aparrDispKigyoCnt) > 1 Then
		xDispPDFAll = "display:block;"
		xDispPDF = "display:block;"
	Else
		xDispPDFTenpo = "display:block;"
	End If

	If xDispPDFAll = "display:block;" Or xDispPDF = "display:block;" Or xDispPDFTenpo = "display:block;" Then
		xDispPDFTbl = "display:block;"
	End If
	
	if xDispPDFAll = "display:block;" or xDispPDF = "display:block;" or xDispPDFTenpo = "display:block;" then
		xDispPDFTbl = "display:block;"
	end if

%>
<!-- ページ遷移用hidden -->
  <input type="hidden" name="hidSelPos" value="<%=xSelectIdx%>">
  
  
<div id="divMeisai_jouken" style="width:800px;">
<br>
<!-- 前へ / 次へ ボタン -->	
	<table style="<%=xblnBtnTable%>">
		<tr>
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button img_left" id="btnPrevData" alt="前のデータ"
				     onclick="asjBtnMovePage('0');" style="visibility:<%=xblnBackBtn%>" />
			</td>  
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button img_right" id="btnNextData" alt="次のデータ"
				     onclick="asjBtnMovePage('1');" style="visibility:<%=xblnNextBtn%>" />
			</td>
		</tr>
	</table>

<!-- 検索条件表示部 -->
	<div class="divKensakuFrame" >
	<table class="tbl_link">
	<colgroup>
	    <col width="150px">
	    <col width="350px">
	    <col width="150px">
	    <col width="350px">
	</colgroup>
		<tr>
			<td>対象年月日</td>
			<td>：&nbsp;&nbsp;<%=apstrTaisyo_Year & "年" & apstrTaisyo_Month & "月" & apstrTaisyo_Day & "日" & xYobi%></td>
			<%  'FCｼﾞｰ・ｻﾞｰ時、企業名を表示する
			If (CInt(apintFcKbn) = 1 Or CInt(apintFcKbn) = 2) Then %>
				<%  If CInt(apintFcKbn) = 1 Then %>
					<td>企業名(R)</td>
				<%  Else %>
					<td>企業名(E)</td>
				<%  End If %>
				    
				<td>
				<% If CInt(aparrKigyoCnt) = 1 Then %>
					<input type="hidden" name="hidselMeisaiKigyo" value="<%=aparrKigyoData(0,0)%>">
				<% Else %>
					<input type="hidden" name="hidselMeisaiKigyo">
				<% End If %>
				<select id="selKigyo_meisai" name="selKigyoMeisai" class="sel_MeisaiKigyo" onchange="asjSelMeisaiKigyoChange(this.value);">
				<%	For xIdx = 0 To (aparrDispKigyoCnt - 1)
				   	xVal = Right("00000000" & aparrDispKigyoNm(0,xIdx), 8)
						If Cstr(xVal) = Cstr(apstrSelKigyo) Then  %>
							<option value="<%=xVal%>" selected>
							  <%=aparrDispKigyoNm(1, xIdx)%></option>
				 <%     Else %>
					        <option value="<%=xVal%>">
					          <%=aparrDispKigyoNm(1, xIdx)%></option>
				  <%    End If %>
				<%   Next %>
				</select>
				
				</td>
			<%  Else 
					aparrDispKigyoCnt = 1
			%>		  
					<input type="hidden" name="hidselMeisaiKigyo" value="<%=apstrLogonKigyoCd%>">
			<%  End If %>		  
		</tr>
		<tr>
			<td>検索条件</td>
			<td>：&nbsp;&nbsp;<%=apstrKensakuJokenName%></td>
			<td>経費表示区分</td>
			<td>：&nbsp;&nbsp;<%=apstrKeihiHyoujiKbnName%></td>
		</tr>
		<tr>
			<td>人件費表示区分</td>
			<td>：&nbsp;&nbsp;<%=apstrJinkenhiHyoujiKbnName%></td>
			<td>金額表示区分</td>
			<td>：&nbsp;&nbsp;<%=apstrKingakuKbnName%></td>
		</tr>
		<tr>
			<td>交通費表示</td>
			<td>：&nbsp;&nbsp;<%=apstrKoutuuhiName%></td>
			<td>カウント金額</td>
			<td>：&nbsp;&nbsp;<%=apstrCountMoneyName%></td>
		</tr>
        <tr>
        <%if apintFurikaeHyoji = 0 or apintFurikaeHyoji = 1 then %>
            <td>社内間振替金額</td>
            <td>：&nbsp;&nbsp;<%=apstrFurikaeKbnName%></td>
        <% end if %>
        </tr>
	</table>
	</div>
	
	<!-- PDF出力ﾎﾞﾀﾝ表示 -->
	<br>
	<table style="<%=xDispPDFTbl%>">
		<tr>
			<!-- 全データ出力 -->
			<td style="<%=xDispPDFAll%>">
				<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="全データ出力"
				onclick="asjOutPDFAllOnClick();" />&nbsp;&nbsp;&nbsp;
			</td>
			<!-- 選択データ出力 -->
			<td style="<%=xDispPDF%>">
				<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnOutPDF" alt="選択データ出力"
				onclick="asjOutPDFOnClick();" />
			</td>
			<!-- データ出力 -->
			<td style="<%=xDispPDFTenpo%>">
				<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnOutPDFTenpo" alt="データ出力"
				onclick="asjOutPDFAllOnClick();" />
			</td>	      
		</tr>
	</table>



	<!-- 引継用隠し項目 -->
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSysDate%>">
	<input type="hidden" name="hidFcKbn"        value="<%=apintFcKbn%>">
	<input type="hidden" name="hidKigyoCount"   value="<%=aparrDispKigyoCnt%>">


<%
end sub
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名     : Sub asMakeMeisaiHTML() 
'*  機能概要   : 明細HTML作成
'*  引数       : 無し
'*  備考       :
'*  更新履歴   : Rev 13.4.23 新規作成 by 江崎
'*             : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'************************************************************************
Dim xIndex					'インデックス
Dim xBGColor				'明細色変更用
Dim xDispKingaku			'金額表示内容
Dim xDispColor				'金額表示色
Dim xCompGyotaiTiku			'比較業態地区CD
Dim xCompGyotaiTikuName     '比較業態地区名称
Dim xDispGyotaiTikuCd		'表示業態地区CD
Dim xDispGyotaiTikuName		'表示業態地区名称
Dim xDispGyotaiTikuFlg		'表示業態地区フラグ

'----率計算用
Dim xUriKingaku				'純売上(売上金額)
Dim xRitu					'○○率

'----営業利益計算用
Dim xEigyoRieki				'営業利益金額
Dim xEigyoRiekiRui			'営業利益累計金額


'----合計(業態・地区ごと)----
Dim xTenpoUriKinKei			'売上金額
Dim xTenpoUriRuiKei			'売上累計金額
Dim xTenpoSireKinKei		'仕入金額
Dim xTenpoSireRuiKei		'仕入累計金額
Dim xTenpoJinKinKei			'人件費金額
Dim xTenpoJinRuiKei			'人件費累計金額
Dim xTenpoKeihiKinKei		'経費金額
Dim xTenpoKeihiRuiKei		'経費累計金額

'----合計(総合計)----
Dim xSouUriKinKei			'売上金額
Dim xSouUriRuiKei			'売上累計金額
Dim xSouSireKinKei			'仕入金額
Dim xSouSireRuiKei			'仕入累計金額
Dim xSouJinKinKei			'人件費金額
Dim xSouJinRuiKei			'人件費累計金額
Dim xSouKeihiKinKei			'経費金額
Dim xSouKeihiRuiKei			'経費累計金額

Dim xBunsekiKingakuKbn
Dim xBunsekiKingakuDisp
Dim xKeihiHyojiDisp

%>
	<form name="frmMeisai">
<!-- 検索条件部作成 -->
	<% Call asMakeKensakuInfoHTML %>
	
<%
	'分析金額区分表示設定
	xBunsekiKingakuKbn = apstrMeisaiData(P_CON_COL_BUNSEKI_KBN, 0)
	Select Case xBunsekiKingakuKbn
	Case "0"
		xBunsekiKingakuDisp = "売上金額は「総売上(税込)」を表示しています"
	Case "1"
		xBunsekiKingakuDisp = "売上金額は「総売上(税抜)」を表示しています"
	Case "2"
		xBunsekiKingakuDisp = "売上金額は「純売上(税込)」を表示しています"
	Case "3"
		xBunsekiKingakuDisp = "売上金額は「純売上(税抜)」を表示しています"
	End Select

	'メッセージの編集
	If apstrKeihiHyoujiKbn = "1" Then
		xKeihiHyojiDisp = "経費金額…科目マスタで「予算区分：固定」の科目は日割りした値が出力されます"
	End If
%>
	
<!-- 明細部 -->
	<br>

	<div id="divMeisaiTable">
		<table width="1500px" class="tbl_radius tbl_shadow tbl_center">
			<tr>
				<td align="right"><font color="red"><b><%=xBunsekiKingakuDisp%></b></font></td>
			</tr>
			<tr>
				<td align="right"><font color="red"><b><%=apstrHiritsuName%></b></font></td>
			</tr>
		</table>
		
		<% If apstrKeihiHyoujiKbn = "1" Then %>
			<table width="1500px" class="tbl_radius tbl_shadow tbl_center">
				<tr>
					<td align="right"><font color="red"><b><%=xKeihiHyojiDisp%></b></font></td>
				</tr>
			</table>
		<% End If %>
	
		<table width="1500px" class="tbl_radius tbl_shadow tbl_center">
		<colgroup>
			<!-- 金額・累計・○○率 -->
			<col width="50px" />
			<col width="50px" />
			<col width="50px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="90px" />
			<col width="90px" />
			<col width="70px" />
		</colgroup>

		<!-- タイトル部 -->
		<tr>
			<td colspan="3">&nbsp;</td>
			<td class="cell_header cell_center" colspan="2">売上</td>
			<td class="cell_header cell_center" colspan="3">仕入</td>
			<td class="cell_header cell_center" colspan="3">人件費</td>
			<td class="cell_header cell_center" colspan="3">経費</td>
			<td class="cell_header cell_center" colspan="3">営業利益</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" colspan="3">店舗</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">累計</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">累計</td>
			<td class="cell_header cell_center">原価率</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">累計</td>
			<td class="cell_header cell_center">人件費率</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">累計</td>
			<td class="cell_header cell_center">経費率</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">累計</td>
			<td class="cell_header cell_center">利益率</td>
		</tr>

<%
		'比較業態地区クリア
		xCompGyotaiTiku = ""

		'総合計クリア
		xSouUriKinKei = 0
		xSouUriRuiKei = 0
		xSouSireKinKei = 0
		xSouSireRuiKei = 0
		xSouJinKinKei = 0
		xSouJinRuiKei = 0
		xSouKeihiKinKei = 0
		xSouKeihiRuiKei = 0

		For xIndex = 0 To Ubound(apstrMeisaiData, 2)
		
			'売上金額をクリア
			xUriKingaku = 0
		
			'業態地区が同じかチェック
			If StrComp(xCompGyotaiTiku,apstrMeisaiData(P_CON_COL_GYOTIKU_CD, xIndex)) <> 0 _
                Or StrComp(xCompGyotaiTikuName,apstrMeisaiData(P_CON_COL_GYOTIKU_NAME, xIndex)) <> 0 Then
				xDispGyotaiTikuCd = apstrMeisaiData(P_CON_COL_GYOTIKU_CD, xIndex)
				xDispGyotaiTikuName = apstrMeisaiData(P_CON_COL_GYOTIKU_NAME, xIndex)
				xCompGyotaiTiku = xDispGyotaiTikuCd
				xCompGyotaiTikuName = xDispGyotaiTikuName
				'合計を0クリア
				xTenpoUriKinKei = 0
				xTenpoUriRuiKei = 0
				xTenpoSireKinKei = 0
				xTenpoSireRuiKei = 0
				xTenpoJinKinKei = 0
				xTenpoJinRuiKei = 0
				xTenpoKeihiKinKei = 0
				xTenpoKeihiRuiKei = 0
				
				xDispGyotaiTikuFlg = true
			Else
				xDispGyotaiTikuFlg = false
			End If

			xBGColor = "cell_field"	'茶色
			If xIndex mod 2 = 0 Then
				'偶数行は背景色を変更
				xBGColor = "cell_field_odd" '白
			End If
			
%>

<%
			If (xDispGyotaiTikuFlg) Then
%>
				<!-- 業態名 -->
				<tr>
					<td class="cell_field cell_field_sum1 cell_right"><%=xDispGyotaiTikuCd%></td>
					<td class="cell_field cell_field_sum1 cell_left" colspan="16"><%=xDispGyotaiTikuName%></td>
				</tr>
<%
			End If
%>
			<tr>
				<!-- 店舗 -->
				<td class="<%=xBGColor%> cell_right"><%=apstrMeisaiData(P_CON_COL_TENPO_CD, xIndex)%></td>
				<td class="<%=xBGColor%> cell_left" colspan="2"><%=apstrMeisaiData(P_CON_COL_TENPO_NAME, xIndex)%></td>
				<!-- 金額 -->
				<%
				xUriKingaku = CCur(apstrMeisaiData(P_CON_COL_URI_KINGAKU, xIndex))
				xTenpoUriKinKei = CCur(xTenpoUriKinKei) + CCur(apstrMeisaiData(P_CON_COL_URI_KINGAKU, xIndex))
				xDispKingaku = cfNullToZero(FormatNumber(CCur(apstrMeisaiData(P_CON_COL_URI_KINGAKU, xIndex)),0,0,0,-1))
				Call asMakeKingakuDisp(xDispColor,xDispKingaku)
				%>
				<td class="<%=xBGColor%> cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
				<!-- 累計 -->
				<%
				xTenpoUriRuiKei = CCur(xTenpoUriRuiKei) + CCur(apstrMeisaiData(P_CON_COL_URI_RUIKEI, xIndex))
				xDispKingaku = cfNullToZero(FormatNumber(CCur(apstrMeisaiData(P_CON_COL_URI_RUIKEI, xIndex)),0,0,0,-1))
				Call asMakeKingakuDisp(xDispColor,xDispKingaku)
				%>
				<td class="<%=xBGColor%> cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
				<!-- 金額 -->
				<%
				xTenpoSireKinKei = CCur(xTenpoSireKinKei) + CCur(apstrMeisaiData(P_CON_COL_SIRE_KINGAKU, xIndex))
				xDispKingaku = cfNullToZero(FormatNumber(CCur(apstrMeisaiData(P_CON_COL_SIRE_KINGAKU, xIndex)),0,0,0,-1))
				Call asMakeKingakuDisp(xDispColor,xDispKingaku)
				%>
				<td class="<%=xBGColor%> cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
				<!-- 累計 -->
				<%
				xTenpoSireRuiKei = CCur(xTenpoSireRuiKei) + CCur(apstrMeisaiData(P_CON_COL_SIRE_RUIKEI, xIndex))
				xDispKingaku = cfNullToZero(FormatNumber(CCur(apstrMeisaiData(P_CON_COL_SIRE_RUIKEI, xIndex)),0,0,0,-1))
				Call asMakeKingakuDisp(xDispColor,xDispKingaku)
				%>
				<td class="<%=xBGColor%> cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
				<!-- 原価率 -->
				<%
				xRitu = "0.0"
				If CCur(cfIIf(apstrHiritsu = "0", xUriKingaku, CCur(apstrMeisaiData(P_CON_COL_URI_RUIKEI, xIndex)))) <> 0 Then
					'四捨五入
                    If apstrHiritsu = "0" Then
    					xRitu = cfRoundFormatNumber((CCur(apstrMeisaiData(P_CON_COL_SIRE_KINGAKU, xIndex)) / xUriKingaku * 100),1)
                    Else
                    	xRitu = cfRoundFormatNumber((CCur(apstrMeisaiData(P_CON_COL_SIRE_RUIKEI, xIndex)) / CCur(apstrMeisaiData(P_CON_COL_URI_RUIKEI, xIndex)) * 100),1)
                    End If
				End If
				%>
				<td class="<%=xBGColor%> cell_right"><%=xRitu%></td>
				<!-- 金額 -->
				<%
				xTenpoJinKinKei = CCur(xTenpoJinKinKei) + CCur(apstrMeisaiData(P_CON_COL_JIN_KINGAKU, xIndex))
				xDispKingaku = cfNullToZero(FormatNumber(CCur(apstrMeisaiData(P_CON_COL_JIN_KINGAKU, xIndex)),0,0,0,-1))
				Call asMakeKingakuDisp(xDispColor,xDispKingaku)
				%>
				<td class="<%=xBGColor%> cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
				<!-- 累計 -->
				<%
				xTenpoJinRuiKei = CCur(xTenpoJinRuiKei) + CCur(apstrMeisaiData(P_CON_COL_JIN_RUIKEI, xIndex))
				xDispKingaku = cfNullToZero(FormatNumber(CCur(apstrMeisaiData(P_CON_COL_JIN_RUIKEI, xIndex)),0,0,0,-1))
				Call asMakeKingakuDisp(xDispColor,xDispKingaku)
				%>
				<td class="<%=xBGColor%> cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
				<!-- 人件費率 -->
				<%
				xRitu = "0.0"
				If CCur(cfIIf(apstrHiritsu = "0", xUriKingaku, CCur(apstrMeisaiData(P_CON_COL_URI_RUIKEI, xIndex)))) <> 0 Then
					'四捨五入
                    If apstrHiritsu = "0" Then
                        xRitu = cfRoundFormatNumber((CCur(apstrMeisaiData(P_CON_COL_JIN_KINGAKU, xIndex)) / xUriKingaku * 100),1)
                    Else
                    	xRitu = cfRoundFormatNumber((CCur(apstrMeisaiData(P_CON_COL_JIN_RUIKEI, xIndex)) / CCur(apstrMeisaiData(P_CON_COL_URI_RUIKEI, xIndex)) * 100),1)
                    End If
				End If
				%>
				<td class="<%=xBGColor%> cell_right"><%=xRitu%></td>
				<!-- 金額 -->
				<%
				xTenpoKeihiKinKei = CCur(xTenpoKeihiKinKei) + CCur(apstrMeisaiData(P_CON_COL_KEI_KINGAKU, xIndex))
				xDispKingaku = cfNullToZero(FormatNumber(CCur(apstrMeisaiData(P_CON_COL_KEI_KINGAKU, xIndex)),0,0,0,-1))
				Call asMakeKingakuDisp(xDispColor,xDispKingaku)
				%>
				<td class="<%=xBGColor%> cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
				<!-- 累計 -->
				<%
				xTenpoKeihiRuiKei = CCur(xTenpoKeihiRuiKei) + CCur(apstrMeisaiData(P_CON_COL_KEI_RUIKEI, xIndex))
				xDispKingaku = cfNullToZero(FormatNumber(CCur(apstrMeisaiData(P_CON_COL_KEI_RUIKEI, xIndex)),0,0,0,-1))
				Call asMakeKingakuDisp(xDispColor,xDispKingaku)
				%>
				<td class="<%=xBGColor%> cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
				<!-- 経費率 -->
				<%
				xRitu = "0.0"
				If CCur(cfIIf(apstrHiritsu = "0", xUriKingaku, CCur(apstrMeisaiData(P_CON_COL_URI_RUIKEI, xIndex)))) <> 0 Then
					'四捨五入
                    If apstrHiritsu = "0" Then
    					xRitu =  cfRoundFormatNumber((CCur(apstrMeisaiData(P_CON_COL_KEI_KINGAKU, xIndex)) / xUriKingaku * 100),1)
                    Else
                    	xRitu = cfRoundFormatNumber((CCur(apstrMeisaiData(P_CON_COL_KEI_RUIKEI, xIndex)) / CCur(apstrMeisaiData(P_CON_COL_URI_RUIKEI, xIndex)) * 100),1)
                    End If
				End If
				%>
				<td class="<%=xBGColor%> cell_right"><%=xRitu%></td>
				<!-- 金額 -->
				<%
				xEigyoRieki = xUriKingaku - CCur(apstrMeisaiData(P_CON_COL_SIRE_KINGAKU, xIndex)) - CCur(apstrMeisaiData(P_CON_COL_JIN_KINGAKU, xIndex)) - CCur(apstrMeisaiData(P_CON_COL_KEI_KINGAKU, xIndex))
				xDispKingaku = cfNullToZero(FormatNumber(CCur(xEigyoRieki),0,0,0,-1))
				Call asMakeKingakuDisp(xDispColor,xDispKingaku)
				%>
				<td class="<%=xBGColor%> cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
				<!-- 累計 -->
				<%
				xEigyoRiekiRui = CCur(apstrMeisaiData(P_CON_COL_URI_RUIKEI, xIndex)) - CCur(apstrMeisaiData(P_CON_COL_SIRE_RUIKEI, xIndex)) - CCur(apstrMeisaiData(P_CON_COL_JIN_RUIKEI, xIndex)) - CCur(apstrMeisaiData(P_CON_COL_KEI_RUIKEI, xIndex))
				xDispKingaku = cfNullToZero(FormatNumber(CCur(xEigyoRiekiRui),0,0,0,-1))
				Call asMakeKingakuDisp(xDispColor,xDispKingaku)
				%>
				<td class="<%=xBGColor%> cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
				<!-- 利益率 -->
				<%
				xRitu = "0.0"
				If CCur(cfIIf(apstrHiritsu = "0", xUriKingaku, CCur(apstrMeisaiData(P_CON_COL_URI_RUIKEI, xIndex)))) <> 0 Then
					'四捨五入
                    If apstrHiritsu = "0" Then
    					xRitu =  cfRoundFormatNumber((CCur(xEigyoRieki) / xUriKingaku * 100),1)
                    Else
                    	xRitu = cfRoundFormatNumber((CCur(xEigyoRiekiRui) / CCur(apstrMeisaiData(P_CON_COL_URI_RUIKEI, xIndex)) * 100),1)
                    End If
				End If
				%>
				<td class="<%=xBGColor%> cell_right"><%=xRitu%></td>
			</tr>
<%
			xDispGyotaiTikuFlg = false
			If (xIndex = Ubound(apstrMeisaiData, 2)) Then
				xDispGyotaiTikuFlg = true
			Else
				If (StrComp(xCompGyotaiTiku,apstrMeisaiData(P_CON_COL_GYOTIKU_CD, xIndex + 1)) <> 0) Then
					xDispGyotaiTikuFlg = true
				End If
			End If

			If (xDispGyotaiTikuFlg) Then
%>
				<tr>
					<!-- 業態名 -->
					<td class="cell_field cell_field_sum1_rightnoline cell_left" colspan="2"><%=xDispGyotaiTikuName%></td>
					<td class="cell_field cell_field_sum1_leftnoline cell_right">合計</td>

					<!-- 金額 -->
					<%
					xSouUriKinKei = CCur(xSouUriKinKei) + CCur(xTenpoUriKinKei)
					xDispKingaku = cfNullToZero(FormatNumber(CCur(xTenpoUriKinKei),0,0,0,-1))
					Call asMakeKingakuDisp(xDispColor,xDispKingaku)
					%>
					<td class="cell_field cell_field_sum1 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
					<!-- 累計 -->
					<%
					xSouUriRuiKei = CCur(xSouUriRuiKei) + CCur(xTenpoUriRuiKei)
					xDispKingaku = cfNullToZero(FormatNumber(CCur(xTenpoUriRuiKei),0,0,0,-1))
					Call asMakeKingakuDisp(xDispColor,xDispKingaku)
					%>
					<td class="cell_field cell_field_sum1 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
					<!-- 金額 -->
					<%
					xSouSireKinKei = CCur(xSouSireKinKei) + CCur(xTenpoSireKinKei)
					xDispKingaku = cfNullToZero(FormatNumber(CCur(xTenpoSireKinKei),0,0,0,-1))
					Call asMakeKingakuDisp(xDispColor,xDispKingaku)
					%>
					<td class="cell_field cell_field_sum1 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
					<!-- 累計 -->
					<%
					xSouSireRuiKei = CCur(xSouSireRuiKei) + CCur(xTenpoSireRuiKei)
					xDispKingaku = cfNullToZero(FormatNumber(CCur(xTenpoSireRuiKei),0,0,0,-1))
					Call asMakeKingakuDisp(xDispColor,xDispKingaku)
					%>
					<td class="cell_field cell_field_sum1 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
					<!-- 原価率 -->
					<%
					xRitu = "0.0"
				    If CCur(cfIIf(apstrHiritsu = "0", xTenpoUriKinKei, xTenpoUriRuiKei)) <> 0 Then
					    '四捨五入
                        If apstrHiritsu = "0" Then
    					    xRitu = cfRoundFormatNumber((CCur(xTenpoSireKinKei) / xTenpoUriKinKei * 100),1)
                        Else
                    	    xRitu = cfRoundFormatNumber((CCur(xTenpoSireRuiKei) / xTenpoUriRuiKei * 100),1)
                        End If
				    End If
					%>
					<td class="cell_field cell_field_sum1 cell_right"><%=xRitu%></td>
					<!-- 金額 -->
					<%
					xSouJinKinKei = CCur(xSouJinKinKei) + CCur(xTenpoJinKinKei)
					xDispKingaku = cfNullToZero(FormatNumber(CCur(xTenpoJinKinKei),0,0,0,-1))
					Call asMakeKingakuDisp(xDispColor,xDispKingaku)
					%>
					<td class="cell_field cell_field_sum1 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
					<!-- 累計 -->
					<%
					xSouJinRuiKei = CCur(xSouJinRuiKei) + CCur(xTenpoJinRuiKei)
					xDispKingaku = cfNullToZero(FormatNumber(CCur(xTenpoJinRuiKei),0,0,0,-1))
					Call asMakeKingakuDisp(xDispColor,xDispKingaku)
					%>
					<td class="cell_field cell_field_sum1 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
					<!-- 人件費率 -->
					<%
					xRitu = "0.0"
				    If CCur(cfIIf(apstrHiritsu = "0", xTenpoUriKinKei, xTenpoUriRuiKei)) <> 0 Then
					    '四捨五入
                        If apstrHiritsu = "0" Then
    					    xRitu = cfRoundFormatNumber((CCur(xTenpoJinKinKei) / xTenpoUriKinKei * 100),1)
                        Else
                    	    xRitu = cfRoundFormatNumber((CCur(xTenpoJinRuiKei) / xTenpoUriRuiKei * 100),1)
                        End If
				    End If
					%>
					<td class="cell_field cell_field_sum1 cell_right"><%=xRitu%></td>
					<!-- 金額 -->
					<%
					xSouKeihiKinKei = CCur(xSouKeihiKinKei) + CCur(xTenpoKeihiKinKei)
					xDispKingaku = cfNullToZero(FormatNumber(CCur(xTenpoKeihiKinKei),0,0,0,-1))
					Call asMakeKingakuDisp(xDispColor,xDispKingaku)
					%>
					<td class="cell_field cell_field_sum1 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
					<!-- 累計 -->
					<%
					xSouKeihiRuiKei = CCur(xSouKeihiRuiKei) + CCur(xTenpoKeihiRuiKei)
					xDispKingaku = cfNullToZero(FormatNumber(CCur(xTenpoKeihiRuiKei),0,0,0,-1))
					Call asMakeKingakuDisp(xDispColor,xDispKingaku)
					%>
					<td class="cell_field cell_field_sum1 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
					<!-- 経費率 -->
					<%
					xRitu = "0.0"
				    If CCur(cfIIf(apstrHiritsu = "0", xTenpoUriKinKei, xTenpoUriRuiKei)) <> 0 Then
					    '四捨五入
                        If apstrHiritsu = "0" Then
    					    xRitu = cfRoundFormatNumber((CCur(xTenpoKeihiKinKei) / xTenpoUriKinKei * 100),1)
                        Else
                    	    xRitu = cfRoundFormatNumber((CCur(xTenpoKeihiRuiKei) / xTenpoUriRuiKei * 100),1)
                        End If
				    End If
					%>
					<td class="cell_field cell_field_sum1 cell_right"><%=xRitu%></td>
					<!-- 金額 -->
					<%
					xEigyoRieki = CCur(xTenpoUriKinKei) - CCur(xTenpoSireKinKei) - CCur(xTenpoJinKinKei) - CCur(xTenpoKeihiKinKei)
					xDispKingaku = cfNullToZero(FormatNumber(CCur(xEigyoRieki),0,0,0,-1))
					Call asMakeKingakuDisp(xDispColor,xDispKingaku)
					%>
					<td class="cell_field cell_field_sum1 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
					<!-- 累計 -->
					<%
					xEigyoRiekiRui = CCur(xTenpoUriRuiKei) - CCur(xTenpoSireRuiKei) - CCur(xTenpoJinRuiKei) - CCur(xTenpoKeihiRuiKei)
					xDispKingaku = cfNullToZero(FormatNumber(CCur(xEigyoRiekiRui),0,0,0,-1))
					Call asMakeKingakuDisp(xDispColor,xDispKingaku)
					%>
					<td class="cell_field cell_field_sum1 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
					<!-- 利益率 -->
					<%
					xRitu = "0.0"
				    If CCur(cfIIf(apstrHiritsu = "0", xTenpoUriKinKei, xTenpoUriRuiKei)) <> 0 Then
					    '四捨五入
                        If apstrHiritsu = "0" Then
    					    xRitu = cfRoundFormatNumber((CCur(xEigyoRieki) / xTenpoUriKinKei * 100),1)
                        Else
                    	    xRitu = cfRoundFormatNumber((CCur(xEigyoRiekiRui) / xTenpoUriRuiKei * 100),1)
                        End If
				    End If
					%>
					<td class="cell_field cell_field_sum1 cell_right"><%=xRitu%></td>
				</tr>
<%
			End If
%>
<%		
		Next

		'FCｼﾞｰ・ｻﾞｰでない場合、総合計を表示する
		If (CInt(apintFcKbn) <> 1 And CInt(apintFcKbn) <> 2) Then %>
		<tr>
			<!-- 総合計 -->
			<td class="cell_field cell_field_sum2 cell_center" colspan="3">総合計</td>
			<!-- 金額 -->
			<%
			xDispKingaku = cfNullToZero(FormatNumber(CCur(xSouUriKinKei),0,0,0,-1))
			Call asMakeKingakuDisp(xDispColor,xDispKingaku)
			%>
			<td class="cell_field cell_field_sum2 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
			<!-- 累計 -->
			<%
			xDispKingaku = cfNullToZero(FormatNumber(CCur(xSouUriRuiKei),0,0,0,-1))
			Call asMakeKingakuDisp(xDispColor,xDispKingaku)
			%>
			<td class="cell_field cell_field_sum2 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
			<!-- 金額 -->
			<%
			xDispKingaku = cfNullToZero(FormatNumber(CCur(xSouSireKinKei),0,0,0,-1))
			Call asMakeKingakuDisp(xDispColor,xDispKingaku)
			%>
			<td class="cell_field cell_field_sum2 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
			<!-- 累計 -->
			<%
			xDispKingaku = cfNullToZero(FormatNumber(CCur(xSouSireRuiKei),0,0,0,-1))
			Call asMakeKingakuDisp(xDispColor,xDispKingaku)
			%>
			<td class="cell_field cell_field_sum2 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
			<!-- 原価率 -->
			<%
			xRitu = "0.0"
			If CCur(cfIIf(apstrHiritsu = "0", xSouUriKinKei, xSouUriRuiKei)) <> 0 Then
				'四捨五入
                If apstrHiritsu = "0" Then
    				xRitu = cfRoundFormatNumber((CCur(xSouSireKinKei) / xSouUriKinKei * 100),1)
                Else
                    xRitu = cfRoundFormatNumber((CCur(xSouSireRuiKei) / xSouUriRuiKei * 100),1)
                End If
			End If
			%>
			<td class="cell_field cell_field_sum2 cell_right"><%=xRitu%></td>
			<!-- 金額 -->
			<%
			xDispKingaku = cfNullToZero(FormatNumber(CCur(xSouJinKinKei),0,0,0,-1))
			Call asMakeKingakuDisp(xDispColor,xDispKingaku)
			%>
			<td class="cell_field cell_field_sum2 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
			<!-- 累計 -->
			<%
			xDispKingaku = cfNullToZero(FormatNumber(CCur(xSouJinRuiKei),0,0,0,-1))
			Call asMakeKingakuDisp(xDispColor,xDispKingaku)
			%>
			<td class="cell_field cell_field_sum2 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
			<!-- 人件費率 -->
			<%
			xRitu = "0.0"
			If CCur(cfIIf(apstrHiritsu = "0", xSouUriKinKei, xSouUriRuiKei)) <> 0 Then
				'四捨五入
                If apstrHiritsu = "0" Then
    				xRitu = cfRoundFormatNumber((CCur(xSouJinKinKei) / xSouUriKinKei * 100),1)
                Else
                    xRitu = cfRoundFormatNumber((CCur(xSouJinRuiKei) / xSouUriRuiKei * 100),1)
                End If
			End If
			%>
			<td class="cell_field cell_field_sum2 cell_right"><%=xRitu%></td>
			<!-- 金額 -->
			<%
			xDispKingaku = cfNullToZero(FormatNumber(CCur(xSouKeihiKinKei),0,0,0,-1))
			Call asMakeKingakuDisp(xDispColor,xDispKingaku)
			%>
			<td class="cell_field cell_field_sum2 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
			<!-- 累計 -->
			<%
			xDispKingaku = cfNullToZero(FormatNumber(CCur(xSouKeihiRuiKei),0,0,0,-1))
			Call asMakeKingakuDisp(xDispColor,xDispKingaku)
			%>
			<td class="cell_field cell_field_sum2 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
			<!-- 経費率 -->
			<%
			xRitu = "0.0"
			If CCur(cfIIf(apstrHiritsu = "0", xSouUriKinKei, xSouUriRuiKei)) <> 0 Then
				'四捨五入
                If apstrHiritsu = "0" Then
    				xRitu = cfRoundFormatNumber((CCur(xSouKeihiKinKei) / xSouUriKinKei * 100),1)
                Else
                    xRitu = cfRoundFormatNumber((CCur(xSouKeihiRuiKei) / xSouUriRuiKei * 100),1)
                End If
			End If
			%>
			<td class="cell_field cell_field_sum2 cell_right"><%=xRitu%></td>
			<!-- 金額 -->
			<%
			xEigyoRieki = CCur(xSouUriKinKei) - CCur(xSouSireKinKei) - CCur(xSouJinKinKei) - CCur(xSouKeihiKinKei)
			xDispKingaku = cfNullToZero(FormatNumber(CCur(xEigyoRieki),0,0,0,-1))
			Call asMakeKingakuDisp(xDispColor,xDispKingaku)
			%>
			<td class="cell_field cell_field_sum2 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
			<!-- 累計 -->
			<%
			xEigyoRiekiRui = CCur(xSouUriRuiKei) - CCur(xSouSireRuiKei) - CCur(xSouJinRuiKei) - CCur(xSouKeihiRuiKei)
			xDispKingaku = cfNullToZero(FormatNumber(CCur(xEigyoRiekiRui),0,0,0,-1))
			Call asMakeKingakuDisp(xDispColor,xDispKingaku)
			%>
			<td class="cell_field cell_field_sum2 cell_right"><font color="<%=xDispColor%>"><%=xDispKingaku%></font></td>
			<!-- 利益率 -->
			<%
			xRitu = "0.0"
			If CCur(cfIIf(apstrHiritsu = "0", xSouUriKinKei, xSouUriRuiKei)) <> 0 Then
				'四捨五入
                If apstrHiritsu = "0" Then
    				xRitu = cfRoundFormatNumber((CCur(xEigyoRieki) / xSouUriKinKei * 100),1)
                Else
                    xRitu = cfRoundFormatNumber((CCur(xEigyoRiekiRui) / xSouUriRuiKei * 100),1)
                End If
			End If
			%>
			<td class="cell_field cell_field_sum2 cell_right"><%=xRitu%></td>
		</tr>
<%
		End If
%>

		</table>
		
		
	</div>
</form>

<%
end sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名     : Sub asErrorHTML() 
'*  機能概要   : DBエラー時のHTML文作成
'*  引数       : ｴﾗｰCD
'*  戻り値     : 無し
'*  備考       :
'*  更新履歴   : Rev 13.4.23 新規作成 by 江崎
'*             : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'************************************************************************
Dim xMsg  'エラーメッセージ

	select case pErr
	case SQL_DATA_NONE
	'「検索データはありませんでした」
		xMsg = MSG_INF007
	case SQL_DATA_DEL
		'「ユーザによりデータが削除されています<br>検索をやり直してください」
		xMsg = MSG_ERR002
	case 3
		'「損益基本マスタが登録されていません」
		xMsg = Replace(MSG_INF005,"{0}","損益基本")
	case 4
		xMsg = "決算日が設定されていません"
	case 5
		'「企業マスタが登録されていません」
		xMsg = Replace(MSG_INF005,"{0}","企業")
	case else
	    'エラー
		xMsg = cfIIf(cfSystemRetryPossible(pErr), MSG_ERR001, MSG_ERR057)
	end select

	if cint(pErr)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
	end if

	'HTML作成
%>
<body>
    <form name="frmMeisai">
<%
	'明細表示時、ワークからの取得データなしの場合は検索部を表示する
	if apHeaderDispFlg = true and pErr = SQL_DATA_NONE then
		Call asMakeKensakuInfoHTML()
	end if %>
	
	<br>
	<table align="center" height="50px" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>
  </form>

<%	

end sub
%>

<%
Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名     : Function afGetKigyoNm() 
'*  機能概要   : 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数       : 企業Cd
'*  戻り値     : True:成功、False:失敗
'*  備考       :
'*  更新履歴   : Rev 13.4.23 新規作成 by 江崎
'*             : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'************************************************************************
Dim xSql
Dim xCnt
Dim xIndex
Dim xResultCode

	'初期化
	afGetKigyoNm = False

	xSql = xSql & "SELECT "
	xSql = xSql & "       M_企業.企業CD "
	xSql = xSql & "      ,M_企業.企業略称 "
	xSql = xSql & "        FROM M_企業 "
	xSql = xSql & " INNER JOIN SVF_日次損益表_店舗別 "
	xSql = xSql & "         ON M_企業.企業CD = SVF_日次損益表_店舗別.企業CD "
	xSql = xSql & " WHERE "
	xSql = xSql & "       SVF_日次損益表_店舗別.SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "   AND SVF_日次損益表_店舗別.作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & "   AND SVF_日次損益表_店舗別.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xSql = xSql & " GROUP BY M_企業.企業CD "
	xSql = xSql & "         ,M_企業.企業略称 "

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, aparrDispKigyoCnt, aparrDispKigyoNm, "afGetKigyoNm(crw.asp)", apstrPGID, False)
    If xResultCode <> SQL_SUCCESS Then
		asErrorHTML(xResultCode)
		Exit Function
    End If

	If CStr(apstrSelKigyo) = "0" Then
		'初回起動時の場合、検索対象の企業CDを設定
		apstrSelKigyo = Right("00000000" & aparrDispKigyoNm(0,0), 8)
	End If

	afGetKigyoNm = True

End Function
%>


<%	
'************************************************************************
'*	関数名	  : afGetWeekDay
'*	機能概要  : 曜日取得
'*	引数	  : apstrDate : 日付
'*	戻り値	  : 曜日名
'*	備考	  :
'*	更新履歴  : Rev 13.4.23 新規作成 by 江崎
'************************************************************************
Function afGetWeekDay(xDate)
	
	Select Case WeekDay(xDate)
	Case 1
		afGetWeekDay = "(日)"
	Case 2
		afGetWeekDay = "(月)"
	Case 3
		afGetWeekDay = "(火)"
	Case 4
		afGetWeekDay = "(水)"
	Case 5
		afGetWeekDay = "(木)"
	case 6
		afGetWeekDay = "(金)"
	case 7
		afGetWeekDay = "(土)"
	End Select		

End Function
%>

<%
Function afGetSonekiKihonM(xKigyoCd)
'************************************************************************
'*  関数名     : Function afGetSonekiKihonM() 
'*  機能概要   : 損益基本マスタよりデータ取得
'*  引数       : 企業Cd
'*  戻り値     : True:成功、False:失敗
'*  備考       :
'*  更新履歴   : Rev 13.4.23 新規作成 by 江崎
'*             : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	'初期化
	afGetSonekiKihonM = False

	xSql = "SELECT " & _
		   "       帳票ﾏｲﾅｽ表示区分 " & _
		   "  FROM M_損益基本 " & _
		   " WHERE " & _
		   "       企業CD = " & xKigyoCd

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetSonekiKihonM(crw.asp)", apstrPGID, False)
    Select Case xResultCode
    Case SQL_SUCCESS
		apintTyohyoMinusKbn = xData(0,0)
    Case SQL_DATA_NONE
		'データが存在しない場合は「0」
		apintTyohyoMinusKbn = "0"
    Case Else
        'SQL_NG
		asErrorHTML(xResultCode)
		Exit Function
    End Select

	afGetSonekiKihonM = True

End Function
%>

<%
Function afGetDispKigyoInfo()
'************************************************************************
'*  関数名     : Function afGetDispKigyoInfo() 
'*  機能概要   : 表示対象企業情報配列の取得
'*  引数       : 無し
'*  戻り値     : True:成功、False:失敗
'*  備考       :
'*  更新履歴   : Rev 13.4.23 新規作成 by 江崎
'*             : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xResultCode

	afGetDispKigyoInfo = false

	xSql = " SELECT " & _
		   "        DISTINCT M_企業.企業CD " & _
		   "       ,M_企業.企業略称 " & _
		   "   FROM " & _
		   "        M_企業 WITH(NOLOCK) " & _
		   " INNER JOIN ( " & _
		   cfGetSelectedTenpoSubQuery(apintFcKbn, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrTaisyoDate, apstrSelKigyo, 0) & _
		   "            ) WK_選択店舗 " & _
		   " ON M_企業.企業CD = WK_選択店舗.企業CD"

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, aparrKigyoCnt, aparrKigyoData, "afGetDispKigyoInfo(crw.asp)", apstrPGID, False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		asErrorHTML(5)
		Exit Function
    Case Else
        'SQL_NG
		asErrorHTML(xResultCode)
		Exit Function
    End Select
		   
	afGetDispKigyoInfo = true

End Function
%>

<%
Function afGetRoundKbn(xKigyoCd, ByRef xRoundKbn)
'************************************************************************
'*  関数名     : Function afGetRoundKbn() 
'*  機能概要   : 損益基本マスタよりデータ取得(丸め区分)
'*  引数       : 企業Cd
'*  戻り値     : True:成功、False:失敗    xRoundKbn:丸め区分
'*  備考       :
'*  更新履歴   : Rev 13.4.23 新規作成 by 江崎
'*             : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xResultCode

	'初期化
	afGetRoundKbn = False

	xSql = "SELECT " & _
		   "       丸め区分 " & _
		   "  FROM M_損益基本 " & _
		   " WHERE " & _
		   "       企業CD = " & xKigyoCd

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetRoundKbn(crw.asp)", apstrPGID, False)
    Select Case xResultCode
    Case SQL_SUCCESS
		xRoundKbn = xData(0,0)
    Case SQL_DATA_NONE
		'データが存在しない場合は「0」
		xRoundKbn = "0"
    Case Else
        'SQL_NG
		asErrorHTML(xResultCode)
		Exit Function
    End Select

	afGetRoundKbn = True

End Function
%>

<%
Function afGetKigyoInfo(xKigyoCd)
'************************************************************************
'*  関数名     : Function afGetKigyoInfo() 
'*  機能概要   : M_企業情報を取得
'*  引数       : 企業Cd
'*  戻り値     : True:成功、False:失敗
'*  備考       :
'*  更新履歴   : Rev 13.4.23 新規作成 by 江崎
'*             : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xResultCode

	'初期化
	afGetKigyoInfo = False

	xSql = "SELECT " & _
		   "       締日 " & _
		   "      ,月度ﾌﾗｸﾞ " & _
		   "      ,年度ﾌﾗｸﾞ " & _
		   "      ,決算日 " & _
		   "      ,決算月 " & _
		   "  FROM M_企業 " & _
		   " WHERE " & _
		   "       企業CD = " & xKigyoCd

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetKigyoInfo(crw.asp)", apstrPGID, False)
    Select Case xResultCode
    Case SQL_SUCCESS
		If (xData(0,0)="0") Or isnull(xData(0,0)) Then
			asErrorHTML(4)
			Exit Function
		End If
    Case SQL_DATA_NONE
		asErrorHTML(4)
		Exit Function
    Case Else
        'SQL_NG
		asErrorHTML(xResultCode)
		Exit Function
    End Select

	'月度を取得
	Call csGetGetudo(apstrTaisyoDate,xData(3,0),xData(1,0),apstrTaisyoMonth)
	
	'対象期間を取得
	Call csGetGetudoDate(apstrTaisyoMonth,xData(3,0),xData(1,0),apstrTaisyoDateFrom,apstrTaisyoDateTo)
	
	'対象日数
	apstrTaisyoDateCount = CLng(DateDiff("d",apstrTaisyoDateFrom,apstrTaisyoDateTo)) + 1

	afGetKigyoInfo = True

End Function
%>


<%
Sub asMakeKingakuDisp(ByRef xColor, ByRef xDisp)
'************************************************************************
'*  関数名　　: Sub asMakeKingakuDisp
'*  機能概要　: 帳票マイナス表示区分により表示する内容を変更する
'*  引数　　　: 色
'*  　　　　　: 表示内容
'*  戻り値　　: 色
'*  　　　　　: 表示内容
'*  備考　　　:
'*  更新履歴　: Rev 13.4.23 新規作成 by 江崎
'************************************************************************

	If CCur(xDisp) >= 0 Then
		xColor = "black"
		Exit Sub
	End If

	If apintTyohyoMinusKbn = "1" Then
		xColor = "red"
		xDisp = Replace(xDisp,"-","▲")
	Else
		xColor = "black"
	End If

End Sub
%>


<%
Function afDeleteWKFrikaeData()
'************************************************************************
'*  関数名　　: Function afDeleteWKFrikaeData()
'*  版数　　　: 001
'*  機能概要　: WF_日次損益_振替のデータを削除
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************    
    Dim dSQL

    afDeleteWKFrikaeData = False

         
    dSQL = ""
    dSQL = dSQL &   "   DELETE FROM WF_日次損益_振替"
    dSQL = dSQL &   "         WHERE SESSIONID = '" & apstrSessionID & "' "
    dSQL = dSQL &   "           AND 作成日時 = '" & apstrSysDate & "' "    

    objConn.Execute dSQL

	If err <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogTxt(err.number, "afDeleteWKFrikaeData(crw.asp):" & err.Description & "【SQL】" & dSQL, "Error",SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If

	afDeleteWKFrikaeData = True

End Function    
    
%>


<%
Function afCreateWkTbl_Furikae(kamoku,xKigyoCD,xDateF,xDateT)
'************************************************************************
'*  関数名　　: Function afCreateWkTbl_Furikae(kamoku)
'*  版数　　　: 001
'*  機能概要　: WF_日次損益_振替の作成
'*  引数　　　: in 科目指定 (0:売上(※未使用)　1:仕入　2:人件費(※未使用)　3:経費　4:経費日割)
'*            : xKigyoCD (企業CD)
'*            : xDateF (選択対象年月日From)
'*            : xDateT (選択対象年月日To)
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************
	Dim xCnt
    Dim xSQL
    Dim xData()
    Dim xKamokuHenkanSetteiCnt

	afCreateWkTbl_Furikae = False

	xSQL =""
    xSQL = xSQL & "     SELECT COUNT(*)"
    xSQL = xSQL & " 	  FROM M_科目変換設定"
    xSQL = xSQL & " 	 WHERE 企業CD = " & xKigyoCD


	Select Case cfMkArraySearchData(xSQL,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afCreateWkTbl_Furikae(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			xKamokuHenkanSetteiCnt = 0
		Case SQL_SUCCESS
		'検索ﾃﾞｰﾀ有り
			xKamokuHenkanSetteiCnt = 1
	End Select

             
	xSQL =""
	xSQL = xSQL & "INSERT INTO WF_日次損益_振替 "
	xSQL = xSQL & "     ( "
	xSQL = xSQL & "       作成日時"
	xSQL = xSQL & "     , SESSIONID"
    xSQL = xSQL & " 	, 企業CD"
    xSQL = xSQL & " 	, 店舗CD"
    xSQL = xSQL & " 	, 振替日"
    xSQL = xSQL & " 	, 伝票合計金額"
    xSQL = xSQL & " 	, 科目"
    xSQL = xSQL & " 	)"

    xSQL = xSQL & "SELECT '" & apstrSysDate & "' AS 作成日時"
    xSQL = xSQL & " 	, '" & apstrSessionID & "' AS SESSIONID"
    xSQL = xSQL & " 	, UNION_振替.企業CD"
    xSQL = xSQL & " 	, UNION_振替.店舗CD"
    xSQL = xSQL & " 	, UNION_振替.振替日"
    xSQL = xSQL & " 	, SUM(UNION_振替.伝票合計金額) AS 伝票合計金額 "
    xSQL = xSQL & " 	, " & kamoku & " 科目"
    xSQL = xSQL & "  FROM ( "
    '振替元の振替実績抽出
    xSQL = xSQL & " SELECT 振替.企業CD"
    xSQL = xSQL & "   	  , 振替.振替元店舗CD 店舗CD"
    xSQL = xSQL & "  	  , 振替.振替日"
    xSQL = xSQL & " 	  , -1 * SUM(振替.振替金額) AS 伝票合計金額"
    xSQL = xSQL & "   FROM "
    xSQL = xSQL & "         ( "
    xSQL = xSQL & "         SELECT G_振替F.企業CD "
    xSQL = xSQL & "              , G_振替F.振替元店舗CD"
    xSQL = xSQL & "              , G_振替F.振替日"
    xSQL = xSQL & "              , G_振替F.振替金額 振替金額"
    xSQL = xSQL & "           FROM G_振替F WITH(NOLOCK) "
    xSQL = xSQL & "      LEFT JOIN S_振替伝票HF WITH(NOLOCK)"
    xSQL = xSQL & "             ON S_振替伝票HF.企業CD = G_振替F.企業CD"
    xSQL = xSQL & "            AND S_振替伝票HF.振替伝票番号 = G_振替F.振替伝票番号"
    xSQL = xSQL & "     INNER JOIN M_科目 WITH(NOLOCK)" 
    xSQL = xSQL & "             ON G_振替F.企業CD = M_科目.企業CD"
    xSQL = xSQL & "            AND "
    'S_振替伝票HF.振替元科目CDがNULLの場合はG_振替F.科目CD
    xSQL = xSQL & "      CASE WHEN S_振替伝票HF.振替元科目CD is null THEN G_振替F.科目CD"
    'S_振替伝票HF.振替元科目CD = 0の場合
    xSQL = xSQL & "           WHEN S_振替伝票HF.振替元科目CD = 0 THEN"

    If xKamokuHenkanSetteiCnt = 0 Then
        '「M_科目変換設定」にレコードが無い
        xSQL = xSQL & "      (SELECT M_大分類.科目CD"
        xSQL = xSQL & "         FROM M_企業食材 WITH(NOLOCK)"
        xSQL = xSQL & "   INNER JOIN M_大分類 WITH(NOLOCK)"
        xSQL = xSQL & "           ON M_企業食材.企業CD = M_大分類.企業CD"
        xSQL = xSQL & "          AND M_企業食材.大分類CD = M_大分類.大分類CD"
        xSQL = xSQL & "        WHERE M_企業食材.企業CD = G_振替F.企業CD"
        xSQL = xSQL & "          AND M_企業食材.企業食材CD = G_振替F.企業食材CD"
        xSQL = xSQL & "       )"
    Else
        '「M_科目変換設定」にレコードが有る
        xSQL = xSQL & "      (SELECT"
        xSQL = xSQL & "        ISNULL(TBL_科目変換設定_優先順1.変換後科目CD,"
        xSQL = xSQL & "        ISNULL(TBL_科目変換設定_優先順2.変換後科目CD,"
        xSQL = xSQL & "        ISNULL(TBL_科目変換設定_優先順3.変換後科目CD,"
        xSQL = xSQL & "        ISNULL(TBL_科目変換設定_優先順4.変換後科目CD,M_大分類.科目CD)))"
        xSQL = xSQL & "       )科目CD"
        xSQL = xSQL & "          FROM M_企業食材 WITH(NOLOCK)"
        xSQL = xSQL & "    INNER JOIN M_大分類 WITH(NOLOCK)"
        xSQL = xSQL & "            ON M_企業食材.企業CD = M_大分類.企業CD"
        xSQL = xSQL & "           AND M_企業食材.大分類CD = M_大分類.大分類CD"
        '優先順位1
        xSQL = xSQL & "     LEFT JOIN M_科目変換設定 TBL_科目変換設定_優先順1 WITH(NOLOCK)"
        xSQL = xSQL & "            ON TBL_科目変換設定_優先順1.企業CD = G_振替F.企業CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順1.店舗CD = G_振替F.振替元店舗CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順1.部門CD = G_振替F.振替元部門CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順1.大分類CD = M_企業食材.大分類CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順1.中分類CD = M_企業食材.中分類CD"
        '優先順位2
        xSQL = xSQL & "     LEFT JOIN M_科目変換設定 TBL_科目変換設定_優先順2 WITH(NOLOCK)"
        xSQL = xSQL & "            ON TBL_科目変換設定_優先順2.企業CD = G_振替F.企業CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順2.店舗CD = G_振替F.振替元店舗CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順2.部門CD = G_振替F.振替元部門CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順2.大分類CD = M_企業食材.大分類CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順2.中分類CD = 0"
        '優先順位3
        xSQL = xSQL & "     LEFT JOIN M_科目変換設定 TBL_科目変換設定_優先順3 WITH(NOLOCK)"
        xSQL = xSQL & "            ON TBL_科目変換設定_優先順3.企業CD = G_振替F.企業CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順3.店舗CD = 0"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順3.部門CD = G_振替F.振替元部門CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順3.大分類CD = M_企業食材.大分類CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順3.中分類CD = M_企業食材.中分類CD"
        '優先順位4
        xSQL = xSQL & "     LEFT JOIN M_科目変換設定 TBL_科目変換設定_優先順4 WITH(NOLOCK)"
        xSQL = xSQL & "            ON TBL_科目変換設定_優先順4.企業CD = G_振替F.企業CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順4.店舗CD = 0"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順4.部門CD = G_振替F.振替元部門CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順4.大分類CD = M_企業食材.大分類CD"
        xSQL = xSQL & "           AND TBL_科目変換設定_優先順4.中分類CD = 0"

        xSQL = xSQL & "         WHERE M_企業食材.企業CD = G_振替F.企業CD" 
        xSQL = xSQL & "           AND M_企業食材.企業食材CD = G_振替F.企業食材CD"
        xSQL = xSQL & "      )"
    End if
        xSQL = xSQL & "   ELSE S_振替伝票HF.振替元科目CD"
        xSQL = xSQL & "    END = M_科目.科目CD" 

    If kamoku = 1 Then
    '科目指定 = 1(仕入)の場合
         xSQL = xSQL & " AND 経費区分 <> 1 "
    ElseIf kamoku = 3 Then
    '科目指定 = 3(経費)の場合
         xSQL = xSQL & " AND 経費区分 = 1"
         xSQL = xSQL & " AND 人件費区分 = 0"
         xSQL = xSQL & " AND 予算区分 <> 1"
    ElseIf kamoku = 4 Then
    '科目指定 = 4(経費日割)の場合
         xSQL = xSQL & " AND 経費区分 = 1"
         agstrSQL = xSQL & " AND 人件費区分 = 0"
         xSQL = xSQL & " AND 予算区分 = 1"
    End If

    xSQL = xSQL & "      WHERE G_振替F.企業CD = " & xKigyoCD
    xSQL = xSQL & "        AND G_振替F.振替日 BETWEEN '" & xDateF & "' AND '" & xDateT & "' "
    xSQL = xSQL & "         )振替" 
    xSQL = xSQL & "   GROUP BY"
    xSQL = xSQL & "            振替.企業CD"
    xSQL = xSQL & "          , 振替.振替元店舗CD"
    xSQL = xSQL & "          , 振替.振替日"
    '振替先の振替実績抽出
    xSQL = xSQL & " UNION ALL"
	xSQL = xSQL & "      SELECT  G_振替F.企業CD"
	xSQL = xSQL & "            , G_振替F.振替先店舗CD 店舗CD"
	xSQL = xSQL & "            , G_振替F.振替日"
	xSQL = xSQL & "            , SUM(G_振替F.振替金額) AS 伝票合計金額"
    xSQL = xSQL & "        FROM G_振替F WITH(NOLOCK)"
    xSQL = xSQL & "  INNER JOIN M_科目  WITH(NOLOCK)"
    xSQL = xSQL & "          ON G_振替F.企業CD = M_科目.企業CD"
    xSQL = xSQL & "         AND G_振替F.科目CD = M_科目.科目CD"

    If kamoku = 1 Then
    '科目指定 = 1(仕入)の場合
         xSQL = xSQL & " AND 経費区分 <> 1 "
    ElseIf kamoku = 3 Then
    '科目指定 = 3(経費)の場合
         xSQL = xSQL & " AND 経費区分 = 1"
         xSQL = xSQL & " AND 人件費区分 = 0"
         xSQL = xSQL & " AND 予算区分 <> 1"
    ElseIf kamoku = 4 Then
    '科目指定 = 4(経費日割)の場合
         xSQL = xSQL & " AND 経費区分 = 1"
         xSQL = xSQL & " AND 人件費区分 = 0"
         xSQL = xSQL & " AND 予算区分 = 1"
    End If

    xSQL = xSQL & "      WHERE G_振替F.企業CD = " & xKigyoCD
    xSQL = xSQL & "        AND G_振替F.振替日 BETWEEN '" & xDateF & "' AND '" & xDateT & "' "
    xSQL = xSQL & "   GROUP BY"
    xSQL = xSQL & "            G_振替F.企業CD"
    xSQL = xSQL & "          , G_振替F.振替先店舗CD"
    xSQL = xSQL & "          , G_振替F.振替日"
    xSQL = xSQL & "        )UNION_振替"
    xSQL = xSQL & "    GROUP BY"
    xSQL = xSQL & "        UNION_振替.企業CD"
    xSQL = xSQL & "      , UNION_振替.店舗CD"              
    xSQL = xSQL & "      , UNION_振替.振替日"

	objConn.Execute xSQL, xCnt

	If err <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogTxt(err.number, "afDeleteWKFrikaeData(crw.asp):" & err.Description & "【SQL】" & dSQL, "Error",SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If

	afCreateWkTbl_Furikae = True

End Function
    
%>
