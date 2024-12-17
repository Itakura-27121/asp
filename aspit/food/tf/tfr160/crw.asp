<%@ Language=VBScript %>
<%Option Explicit%>
<%Response.Buffer = True%>
<%
Response.Charset = "Shift_JIS"

Dim fName
Dim bRunSuccess
Dim bHeaderAdded

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="taisyo_tenpo_vbs.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : ﾌﾟﾚﾋﾞｭｰ画面作成
'*  備考        : 
'*  更新履歴    : Rev 12.12.10 新規作成 by 井上
'*              : Rev 14.9.9  デバイス判別修正 by 吉村
'*              : Rev 24.12.02　V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>

<%
'■変数宣言
'SESSION変数
Dim aplngLogonKigyoCd	'ﾛｸﾞｲﾝ企業CD
Dim apstrTenpoCd		'ﾛｸﾞｲﾝ店舗CD
Dim apstrKigyoKbn		'利用者区分
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apintFcMode			'(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apstrLogonUserId	'ﾛｸﾞｵﾝﾕｰｻﾞID
Dim apstrCreateDate		'ﾜｰｸ作成日時
'検索引継項目
Dim apintYear			'対象月(年)
Dim apintMonth			'対象月(月)
Dim aplngSelKigyoCd		'選択企業CD
Dim apstrSelTenpoIdx	'選択店舗Index
Dim apintMeisai         '明細出力
Dim apintSyuturyoku     '出力内容
Dim apstrSelTenpoCd		'選択店舗CD(ｶﾝﾏ編集)
Dim apstrJigyosha		'事業者情報(0:選択無し、1:登録番号あり、2:登録番号なし、9:全て)

'判断ﾌﾗｸﾞ
Dim apblnFlgOutputSumKigyo		'企業総合計出力ﾌﾗｸﾞ
Dim apblnFlgOutputSum			'総合計出力ﾌﾗｸﾞ
Dim apblnFlgTenpoNoSelect		'店舗選択無しﾌﾗｸﾞ(True:店舗選択無し)
Dim apblnFlgOutputPage          'ページ遷移有無ﾌﾗｸﾞ(True:複数ページ)
Dim apblnFlgKoguchi             '小口現金基本ﾏｽﾀ有無ﾌﾗｸﾞ
Dim apblnFlgKoguchiKigyo        '小口現金基本ﾏｽﾀ有無ﾌﾗｸﾞ(企業ごと)
'小口現金基本ﾏｽﾀ設定値
Dim apintLoopShime
Dim	apintLoopGatsudoFlag

'出力対象期間
Dim apstrStartDay
Dim apstrEndDay
'ﾙｰﾌﾟ処理用変数
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
Dim apstrLoopKigyoCd			'ﾙｰﾌﾟ処理内企業CD
Dim apstrLoopTenpoCdCSV			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数
Dim aplngJskTenpoCnt
Dim apintIdx
Dim aparrJskTenpoTbl()
Dim apstrDownloadSql

'明細ﾃﾞｰﾀ用変数
Dim apstrMeisaiTenpoList()	'明細店舗ﾘｽﾄﾃﾞｰﾀ
Dim aplngMeisaiTenpoCnt		'明細店舗ﾘｽﾄ総数
Dim apstrMeisaiTenpoCd		'明細部で指定したCD(8桁企業CD + 5桁店舗CD)
Dim apstrMeisaiData()		'明細表示ﾃﾞｰﾀ
Dim apblnMeisaiFlg          '出力対象かの判定ﾌﾗｸﾞ

'操作監視履歴用
Dim apstrSrchWriteTime

Const P_CON_WA_KIGYO_NAME  = 0    '企業名称
Const P_CON_WA_HYOJIFLAG   = 1    '表示ﾌﾗｸﾞ
Const P_CON_WA_KONYUBI     = 2    '購入日
Const P_CON_WA_KAMOKUCD    = 3    '科目CD
Const P_CON_WA_KAMOKUMEI   = 4    '科目名
Const P_CON_WA_HINMOKU     = 5    '品目
Const P_CON_WA_NYUKINGAKU  = 6    '入金額
Const P_CON_WA_SYUKKINGAKU = 7    '出金額
Const P_CON_WA_ZANDAKA     = 8    '残高
Const P_CON_WA_KONYUSAKI   = 9    '購入先
Const P_CON_WA_SHIMEJYOTAI = 10   '締状態
Const P_CON_WA_TAISYOKIKAN = 11   '対象期間
Const P_CON_WA_KIGYOCD     = 12   '企業CD(ｻﾞｰ用)
Const P_CON_WA_JIGYOSHA    = 13   '事業者情報区分
Const P_CON_WA_TAXRATE     = 14   '消費税率区分

	'ﾒｲﾝ処理
	Call asMain()

	'DB接続解除
	Call cfCloseDatabase()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　　: Sub asMain()
'*  機能概要　　: 明細ﾒｲﾝ処理
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'*             : Rev 24.12.02　V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
Dim xTempFromDate		'一時保存用変数(対象日From)
Dim xTempEndDate		'一時保存用変数(対象日To)
Dim xSumCount
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'----------------------------------------------
	'　変数初期化
	'----------------------------------------------
	xTempFromDate = ""
	xTempEndDate  = ""
	
	'----------------------------------------------
	'　セッション値・前画面での入力値を取得
	'----------------------------------------------
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	apstrTenpoCd      = Trim(CStr(Session("wk_BrcCD")))		'店舗CD
	apstrKigyoKbn     = Trim(CStr(Session("wk_ComType")))	'利用者区分
    apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	apintPhase       = cint(cfNullToZero(Request("processing")))		'ﾌｪｰｽﾞ
	apintYear        = cint(cfNullToZero(Request("TaisyoYear")))
	apintMonth       = cint(cfNullToZero(Request("TaisyoMonth")))
	aplngSelKigyoCd  = clng(cfNullToZero(Request("selKigyo")))
	apstrSelTenpoIdx = Trim(CStr(cfNullToDefault(Request("selTenpo"),"")))
	apintMeisai      = cint(cfNullToZero(Request("rdoMeisai")))
	apintSyuturyoku  = cint(cfNullToZero(Request("rdoShuturyoku")))
	apstrJigyosha    = CStr(cfNullToZero(Request("rdoJigyosha")))

	'明細店舗ﾘｽﾄで選択した店舗CD(8桁企業CD + 5桁店舗CD)
	apstrMeisaiTenpoCd = Trim(CStr(cfNullToDefault(Request("selMeisaiTenpo"),"")))

	apstrCreateDate = Trim(CStr(cfNullToDefault(Request("CreateDate"),"")))   '作成日時ｾｯﾄ
	If Cstr(apstrCreateDate) = "" Then
		apstrCreateDate = cfSetDatetime()
	End If

	'店舗選択無しﾌﾗｸﾞの設定
	apblnFlgTenpoNoSelect = False
	If InStr("," & apstrSelTenpoIdx & "," , ",0,") > 0 Then
		apblnFlgTenpoNoSelect = True
	End If

	'総合計出力ﾌﾗｸﾞ
	apblnFlgOutputSum = False
	If Cstr(apintSyuturyoku) = "1" Or Cstr(apintSyuturyoku) = "2" Then
		'表示内容で「総合計」「店舗明細+総合計」を選択した場合
		apblnFlgOutputSum = True
	End If

	'ページ遷移有無ﾌﾗｸﾞ
	apblnFlgOutputPage = False
	If Cstr(apintSyuturyoku) = "2" Then
		'表示内容で「店舗明細+総合計」を選択した場合
		apblnFlgOutputPage = True
	End If

	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	Call cfConnectDatabase

	'操作監視履歴に開始を記録
	If Cstr(apintPhase) <> P_CON_PHASE_CHANGEPAGE and Cstr(apintPhase) <> P_CON_PHASE_DOWNLOAD Then
		If PG_KANSHI = "ON" Then	
			apstrSrchWriteTime = cfSetDatetime()
			Call cfSrchWriteLog(False, apstrSrchWriteTime)
		End If
	End If


	'----------------------------------------------
	'　明細からの遷移
	'----------------------------------------------
	Select Case Cstr(apintPhase)

		'*** ﾍﾟｰｼﾞ遷移時 ***
		Case P_CON_PHASE_CHANGEPAGE

			'ﾜｰｸﾃﾞｰﾀを取得
			If afGetMeisaiData() = False Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
	
			'明細HTML生成
			Call asCreateHtml_Meisai()
			Exit Sub

		'*** 出力ﾎﾞﾀﾝ押下時 ***
		Case P_CON_PHASE_PDFALL , P_CON_PHASE_PDFSELECT
			If afOpenReport() = False Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
			Exit Sub

    End Select

	'対象店舗抽出処理
	If Not afTaisyoTenpoMain() Then
		Call asMakeErrorHtml()
		Exit Sub
	End If
	
	'小口現金基本ﾏｽﾀ有無ﾌﾗｸﾞ初期化
	apblnFlgKoguchi = False

	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	'▽▽▽▽ 企業毎ループここから ▽▽▽▽
	For xIdx = 0 To (apintKigyoCdLoopCnt - 1)
		
		'処理対象企業CD、店舗CDのセット
		apstrLoopKigyoCd = aparrKigyoLoopDataTbl(xIdx)
		apstrLoopTenpoCdCSV = aparrTenpoCSVLoopDataTbl(xIdx)
		
		'処理対象店舗がある場合のみ以降の処理を行う
		If apstrLoopTenpoCdCSV <> "" Then

			apblnFlgKoguchiKigyo = False

			'小口現金基本マスタ設定取得
			If Not afGetKoguchiMData() Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
		
			'小口現金基本ﾏｽﾀにデータが存在する場合のみ処理を行なう
			If apblnFlgKoguchiKigyo = True Then
		
				'対象期間取得
				Call asGetHiduke()
		
				'対象店舗を取得
				If afGetTaisyoTenpo() = False Then
					Call asMakeErrorHtml()
					Exit Sub
				Else
					If Cstr(apintPhase) = P_CON_PHASE_DOWNLOAD Then
						Call asAppendDownloadSql()
					Else
						If afInsertWkData() = False Then
							Call asMakeErrorHtml()
							Exit Sub
						End If
					End If
				End If
			
			End If
			
		End If
	Next
	'△△△△ 企業毎ループここまで △△△△

	If apblnFlgKoguchi = False Then

		apintErrCd = 1
		Call asMakeErrorHtml()
		Exit Sub
	End If

	'----------------------------------------------
	'　総合計データ出力処理
	'----------------------------------------------
	'『検索』『ﾌﾟﾚﾋﾞｭｰ』押下時、総合計を作成
	'総合計出力ﾌﾗｸﾞがTrueの場合
	If apblnFlgOutputSum = True and Cstr(apintPhase) <> P_CON_PHASE_DOWNLOAD Then
		'総合計が出力可能か、判断する
		xSumCount = afJudgeGoukeiOutput()
		Select Case xSumCount
			Case SQL_NG,SQL_DATA_NONE
			'ｴﾗｰ
				Call asMakeErrorHtml()
				Exit Sub
			Case Else
				If xSumCount > 1 Then
				'総合計出力不可
					'出力内容が「総合計」の場合、ｴﾗｰﾒｯｾｰｼﾞ表示
					If Cstr(apintSyuturyoku) = "1" Then
						apintErrCd = 4
						Call asMakeErrorHtml()
						Exit Sub
					End If
				Else
				'総合計出力可能
					'総合計を作成
					If afInsertWkDataSummary() = False Then
						Call asMakeErrorHtml()
						Exit Sub
					End If
				End If
		End Select
	End If
	
	'----------------------------------------------
	'　画面表示 Or PDF出力処理
	'----------------------------------------------
	Select Case Cstr(apintPhase)
		Case P_CON_PHASE_SEARCH
		'検索条件HTML作成
			
			'明細店舗ﾘｽﾄを取得
			If afGetMeisaiTenpoList() = False Then
				Call asMakeErrorHtml()
				Exit Sub
			End If
			
			'条件HTML作成
		    Call asCreateHtml_Jouken()

		Case P_CON_PHASE_PREVIEW
		'ﾌﾟﾚﾋﾞｭｰ表示処理
			If afOpenReport() = False Then
				Call asMakeErrorHtml()
				Exit Sub
		    End If

		Case P_CON_PHASE_DOWNLOAD
			'ダウンロード処理
			If Not afDownLoadExecute() Then
				Call asMakeErrorHtml()
				Exit Sub
		    End If

    End Select
	
End Sub
%>

<%
Function afInsertWkData()
'************************************************************************
'*  関数名　　　: Function afInsertWkData()
'*  機能概要　　: WKデータ作成
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'*             : Rev 24.12.02　V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xSql
Dim xIdx
Dim xTempCnt
Dim xTempTbl()

Dim xShimeJyotai        '締状態
Dim xZan                '前月残
Dim xTaisyokikan

	afInsertWkData = False

On Error Resume Next

	'----------------------------------------------
	'　店舗毎ループでワーク登録処理実行
	'----------------------------------------------
	'▽▽▽▽ 店舗毎ループここから ▽▽▽▽
	For xIdx = 0 To (aplngJskTenpoCnt - 1)
	
		'----------------------------------------------
		'　前月残高の計算
		'----------------------------------------------
		xSql = ""
		xSql = xSql & "SELECT 当月残高 AS 前月残"
		xSql = xSql & "  FROM F_小口現金締F WITH(NOLOCK)"
		xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
		xSql = xSql & "   AND 店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
		xSql = xSql & "   AND 締年月日 = '" & Format(DateAdd("d", -1, apstrStartDay), "yyyy/mm/dd") & "'"
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
			Case SQL_NG
				apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_DATA_NONE
				'前月残が取得できなかった場合、最終締年月日と最終締日残高を取得する
				xSql = ""
				xSql = xSql & "SELECT ISNULL(SUM(残高), 0) "
				xSql = xSql & "  FROM ( "
				xSql = xSql & "SELECT ISNULL(当月残高,0) AS 残高"
				xSql = xSql & "  FROM F_小口現金締F WITH(NOLOCK)"
				xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
				xSql = xSql & "   AND 店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
				xSql = xSql & "   AND 締年月日 = ("
				xSql = xSql & "             SELECT ISNULL(MAX(締年月日),'0000/00/00')"
				xSql = xSql & "               FROM F_小口現金締F WITH(NOLOCK)"
				xSql = xSql & "              WHERE 企業CD = " & apstrLoopKigyoCd
				xSql = xSql & "                AND 店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
				xSql = xSql & "                AND 締年月日 < '" & Format(DateAdd("d", -1, apstrStartDay), "yyyy/mm/dd") & "'"
				xSql = xSql & "                  ) "
				'最終締年月日から前月までの入金計を取得
            	xSql = xSql & "UNION ALL "
				xSql = xSql & "SELECT SUM(ISNULL(金額,0)) AS 残高"
				xSql = xSql & "  FROM F_小口現金入金F WITH(NOLOCK)"
				xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
				xSql = xSql & "   AND 店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
				xSql = xSql & "   AND 年月日 > ("
				xSql = xSql & "             SELECT ISNULL(MAX(締年月日),'0000/00/00')"
				xSql = xSql & "               FROM F_小口現金締F WITH(NOLOCK)"
				xSql = xSql & "              WHERE 企業CD = " & apstrLoopKigyoCd
				xSql = xSql & "                AND 店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
				xSql = xSql & "                AND 締年月日 < '" & Format(DateAdd("d", -1, apstrStartDay), "yyyy/mm/dd") & "'"
				xSql = xSql & "                  )"
				xSql = xSql & "   AND 年月日 < '" & apstrStartDay & "' "
				'最終締年月日から前月までの出金計を取得
            	xSql = xSql & "UNION ALL "
				xSql = xSql & "SELECT -SUM(ISNULL(金額,0)) AS 残高"
				xSql = xSql & "  FROM F_小口現金出金F WITH(NOLOCK)"
				xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
				xSql = xSql & "   AND 店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
				xSql = xSql & "   AND 年月日 > ("
				xSql = xSql & "             SELECT ISNULL(MAX(締年月日),'0000/00/00')"
				xSql = xSql & "               FROM F_小口現金締F WITH(NOLOCK)"
				xSql = xSql & "              WHERE 企業CD = " & apstrLoopKigyoCd
				xSql = xSql & "                AND 店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
				xSql = xSql & "                AND 締年月日 < '" & Format(DateAdd("d", -1, apstrStartDay), "yyyy/mm/dd") & "'"
				xSql = xSql & "                  )"
				xSql = xSql & "   AND 年月日 < '" & apstrStartDay & "'"
				xSql = xSql & "   AND 科目CD <> 0"				
				xSql = xSql & "       ) AS WF_残高"
			
				Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
					Case SQL_NG
						apintErrCd = 99
						Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
						Exit Function
					Case SQL_DATA_NONE
						xZan = 0
					Case SQL_SUCCESS
						xZan = ccur(cfNullToZero(xTempTbl(0,0)))
				End Select
			Case SQL_SUCCESS
				xZan = CCur(cfNullToZero(xTempTbl(0,0)))
		End Select

		apblnMeisaiFlg = false

		'----------------------------------------------
		'　前月残が0の場合のみ、
		'  出力対象データが存在するかのチェック
		'----------------------------------------------
		If xZan = 0 Then
			xSql = ""
			xSql = xSql & "SELECT 店舗CD "
			xSql = xSql & "  FROM F_小口現金入金F WITH(NOLOCK)"
			xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
			xSql = xSql & "   AND 店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
			xSql = xSql & "   AND 年月日 >= '" & apstrStartDay & "'"
			xSql = xSql & "   AND 年月日 <= '" & apstrEndDay & "' "
			xSql = xSql & " UNION ALL "
			xSql = xSql & "SELECT 店舗CD "
			xSql = xSql & "  FROM F_小口現金出金F WITH(NOLOCK)"
			xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
			xSql = xSql & "   AND 店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
			xSql = xSql & "   AND 年月日 >= '" & apstrStartDay & "'"
			xSql = xSql & "   AND 年月日 <= '" & apstrEndDay & "' "
			xSql = xSql & "   AND 科目CD <> 0"

			Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
				Case SQL_NG
					apintErrCd = 99
					Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					Exit Function
				Case SQL_DATA_NONE
					apblnMeisaiFlg = True
			End Select
		End If

		'----------------------------------------------
		'　当月度の締状態を取得
		'----------------------------------------------
		xSql = ""
		xSql = xSql & "SELECT 当月残高 AS 前月残"
		xSql = xSql & "  FROM F_小口現金締F WITH(NOLOCK)"
		xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
		xSql = xSql & "   AND 店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
		xSql = xSql & "   AND 締年月日 = '" & Format(apstrEndDay, "yyyy/mm/dd") & "'"

		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
			Case SQL_NG
				apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_DATA_NONE
				xShimeJyotai = 0
			Case SQL_SUCCESS
				xShimeJyotai = 1
		End Select

		'----------------------------------------------
		'　ワークテーブルに登録
		'----------------------------------------------
		If xShimeJyotai = 0 Then
			xShimeJyotai = "未締"
		Else
			xShimeJyotai = "締済"
		End If

		xTaisyokikan = Left(apstrStartDay,4) & "年" & Mid(apstrStartDay,6,2) & "月" & Right(apstrStartDay,2) & "日～"
		xTaisyokikan = xTaisyokikan & Left(apstrEndDay,4) & "年" & Mid(apstrEndDay,6,2) & "月" & Right(apstrEndDay,2) & "日"
	
		xSql = ""	
		xSql = xSql & "INSERT INTO SVF_小口現金出納帳_新"
		xSql = xSql & "     ( SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 企業名称R"
		xSql = xSql & "     , 企業CDL"
		xSql = xSql & "     , 企業名称L"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 店舗名称"	
		xSql = xSql & "     , 表示ﾌﾗｸﾞ"	
		xSql = xSql & "     , 購入日"
		xSql = xSql & "     , 伝票番号"
		xSql = xSql & "     , 行番号"
		xSql = xSql & "     , 科目CD"	
		xSql = xSql & "     , 科目名"
		xSql = xSql & "     , 品目"
		xSql = xSql & "     , 入金額"
		xSql = xSql & "     , 出金額"
		xSql = xSql & "     , 残高"
		xSql = xSql & "     , 購入先"
		xSql = xSql & "     , 締状態"
		xSql = xSql & "     , 対象期間"
		xSql = xSql & "     , 事業者情報区分"
		xSql = xSql & "     , 消費税率区分"
		xSql = xSql & "     , 明細出力"
		xSql = xSql & "     ) "
		'******* 表示ﾌﾗｸﾞ:0 前月残高 *******
		xSql = xSql & "VALUES ("
		xSql = xSql & "       '" & SESSION.SessionID & "'"
		xSql = xSql & "     , '" & apstrCreateDate & "'"
		xSql = xSql & "     , " & apstrLoopKigyoCd
		xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(5,xIdx),""))) & "'"
		xSql = xSql & "     , " & clng(cfNullToZero(aparrJskTenpoTbl(3,xIdx)))
		xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(4,xIdx),""))) & "'"
		xSql = xSql & "     , " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
		xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(2,xIdx),""))) & "'"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , '<<前月残高>>'"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , " & xZan
		xSql = xSql & "     , ''"
		xSql = xSql & "     , '" & xShimeJyotai & "'"
		xSql = xSql & "     , '" & xTaisyokikan & "'"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , '" & Trim(CStr(apintMeisai)) & "'"
		xSql = xSql & ") "
	
		'SQL実行
		If apblnMeisaiFlg = false then  
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
				apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End If
		End If

		xSql = ""	
		xSql = xSql & "INSERT INTO SVF_小口現金出納帳_新"
		xSql = xSql & "     ( SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 企業名称R"
		xSql = xSql & "     , 企業CDL"
		xSql = xSql & "     , 企業名称L"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 店舗名称"	
		xSql = xSql & "     , 表示ﾌﾗｸﾞ"	
		xSql = xSql & "     , 購入日"	
		xSql = xSql & "     , 伝票番号"
		xSql = xSql & "     , 行番号"
		xSql = xSql & "     , 科目CD"	
		xSql = xSql & "     , 科目名"
		xSql = xSql & "     , 品目"
		xSql = xSql & "     , 入金額"
		xSql = xSql & "     , 出金額"
		xSql = xSql & "     , 残高"
		xSql = xSql & "     , 購入先"
		xSql = xSql & "     , 締状態"
		xSql = xSql & "     , 対象期間"
		xSql = xSql & "     , 事業者情報区分"
		xSql = xSql & "     , 消費税率区分"
		xSql = xSql & "     , 明細出力"
		xSql = xSql & "     ) "
		'******* 表示ﾌﾗｸﾞ:1 明細（入金） *******
		xSql = xSql & "SELECT "
		xSql = xSql & "       '" & SESSION.SessionID & "'"
		xSql = xSql & "     , '" & apstrCreateDate & "'"
		xSql = xSql & "     , " & apstrLoopKigyoCd
		xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(5,xIdx),""))) & "'"
		xSql = xSql & "     , " & clng(cfNullToZero(aparrJskTenpoTbl(3,xIdx)))
		xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(4,xIdx),""))) & "'"
		xSql = xSql & "     , " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
		xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(2,xIdx),""))) & "'"
		xSql = xSql & "     , 1"
		If apintMeisai = 0 Then
			xSql = xSql & "     , ''"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , '小口入金'"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , SUM(TBL_入金.金額)"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , SUM(TBL_入金.金額)"
		Else
			xSql = xSql & "     , TBL_入金.年月日"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , '小口入金'"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , TBL_入金.金額"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , TBL_入金.金額"
		End If
		xSql = xSql & "     , ''"
		xSql = xSql & "     , '" & xShimeJyotai & "'"
		xSql = xSql & "     , '" & xTaisyokikan & "'"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , '" & Trim(CStr(apintMeisai)) & "'"
		xSql = xSql & "  FROM F_小口現金入金F TBL_入金 WITH(NOLOCK)"
		xSql = xSql & " WHERE TBL_入金.企業CD = " & apstrLoopKigyoCd
		xSql = xSql & "   AND TBL_入金.店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
		xSql = xSql & "   AND TBL_入金.年月日 >= '" & apstrStartDay & "'"
		xSql = xSql & "   AND TBL_入金.年月日 <= '" & apstrEndDay & "' "
		If apintMeisai = 0 Then
			xSql = xSql & " GROUP BY TBL_入金.企業CD,TBL_入金.店舗CD "
		End If
		'******* 表示ﾌﾗｸﾞ:2 明細（出金）/仕入 *******
		'******* 表示ﾌﾗｸﾞ:4 明細（出金）/経費 *******
		If apintMeisai = 1 Then
			xSql = xSql & "UNION ALL "
			xSql = xSql & "SELECT "
			xSql = xSql & "       '" & SESSION.SessionID & "'"
			xSql = xSql & "     , '" & apstrCreateDate & "'"
			xSql = xSql & "     , " & apstrLoopKigyoCd
			xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(5,xIdx),""))) & "'"
			xSql = xSql & "     , " & clng(cfNullToZero(aparrJskTenpoTbl(3,xIdx)))
			xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(4,xIdx),""))) & "'"
			xSql = xSql & "     , " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
			xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(2,xIdx),""))) & "'"
			xSql = xSql & "     , CASE TBL_科目.経費区分"
			xSql = xSql & "            WHEN 0 THEN 2"
			xSql = xSql & "            WHEN 1 THEN 4"
			xSql = xSql & "        END"
			xSql = xSql & "     , TBL_出金.年月日"
			xSql = xSql & "     , TBL_出金.伝票番号"
			xSql = xSql & "     , TBL_出金.行番号"
			xSql = xSql & "     , TBL_科目.科目CD"
			xSql = xSql & "     , TBL_科目.科目名称"
			xSql = xSql & "     , TBL_出金.品目"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , TBL_出金.金額"
			xSql = xSql & "     , -TBL_出金.金額"
			xSql = xSql & "     , TBL_出金.購入先名"
			xSql = xSql & "     , '" & xShimeJyotai & "'"
			xSql = xSql & "     , '" & xTaisyokikan & "' "
			xSql = xSql & "     , TBL_出金.事業者情報区分 "
			xSql = xSql & "     , TBL_出金.消費税率区分 "
			xSql = xSql & "     , '" & Trim(CStr(apintMeisai)) & "'"
			xSql = xSql & "  FROM F_小口現金出金F TBL_出金 WITH(NOLOCK)"
			xSql = xSql & " INNER JOIN M_小口現金科目 TBL_科目 WITH(NOLOCK)"
			xSql = xSql & "    ON TBL_出金.企業CD = TBL_科目.企業CD"
			xSql = xSql & "   AND TBL_出金.科目CD = TBL_科目.科目CD"
			xSql = xSql & " WHERE TBL_出金.企業CD = " & apstrLoopKigyoCd
			xSql = xSql & "   AND TBL_出金.店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
			xSql = xSql & "   AND TBL_出金.年月日 >= '" & apstrStartDay & "'"
			xSql = xSql & "   AND TBL_出金.年月日 <= '" & apstrEndDay & "' "
			'事業者情報
			Select Case apstrJigyosha
				Case "0"
					xSql = xSql & "   AND TBL_出金.事業者情報区分 = 0 "
				Case "1"
					xSql = xSql & "   AND TBL_出金.事業者情報区分 = 1 "
				Case "2"
					xSql = xSql & "   AND TBL_出金.事業者情報区分 = 2 "
			End Select
		Else
			xSql = xSql & "UNION ALL "
			xSql = xSql & "SELECT "
			xSql = xSql & "       '" & SESSION.SessionID & "'"
			xSql = xSql & "     , '" & apstrCreateDate & "'"
			xSql = xSql & "     , " & apstrLoopKigyoCd
			xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(5,xIdx),""))) & "'"
			xSql = xSql & "     , " & clng(cfNullToZero(aparrJskTenpoTbl(3,xIdx)))
			xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(4,xIdx),""))) & "'"
			xSql = xSql & "     , " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
			xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(2,xIdx),""))) & "'"
			xSql = xSql & "     , CASE TBL_科目.経費区分"
			xSql = xSql & "            WHEN 0 THEN 2"
			xSql = xSql & "            WHEN 1 THEN 4"
			xSql = xSql & "        END"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , TBL_科目.科目CD"
			xSql = xSql & "     , TBL_科目.科目名称"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , SUM(TBL_出金.金額)"
			xSql = xSql & "     , -SUM(TBL_出金.金額)"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , '" & xShimeJyotai & "'"
			xSql = xSql & "     , '" & xTaisyokikan & "'"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , '" & Trim(CStr(apintMeisai)) & "'"
			xSql = xSql & "  FROM F_小口現金出金F TBL_出金 WITH(NOLOCK)"
			xSql = xSql & " INNER JOIN M_小口現金科目 TBL_科目 WITH(NOLOCK)"
			xSql = xSql & "    ON TBL_出金.企業CD = TBL_科目.企業CD"
			xSql = xSql & "   AND TBL_出金.科目CD = TBL_科目.科目CD"
			xSql = xSql & " WHERE TBL_出金.企業CD = " & apstrLoopKigyoCd
			xSql = xSql & "   AND TBL_出金.店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
			xSql = xSql & "   AND TBL_出金.年月日 >= '" & apstrStartDay & "'"
			xSql = xSql & "   AND TBL_出金.年月日 <= '" & apstrEndDay & "'"
			xSql = xSql & " GROUP BY TBL_出金.企業CD"
			xSql = xSql & "         ,TBL_出金.店舗CD"
			xSql = xSql & "         ,TBL_科目.科目CD"
			xSql = xSql & "         ,TBL_科目.科目名称"
			xSql = xSql & "         ,TBL_科目.経費区分 "
			'******* 表示ﾌﾗｸﾞ:3 明細（出金）/仕入計 *******
			'******* 表示ﾌﾗｸﾞ:5 明細（出金）/経費計 *******
			xSql = xSql & "UNION ALL "
			xSql = xSql & "SELECT "
			xSql = xSql & "       '" & SESSION.SessionID & "'"
			xSql = xSql & "     , '" & apstrCreateDate & "'"
			xSql = xSql & "     , " & apstrLoopKigyoCd
			xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(5,xIdx),""))) & "'"
			xSql = xSql & "     , " & clng(cfNullToZero(aparrJskTenpoTbl(3,xIdx)))
			xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(4,xIdx),""))) & "'"
			xSql = xSql & "     , " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
			xSql = xSql & "     , '" & Trim(CStr(cfNullToDefault(aparrJskTenpoTbl(2,xIdx),""))) & "'"
			xSql = xSql & "     , CASE TBL_科目_SUM.経費区分"
			xSql = xSql & "            WHEN 0 THEN 3"
			xSql = xSql & "            WHEN 1 THEN 5"
			xSql = xSql & "        END"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , CASE TBL_科目_SUM.経費区分"
			xSql = xSql & "            WHEN 0 THEN '仕入科目計'"
			xSql = xSql & "            WHEN 1 THEN '経費科目計'"
			xSql = xSql & "        END"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , SUM(TBL_出金_SUM.金額)"
			xSql = xSql & "     , -SUM(TBL_出金_SUM.金額)"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , '" & xShimeJyotai & "'"
			xSql = xSql & "     , '" & xTaisyokikan & "'"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , '" & Trim(CStr(apintMeisai)) & "'"
			xSql = xSql & "  FROM F_小口現金出金F TBL_出金_SUM WITH(NOLOCK)"
			xSql = xSql & " INNER JOIN M_小口現金科目 TBL_科目_SUM WITH(NOLOCK)"
			xSql = xSql & "    ON TBL_出金_SUM.企業CD = TBL_科目_SUM.企業CD"
			xSql = xSql & "   AND TBL_出金_SUM.科目CD = TBL_科目_SUM.科目CD"
			xSql = xSql & " WHERE TBL_出金_SUM.企業CD = " & apstrLoopKigyoCd
			xSql = xSql & "   AND TBL_出金_SUM.店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
			xSql = xSql & "   AND TBL_出金_SUM.年月日 >= '" & apstrStartDay & "'"
			xSql = xSql & "   AND TBL_出金_SUM.年月日 <= '" & apstrEndDay & "'"
			xSql = xSql & " GROUP BY TBL_出金_SUM.企業CD"
			xSql = xSql & "         ,TBL_出金_SUM.店舗CD"
			xSql = xSql & "         ,TBL_科目_SUM.経費区分"
		End If

		If apblnMeisaiFlg = false then  
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
				apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End If
		End If
		
	Next
	'△△△△ 店舗毎ループここまで △△△△
	
	'正常終了
	afInsertWkData = True
	
End Function
%>

<%
Function afJudgeGoukeiOutput()
'************************************************************************
'*  関数名　　　: Function afJudgeGoukeiOutput()
'*  機能概要　　: 総合計を出力するかの判断処理
'*  引数　　　　: 無し
'*  戻り値　　　: 検索結果(成功の場合のみ対象データ件数)
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
Dim xResult

	'対象期間が一通りでない場合、総合計出力しない
	xSql = ""
	xSql = xSql & " SELECT COUNT(DISTINCT 対象期間)"
	xSql = xSql & "   FROM SVF_小口現金出納帳_新 WITH(NOLOCK)"
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	xResult = cfMkArraySearchData(xSql,xCnt,xTemp,False)
	Select Case xResult
		Case SQL_NG,SQL_DATA_NONE
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afJudgeGoukeiOutput(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
		Case SQL_SUCCESS
			xResult = xTemp(0,0)
	End Select
	
	afJudgeGoukeiOutput = xResult

End Function
%>

<%
Function afGetMeisaiTenpoList()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiTenpoList()
'*  機能概要　　: 明細店舗ﾘｽﾄ用ﾃﾞｰﾀ取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
Dim xSql
Dim xIdx
Dim xExistFlg

	afGetMeisaiTenpoList = False

	xSql = ""
	xSql = xSql & " SELECT RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 5) AS 店舗CD"
	xSql = xSql & "        ,CASE WHEN 店舗CD = 99999 THEN '★総合計★' ELSE 店舗名称 END AS 店舗名称"
	xSql = xSql & "        ,CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD"
	xSql = xSql & "   FROM SVF_小口現金出納帳_新 WITH(NOLOCK)"
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apintSyuturyoku) = "1" Then
		'出力内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	ElseIf apblnFlgOutputSum = True Then
		'出力内容で「店舗明細+総合計」を選択した場合
		'　総合計ﾃﾞｰﾀをはずす
		xSql = xSql & "    AND 店舗CD <> 99999"
	End If
	xSql = xSql & "  GROUP BY 企業CD,店舗CD,店舗名称"
	'帳票と同じ順番で表示
	xSql = xSql & "  ORDER BY SORT企業CD,店舗CD"
	Select Case cfMkArraySearchData(xSql,aplngMeisaiTenpoCnt,apstrMeisaiTenpoList,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetMeisaiTenpoList(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = 3
			Exit Function
		Case SQL_SUCCESS
	End Select

	If Cstr(apintSyuturyoku) = "1" Then
		'表示内容で「総合計」を選択した場合
	ElseIf apblnFlgOutputSum = True Then
		'表示内容で「店舗明細+総合計」を選択した場合
		'　総合計ﾃﾞｰﾀを追加する(ﾘｽﾄ表示用)　※総合計ﾃﾞｰﾀが存在しなくても明細ﾘｽﾄには表示
		Redim Preserve apstrMeisaiTenpoList(2,Ubound(apstrMeisaiTenpoList,2)+1)
		apstrMeisaiTenpoList(0,Ubound(apstrMeisaiTenpoList,2)) = "99999999" & "99999"	'企業CD + 店舗CD
		apstrMeisaiTenpoList(1,Ubound(apstrMeisaiTenpoList,2)) = "★総合計★"
		apstrMeisaiTenpoList(2,Ubound(apstrMeisaiTenpoList,2)) = "99999999"
	End If

	If Cstr(apstrMeisaiTenpoCd) <> "" Then
	'画面遷移時、渡って来た企業CD・店舗CDがﾘｽﾄに存在するかﾁｪｯｸ
		xExistFlg = False
		For xIdx = 0 To Ubound(apstrMeisaiTenpoList,2)
			If Cstr(apstrMeisaiTenpoList(0,xIdx)) = Cstr(apstrMeisaiTenpoCd) Then
				xExistFlg = True
				Exit For
			End If
		Next
		If xExistFlg = False Then
			'渡って来た企業CD・店舗CDがﾘｽﾄに存在しない場合、
			'先頭の企業CDをｾｯﾄする
			apstrMeisaiTenpoCd = Cstr(apstrMeisaiTenpoList(0,0))
		End If
	End If

	afGetMeisaiTenpoList = True

End Function
%>

<%
Function afGetMeisaiData()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiData()
'*  機能概要　　: 明細表示用ﾃﾞｰﾀ取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'*             : Rev 24.12.02　V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xSql
Dim xCnt

	afGetMeisaiData = False

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "  CASE WHEN (店舗CD = 99999 AND " & aplngSelKigyoCd & " = 0) THEN '' ELSE ISNULL(M_企業.企業略称,'') END AS 企業名称"
	xSql = xSql & " ,表示ﾌﾗｸﾞ"
	xSql = xSql & " ,購入日"
	xSql = xSql & " ,科目CD"	
	xSql = xSql & " ,科目名"
	xSql = xSql & " ,品目"
	xSql = xSql & " ,入金額"
	xSql = xSql & " ,出金額"
	xSql = xSql & " ,残高"
	xSql = xSql & " ,購入先"
	xSql = xSql & " ,締状態"
	xSql = xSql & " ,対象期間"
	xSql = xSql & " ,M_企業.企業CD"
	xSql = xSql & " ,事業者情報区分 "
	xSql = xSql & " ,消費税率区分 "
	xSql = xSql & "  FROM SVF_小口現金出納帳_新 WITH(NOLOCK)"
	xSql = xSql & "  LEFT JOIN M_企業 WITH(NOLOCK)"
	If aplngSelKigyoCd <> 0 Then
		xSql = xSql & "     ON M_企業.企業CD = " & aplngSelKigyoCd
	Else
		xSql = xSql & "     ON SVF_小口現金出納帳_新.企業CD = M_企業.企業CD"
	End If
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apintSyuturyoku) <> "1" Then
		'表示内容で「明細」「明細+総合計」を選択した場合
		xSql = xSql & "    AND SVF_小口現金出納帳_新.企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
	Else
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	End If
	If apintMeisai = 0 Then
		xSql = xSql & "  ORDER BY 表示ﾌﾗｸﾞ"
		xSql = xSql & "          ,科目CD"	
		xSql = xSql & "          ,品目"
	Else
		xSql = xSql & "  ORDER BY 購入日"
		xSql = xSql & "          ,科目CD"	
		xSql = xSql & "          ,品目"
	End If
	
	Select Case cfMkArraySearchData(xSql,xCnt,apstrMeisaiData,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetMeisaiData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = 3
			If Clng(Right(apstrMeisaiTenpoCd,5)) = 99999 Then
			'「総合計」でﾃﾞｰﾀ無しの場合、ﾒｯｾｰｼﾞ表示
				apintErrCd = 4
			End If
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetMeisaiData = True

End Function
%>

<%
Sub asCreateHtml_Jouken()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Jouken()
'*  機能概要    : 検索条件HTML作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.12.10 新規作成 by 井上
'*              : Rev 14.9.9   デバイス判別修正 by 吉村
'*              : Rev 24.12.02　V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xHyojiMeisai
Dim xKigyoTitle
Dim xJigyosha

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrSrchWriteTime)
	End If

	'ﾀｲﾄﾙ設定(明細出力)
	xHyojiMeisai = ""
	Select Case apintMeisai
		Case 0
			xHyojiMeisai = "無"
		Case 1
			xHyojiMeisai = "有"
	End Select

	'ﾀｲﾄﾙ設定(企業)
	xKigyoTitle = ""
	Select Case Cstr(Session("PROCID"))
		Case P_CON_SEE , P_CON_SOR
		'ｼﾞｰ・ｻﾞｰ
			If Cstr(Session("PROCID")) = P_CON_SEE Then
				xKigyoTitle = "企業名(R)"
			Else
				xKigyoTitle = "企業名(E)"
			End If
	End Select

    '事業者情報
	xJigyosha = "全て"
    Select Case apstrJigyosha
        Case "0"
		    xJigyosha = "選択無し"
        Case "1"
		    xJigyosha = "登録番号あり"
        Case "2"
		    xJigyosha = "登録番号なし"
    End Select

%>
<!-- 前へ / 次へ ボタン -->
<br>
<table>
	<tr>
		<td width="100px">
			<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" id="btnPrevData" alt="前のデータ" />
		</td>
		<td width="100px">
			<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" id="btnNextData" alt="次のデータ" />
		</td>
	</tr>
</table>

<!-- 検索条件 -->
<div class="divMeisaiFrame" style="width:800px;">
<table>
	<tr>
		<td width="65px">対象月</td>
		<td>：&nbsp;&nbsp;</td>
		<td id="taishoutsuki" nowrap></td>
		<td style="padding-left:30px;" width="60px">明細出力</td>
		<td>：&nbsp;&nbsp;<%=xHyojiMeisai%></td>
		<td id="shimejyotaititle" style="padding-left:30px;" width="48px"></td>
		<td id="shimejyotaikoron" width="12px"></td>
		<td id="shimejyotai"></td>
	</tr>
<%	If Cstr(xKigyoTitle) <> "" Then%>
    <tr>
        <td><%= xKigyoTitle %></td>
        <td>：&nbsp;&nbsp;</td>
        <td id="kigyoumei"></td>
        <td style="padding-left:30px;" width="60px" nowrap>事業者情報</td>
        <td>：&nbsp;&nbsp;<%= xJigyosha %></td>
    </tr>
<%	End If%>

<%	If Cstr(Session("wk_ComType")) <> CON_TENPO Then%>
	<tr>
		<td>店舗名</td>
		<td>：&nbsp;&nbsp;</td>
		<td>
			<select id="selTenpo_meisai" class="sel_MeisaiTenpo">
				<%Call csMakeList(apstrMeisaiTenpoList, 0, 1, Null, False, aplngMeisaiTenpoCnt)%>
			</select>
		</td>
<%	    If CStr(xKigyoTitle) = "" Then%>
        <td style="padding-left:30px;" width="60px" nowrap>事業者情報</td>
        <td>：&nbsp;&nbsp;<%= xJigyosha %></td>
<%	    End If%>
	</tr>
<%	Else%>
		<tr>
        	<td width="65px" nowrap>事業者情報</td>    
			<td>：&nbsp;&nbsp;</td>
        	<td><%= xJigyosha %></td>
		</tr>
		<input type="hidden" id="selTenpo_meisai" value="<%= cfZeroFmt(Clng(aplngLogonKigyoCd),8) & cfZeroFmt(Clng(apstrTenpoCd),5) %>">
<%	End If%>
</table>
</div>

<!-- PDF出力ﾎﾞﾀﾝ表示 -->
<br>
<table style="margin-bottom:5px;">
	<tr>
<% If Cstr(apintSyuturyoku) = "2" Then
   '表示内容で「店舗明細+総合計」を選択した場合 %>
		<td>
			<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnPDFAll" alt="全店舗PDF出力"/>
		</td>
		<td>
			<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="選択店舗PDF出力"/>
		</td>
<% ElseIf aplngMeisaiTenpoCnt > 1 Then
   '出力店舗が複数の場合 %>
		<td>
			<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnPDFAll" alt="全店舗PDF出力"/>
		</td>
		<td>
			<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="選択店舗PDF出力"/>
		</td>
<%	Else%>
		<td>
			<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="PDF出力"/>
		</td>
<%	End If%>
	</tr>
</table>

<script type="text/javascript">
    //=================================================
    // 画面ロード時
    //=================================================
    $(function () {

	//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

		if ('<%= apstrMeisaiTenpoCd %>'!=''){
			//画面遷移時
			$("#selTenpo_meisai").val('<%= apstrMeisaiTenpoCd %>');
		}

		//明細ロード		
		asjGetMeisai();
		asjControlButtondisplay();
		if ($("#selTenpo_meisai").is(':visible')){
			//本部ﾛｸﾞｲﾝ時
			var sel = document.getElementById("selTenpo_meisai");
			if (sel.length==1){
				//店舗SelectBoxに一つのみの場合
				$("#btnPrevData").hide();
				$("#btnNextData").hide();
			}
		}else{
			//店舗ﾛｸﾞｲﾝ時
			$("#btnPrevData").hide();
			$("#btnNextData").hide();
		}

	//読込処理↑↑↑↑↑↑↑↑↑↑↑↑
	
	
	//各ﾎﾞﾀﾝ押下時処理↓↓↓↓↓↓↓↓
	
        //店舗名変更時
        $("#selTenpo_meisai").change(function () {
			asjGetMeisai();
			asjControlButtondisplay();
			//選択した店舗データを取得
			if ($("#selTenpo_meisai").is(':visible')){
				//本部ﾛｸﾞｲﾝ時
				var sel = document.getElementById("selTenpo_meisai");
				if (sel.length==1){
					//店舗SelectBoxに一つのみの場合
					$("#btnPrevData").hide();
					$("#btnNextData").hide();
				}
			}else{
				//店舗ﾛｸﾞｲﾝ時
				$("#btnPrevData").hide();
				$("#btnNextData").hide();
			}
        }).bind('keyup keydown', function() {
			$("#selTenpo_meisai").change();
		});

        //前のデータボタン押下時
        $("#btnPrevData").click(function () {
			$("#selTenpo_meisai").get(0).selectedIndex = $("#selTenpo_meisai").get(0).selectedIndex - 1
			asjGetMeisai();
			asjControlButtondisplay();
			if ($("#selTenpo_meisai").is(':visible')){
				//本部ﾛｸﾞｲﾝ時
				var sel = document.getElementById("selTenpo_meisai");
				if (sel.length==1){
					//店舗SelectBoxに一つのみの場合
					$("#btnPrevData").hide();
					$("#btnNextData").hide();
				}
			}else{
				//店舗ﾛｸﾞｲﾝ時
				$("#btnPrevData").hide();
				$("#btnNextData").hide();
			}
        });

        //次のデータボタン押下時
        $("#btnNextData").click(function () {
			$("#selTenpo_meisai").get(0).selectedIndex = $("#selTenpo_meisai").get(0).selectedIndex + 1
			asjGetMeisai();
			asjControlButtondisplay();
			if ($("#selTenpo_meisai").is(':visible')){
				//本部ﾛｸﾞｲﾝ時
				var sel = document.getElementById("selTenpo_meisai");
				if (sel.length==1){
					//店舗SelectBoxに一つのみの場合
					$("#btnPrevData").hide();
					$("#btnNextData").hide();
				}
			}else{
				//店舗ﾛｸﾞｲﾝ時
				$("#btnPrevData").hide();
				$("#btnNextData").hide();
			}
        });

        //全店舗PDF出力ボタン押下時
        $("#btnPDFAll").click(function () {
			//ボタン非表示
			asDisplayProcessing(false,false,true);
			asDisplayMeisaihid();
			//Ajax処理
            $("#divMeisaiForPDF").load("../tfr160/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFALL %>
				,TaisyoYear     : "<%= apintYear %>"
				,TaisyoMonth    : "<%= apintMonth %>"
				,selKigyo       : <%= aplngSelKigyoCd %>
				,CreateDate		: "<%= apstrCreateDate %>"
				,rdoMeisai      : <%= apintMeisai %>
				,rdoShuturyoku  : <%= apintSyuturyoku %>
				,hidPage		: csGetCookie('hidPage')
				,hidDate		: csGetCookie('hidDate')
				,hidTime		: csGetCookie('hidTime')
				}
			, function(text, status) {csjExecute_CallBack(text, status);
				asjControlButtondisplay();
        		asDisplayMeisaidisp();
        		if ($("#selTenpo_meisai").is(':visible')){
					//本部ﾛｸﾞｲﾝ時
					var sel = document.getElementById("selTenpo_meisai");
					if (sel.length==1){
						//店舗SelectBoxに一つのみの場合
						$("#btnPrevData").hide();
						$("#btnNextData").hide();
					}
				}else{
					//店舗ﾛｸﾞｲﾝ時
					$("#btnPrevData").hide();
					$("#btnNextData").hide();
				}
        	})
        });

        //選択店舗PDF出力ボタン押下時
        $("#btnPDFSELECT").click(function () {
			//ボタン非表示
			asDisplayProcessing(false,false,true);
			asDisplayMeisaihid();

			var jTenpoCD
			if ($("#selTenpo_meisai").is(':visible')){
				//本部ﾛｸﾞｲﾝ時
				jTenpoCD = $("#selTenpo_meisai option:selected").val()
			}else{
				//店舗ﾛｸﾞｲﾝ時
				jTenpoCD = $("#selTenpo_meisai").val()
			}

			//Ajax処理
            $("#divMeisaiForPDF").load("../tfr160/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFSELECT %>
				,TaisyoYear     : "<%= apintYear %>"
				,TaisyoMonth    : "<%= apintMonth %>"
				,selKigyo       : <%= aplngSelKigyoCd %>
				,selMeisaiTenpo : jTenpoCD
				,CreateDate		: "<%= apstrCreateDate %>"
				,rdoMeisai      : <%= apintMeisai %>
				,rdoShuturyoku  : <%= apintSyuturyoku %>
				,hidPage		: csGetCookie('hidPage')
				,hidDate		: csGetCookie('hidDate')
				,hidTime		: csGetCookie('hidTime')
				}
			, function(text, status) {csjExecute_CallBack(text, status);
				asjControlButtondisplay();
        		asDisplayMeisaidisp();
        		if ($("#selTenpo_meisai").is(':visible')){
					//本部ﾛｸﾞｲﾝ時
					var sel = document.getElementById("selTenpo_meisai");
					if (sel.length==1){
						//店舗SelectBoxに一つのみの場合
						$("#btnPrevData").hide();
						$("#btnNextData").hide();
					}
				}else{
					//店舗ﾛｸﾞｲﾝ時
					$("#btnPrevData").hide();
					$("#btnNextData").hide();
				}
        	})
        });
        
        //各ﾎﾞﾀﾝ押下時処理↑↑↑↑↑↑↑↑
    })


//次へ前へボタン表示制御
function asjControlButtondisplay(){
	var jsel = document.getElementById("selTenpo_meisai");
	switch ($("#selTenpo_meisai").get(0).selectedIndex){
	case 0:
		$('#btnNextData').css("visibility","visible");
		$("#btnPrevData").hide();
		$("#btnNextData").show();
		break;
	case jsel.length-1:
		$('#btnPrevData').css("visibility","visible");
		$("#btnPrevData").show();
		$("#btnNextData").hide();
		break;
	default:
		$('#btnPrevData').css("visibility","visible");
		$('#btnNextData').css("visibility","visible");
		$("#btnPrevData").show();
		$("#btnNextData").show();
		break;
	}
}

//明細ﾛｰﾄﾞ処理
function asjGetMeisai(){
	var jTenpoCD
	if ($("#selTenpo_meisai").is(':visible')){
		//本部ﾛｸﾞｲﾝ時
		jTenpoCD = $("#selTenpo_meisai option:selected").val();
	}else{
		//店舗ﾛｸﾞｲﾝ時
		jTenpoCD = $("#selTenpo_meisai").val();
	}
    //ボタン非表示
    asDisplayProcessing(false,true,true);
	asDisplayMeisaihid();

	$("#divMeisai_meisai").html('');

	//Ajax処理
	$("#divMeisai_meisai").load("../tfr160/crw.asp"
		, {
		processing      : <%= P_CON_PHASE_CHANGEPAGE %>
		,TaisyoYear     : <%= apintYear %>
		,TaisyoMonth    : <%= apintMonth %>
		,selKigyo       : <%= aplngSelKigyoCd %>
		,selTenpo       : "<%= apstrSelTenpoIdx %>"
		,rdoMeisai      : <%= apintMeisai %>
		,rdoShuturyoku  : <%= apintSyuturyoku %>
		,selMeisaiTenpo : jTenpoCD
		,CreateDate		: "<%= apstrCreateDate %>"
		}
	, function(text, status) {
	    if (csjExecute_CallBack(text, status)){
			asDisplayMeisaidisp();
	 		if (text.indexOf("<%= MSG_ERR018 %>") == -1){
	 		//明細表示
	 			if ($("#divMeisai_jouken").html() != ''){
		 			if (text.indexOf("<%= MSG_ERR001 %>") == -1){
		 				$("#btnPDFAll").show();
	 					$("#btnPDFSELECT").show();
	 					$("#taishoutsuki").css('width','');
	 					$('#selTenpo_meisai').attr('disabled','');
	 				}else{
	 					$("#divMeisai_jouken").html('');
	 				}
	 			}else{
		 			$("#btnPDFAll").show();
	 				$("#btnPDFSELECT").show();
 					$("#taishoutsuki").css('width','');
 					$('#selTenpo_meisai').attr('disabled','');
	 			}
	 		}else{
	 		//総合計無し
	 			$("#btnPDFAll").show();
	 			$("#btnPDFSELECT").hide();
				$("#taishoutsuki").text('');
				$("#kigyoumei").text('');
				$("#shimejyotai").text('');
				<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
					$("#taishoutsuki").css('width','293px');
				<% ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Then %>
					$("#taishoutsuki").css('width','303px');
				<% Else %>
				    <% If cfEqDeviceType(G_CON_DEVICE_VX_100) Then %>
						$("#taishoutsuki").css('width','318px');
					<% Else %>
						$("#taishoutsuki").css('width','308px');
					<% End If %>
				<% End If %>
				$('#selTenpo_meisai').attr('disabled','');
	 		}
		}
	})
}

</script>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名　　　: Sub asCreateHtml_Meisai()
'*  機能概要　　: 明細画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'*             : Rev 24.12.02　V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xIdx
Dim xTaishoutsuki
Dim xKigyoumei
Dim xNyukin
Dim xSyukkin
Dim xZandaka
Dim xGoukeiTitleHyojun
Dim xGoukeiTitleKeigen
Dim xGoukeiTitleSonota
Dim xGoukeiTitleSentakuNashi
Dim xGoukeiTitle
Dim xShimejyotai
Dim xSyukkinSumSentakuNashi '合計 選択無し
Dim xSyukkinSumHyojun       '合計 標準
Dim xSyukkinSumKeigen       '合計 軽減
Dim xSyukkinSumSonota       '合計 その他
Dim xJigyosha '事業者情報
Dim xTaxRate  '消費税率
Dim xFieldZandakaColCount  '前月残高 colspan
Dim xFieldTotalColCount    '合計 colspan

	'企業名のｾｯﾄ	
	xKigyoumei = Replace(apstrMeisaiData(P_CON_WA_KIGYO_NAME,0),"企業(R)","")
	xKigyoumei = Replace(xKigyoumei,"企業(E)","")
	xKigyoumei = Replace(xKigyoumei,":","")
	xKigyoumei = Replace(xKigyoumei,Clng(Left(apstrMeisaiTenpoCd,8)),"")
	xKigyoumei = Replace(xKigyoumei," ","")

	If apintFcMode = 2 and clng(cfNullToZero(apstrMeisaiData(P_CON_WA_KIGYOCD,0))) = aplngLogonKigyoCd Then
		xKigyoumei = "(自企業)"
	End If
	
	xGoukeiTitleHyojun = "<<標準税率>>"
	xGoukeiTitleKeigen = "<<軽減税率>>"
	xGoukeiTitleSonota = "<<その他>>"
	xGoukeiTitleSentakuNashi = "<<選択無し>>"
	xGoukeiTitle = "<<合計>>"

	If apintMeisai = 0 Then
	    xFieldZandakaColCount = 6
	    xFieldTotalColCount = 4
	Else
	    xFieldZandakaColCount = 8
	    xFieldTotalColCount = 6
	End If
	

%>
<!-- 明細 -->
<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
<table class="tbl_radius tbl_shadow tbl_center tableMeisai" width="845px">
<% Else %>
<table class="tbl_radius tbl_shadow tbl_center tableMeisai" style="table-layout: fixed;" width="845px">
<% End If %>
<colgroup>
<% If apintMeisai = 0 Then %>
	<col width="85px"><%'購入日%>
	<col width="150px"><%'科目名%>
	<col width="170px"><%'品目%>
	<col width="170px"><%'購入先%>
	<col width="90px"><%'入金額%>
	<col width="90px"><%'出金額%>
	<col width="90px"><%'残高%>
<% Else %>
	<col width="85px"><%'購入日%>
	<col width="150px"><%'科目名%>
	<col width="170px"><%'品目%>
	<col width="170px"><%'購入先%>
	<col width="125px"><%'事業者情報%>
	<col width="90px"><%'消費税率%>
	<col width="90px"><%'入金額%>
	<col width="90px"><%'出金額%>
	<col width="90px"><%'残高%>
<% End If %>
</colgroup>
	<thead>
<% If apintMeisai = 0 Then %>
		<tr>
			<td class="cell_header cell_center" colspan="4" width="575px">科目名</td>
			<td class="cell_header cell_center" width="90px">入金額</td>
			<td class="cell_header cell_center" width="90px">出金額</td>
			<td class="cell_header cell_center" width="90px">残高</td>
		</tr>
<% Else %>
		<tr>
			<td class="cell_header cell_center">購入日</td>
			<td class="cell_header cell_center">科目名</td>
			<td class="cell_header cell_center">品目</td>
			<td class="cell_header cell_center">購入先</td>
			<td class="cell_header cell_center">事業者情報</td>
			<td class="cell_header cell_center">消費税率</td>
			<td class="cell_header cell_center">入金額</td>
			<td class="cell_header cell_center">出金額</td>
			<td class="cell_header cell_center">残高</td>
		</tr>
<% End If %>
	</thead>
	<tbody>
<%'前月残高の出力%>
		<tr>
			<td class="cell_field cell_right font_bold" colspan="<%= xFieldZandakaColCount %>" width="755px"><%= Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KAMOKUMEI,0),""))) %></td>
			<td class="cell_field cell_right" width="90px"><%= FormatNumber(CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_ZANDAKA,0))),0,-1,0,-1) %></td>
		</tr>
<%
	'合計計算用の変数初期値
	xNyukin  = 0
	xSyukkin = 0
	xZandaka = CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_ZANDAKA,0)))
	xSyukkinSumSentakuNashi = 0
    xSyukkinSumHyojun = 0
    xSyukkinSumKeigen = 0
    xSyukkinSumSonota = 0
	
	'対象月のｾｯﾄ
	xTaishoutsuki = ""
	xTaishoutsuki = xTaishoutsuki & cfZeroFmt(Clng(apintYear),4) & "年" & cfZeroFmt(Clng(apintMonth),2) & "月度　"
	xTaishoutsuki = xTaishoutsuki & Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_TAISYOKIKAN,0),"")))
	
	'締状態のｾｯﾄ
	xShimejyotai = Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_SHIMEJYOTAI,0),"")))
%>
<%'明細行の出力%>
<% If apintMeisai = 0 Then %>
	<% For xIdx = 1 To Ubound(apstrMeisaiData,2) %>
<%
		Select Case CInt(cfNullToZero(apstrMeisaiData(P_CON_WA_HYOJIFLAG,xIdx)))
			Case 1
				xNyukin  = xNyukin + CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_NYUKINGAKU,xIdx)))
				xZandaka = xZandaka + CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_ZANDAKA,xIdx)))
			Case 2,4
				xSyukkin = xSyukkin + CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_SYUKKINGAKU,xIdx)))
				xZandaka = xZandaka + CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_ZANDAKA,xIdx)))
		End Select

%>
		<tr>
		<% Select Case CInt(cfNullToZero(apstrMeisaiData(P_CON_WA_HYOJIFLAG,xIdx))) %>
			<% Case 1 %>
			<td class="cell_field cell_left" colspan="4" width="575px"><%= Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KAMOKUMEI,xIdx),""))) %></td>
			<td class="cell_field cell_right" width="90px"><%= FormatNumber(CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_NYUKINGAKU,xIdx))),0,-1,0,-1) %></td>
			<td class="cell_field cell_right" width="90px">&nbsp;</td>
			<td class="cell_field cell_right" width="90px"><%= FormatNumber(xZandaka,0,-1,0,-1) %></td>
			<% Case 2,4 %>
			<td class="cell_field cell_left" colspan="4" width="575px"><%= CInt(cfNullToZero(apstrMeisaiData(P_CON_WA_KAMOKUCD,xIdx))) & ":" & Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KAMOKUMEI,xIdx),""))) %></td>
			<td class="cell_field cell_right" width="90px">&nbsp;</td>
			<td class="cell_field cell_right" width="90px"><%= FormatNumber(CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_SYUKKINGAKU,xIdx))),0,-1,0,-1) %></td>
			<td class="cell_field cell_right" width="90px"><%= FormatNumber(xZandaka,0,-1,0,-1) %></td>
			<% Case 3,5 %>
			<td class="cell_field cell_field_sum1 cell_right font_bold" colspan="4" width="575px"><%= Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KAMOKUMEI,xIdx),""))) %></td>
			<td class="cell_field cell_field_sum1 cell_right" width="90px">&nbsp;</td>
			<td class="cell_field cell_field_sum1 cell_right" width="90px"><%= FormatNumber(CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_SYUKKINGAKU,xIdx))),0,-1,0,-1) %></td>
			<td class="cell_field cell_field_sum1 cell_right" width="90px"><%= FormatNumber(xZandaka,0,-1,0,-1) %></td>
		<% End Select %>
		</tr>
	<% Next %>
<% Else %>
	<% For xIdx = 1 To Ubound(apstrMeisaiData,2) %>
<%
	xNyukin  = xNyukin + CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_NYUKINGAKU,xIdx)))
	xSyukkin = xSyukkin + CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_SYUKKINGAKU,xIdx)))
	xZandaka = xZandaka + CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_ZANDAKA,xIdx)))
	Select Case apstrMeisaiData(P_CON_WA_JIGYOSHA,xIdx) '事業者情報区分
    	Case "0" '選択無し
	    	xJigyosha = "選択無し"
    	Case "1" '登録番号あり
	    	xJigyosha = "登録番号あり"
    	Case "2" '登録番号なし
	    	xJigyosha = "登録番号なし"
    End Select

	Select Case apstrMeisaiData(P_CON_WA_TAXRATE,xIdx) '消費税率区分
    	Case "0" '選択無し
	    	xTaxRate = "選択無し"
        	xSyukkinSumSentakuNashi = xSyukkinSumSentakuNashi + CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_SYUKKINGAKU,xIdx)))
    	Case "1" '標準
	    	xTaxRate = "標準"
        	xSyukkinSumHyojun = xSyukkinSumHyojun + CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_SYUKKINGAKU,xIdx)))
    	Case "2" '軽減
	    	xTaxRate = "軽減"
			xSyukkinSumKeigen = xSyukkinSumKeigen + CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_SYUKKINGAKU,xIdx)))
    	Case "3" 'その他
	    	xTaxRate = "その他"
        	xSyukkinSumSonota = xSyukkinSumSonota + CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_SYUKKINGAKU,xIdx)))
    End Select
%>
		<tr>
		<% Select Case CInt(cfNullToZero(apstrMeisaiData(P_CON_WA_HYOJIFLAG,xIdx))) %>
			<% Case 1 %>
			<% If Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KONYUBI,xIdx - 1),""))) <> Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KONYUBI,xIdx),""))) Then %>
			<td class="cell_field cell_center"><%= Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KONYUBI,xIdx),""))) %></td>
			<td class="cell_field cell_left" style="word-break: break-all;"><%= Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KAMOKUMEI,xIdx),""))) %></td>
			<% Else %>
			<td class="cell_field cell_center"></td>
				<% If Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KAMOKUMEI,xIdx - 1),""))) <> Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KAMOKUMEI,xIdx),""))) Then %>
			<td class="cell_field cell_left" style="word-break: break-all;"><%= Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KAMOKUMEI,xIdx),""))) %></td>
				<% Else %>
			<td class="cell_field cell_left" style="word-break: break-all;">&nbsp;</td>
				<% End If %>
			<% End If %>
			<td class="cell_field cell_left" style="word-break: break-all;"><%= Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_HINMOKU,xIdx),""))) %></td>
			<td class="cell_field cell_left" style="word-break: break-all;"><%= Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KONYUSAKI,xIdx),""))) %></td>
			<td class="cell_field cell_center">&nbsp;</td>
			<td class="cell_field cell_center">&nbsp;</td>
			<td class="cell_field cell_right"><%= FormatNumber(CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_NYUKINGAKU,xIdx))),0,-1,0,-1) %></td>
			<td class="cell_field cell_right">&nbsp;</td>
			<td class="cell_field cell_right"><%= FormatNumber(xZandaka,0,-1,0,-1) %></td>
			<% Case 2,4 %>
			<% If Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KONYUBI,xIdx - 1),""))) <> Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KONYUBI,xIdx),""))) Then %>
			<td class="cell_field cell_center"><%= Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KONYUBI,xIdx),""))) %></td>
			<td class="cell_field cell_left" style="word-break: break-all;"><%= CInt(cfNullToZero(apstrMeisaiData(P_CON_WA_KAMOKUCD,xIdx))) & ":" & Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KAMOKUMEI,xIdx),""))) %></td>
			<% Else %>
			<td class="cell_field cell_center"></td>
				<% If CInt(cfNullToZero(apstrMeisaiData(P_CON_WA_KAMOKUCD,xIdx - 1))) & ":" & Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KAMOKUMEI,xIdx - 1),""))) <> CInt(cfNullToZero(apstrMeisaiData(P_CON_WA_KAMOKUCD,xIdx))) & ":" & Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KAMOKUMEI,xIdx),""))) Then %>
			<td class="cell_field cell_left" style="word-break: break-all;"><%= CInt(cfNullToZero(apstrMeisaiData(P_CON_WA_KAMOKUCD,xIdx))) & ":" & Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KAMOKUMEI,xIdx),""))) %></td>
				<% Else %>
			<td class="cell_field cell_left" style="word-break: break-all;">&nbsp;</td>
				<% End If %>
			<% End If %>
			<td class="cell_field cell_left" style="word-break: break-all;"><%= Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_HINMOKU,xIdx),""))) %></td>
			<td class="cell_field cell_left" style="word-break: break-all;"><%= Trim(Cstr(cfNullToDefault(apstrMeisaiData(P_CON_WA_KONYUSAKI,xIdx),""))) %></td>
			<td class="cell_field cell_center"><%= xJigyosha %></td>
			<td class="cell_field cell_center"><%= xTaxRate %></td>
			<td class="cell_field cell_right">&nbsp;</td>
			<td class="cell_field cell_right"><%= FormatNumber(CCur(cfNullToZero(apstrMeisaiData(P_CON_WA_SYUKKINGAKU,xIdx))),0,-1,0,-1) %></td>
			<td class="cell_field cell_right"><%= FormatNumber(xZandaka,0,-1,0,-1) %></td>
		<% End Select %>
		</tr>
	<% Next %>
<% End If %>
<%'合計行の出力%>
<% If apintMeisai = 1 Then %>
		<tr>
			<td class="cell_field cell_field_sum2 cell_right font_bold" colspan="7" width="575px"><%= xGoukeiTitleHyojun %></td>
			<td class="cell_field cell_field_sum2 cell_right" width="90px"><%= FormatNumber(xSyukkinSumHyojun,0,-1,0,-1) %></td>
			<td class="cell_field cell_field_sum2 cell_right" width="90px"></td>
		</tr>
		<tr>
			<td class="cell_field cell_field_sum2 cell_right font_bold" colspan="7" width="575px"><%= xGoukeiTitleKeigen %></td>
			<td class="cell_field cell_field_sum2 cell_right" width="90px"><%= FormatNumber(xSyukkinSumKeigen,0,-1,0,-1) %></td>
			<td class="cell_field cell_field_sum2 cell_right" width="90px"></td>
		</tr>
		<tr>
			<td class="cell_field cell_field_sum2 cell_right font_bold" colspan="7" width="575px"><%= xGoukeiTitleSonota %></td>
			<td class="cell_field cell_field_sum2 cell_right" width="90px"><%= FormatNumber(xSyukkinSumSonota,0,-1,0,-1) %></td>
			<td class="cell_field cell_field_sum2 cell_right" width="90px"></td>
		</tr>
		<tr>
			<td class="cell_field cell_field_sum2 cell_right font_bold" colspan="7" width="575px"><%= xGoukeiTitleSentakuNashi %></td>
			<td class="cell_field cell_field_sum2 cell_right" width="90px"><%= FormatNumber(xSyukkinSumSentakuNashi,0,-1,0,-1) %></td>
			<td class="cell_field cell_field_sum2 cell_right" width="90px"></td>
		</tr>
<% End If %>
		<tr>
			<td class="cell_field cell_field_sum2 cell_right font_bold" colspan="<%= xFieldTotalColCount%>" width="575px"><%= xGoukeiTitle %></td>
			<td class="cell_field cell_field_sum2 cell_right" width="90px"><%= FormatNumber(xNyukin,0,-1,0,-1) %></td>
			<td class="cell_field cell_field_sum2 cell_right" width="90px"><%= FormatNumber(xSyukkin,0,-1,0,-1) %></td>
			<td class="cell_field cell_field_sum2 cell_right" width="90px"><%= FormatNumber(xZandaka,0,-1,0,-1) %></td>
		</tr>
	</tbody>
</table>

<script Language="JavaScript">
<!--
    $(function () {
		$("#taishoutsuki").text('<%=xTaishoutsuki%>');
		$("#kigyoumei").text('<%=xKigyoumei%>');
		<% if xShimejyotai = "" then%>
		$("#shimejyotaititle").text('');
		$("#shimejyotaikoron").text('');
		$("#shimejyotai").text('');
		<% else %>
		$("#shimejyotaititle").text('締状態');
		$("#shimejyotaikoron").text('：');
		$("#shimejyotai").text('<%=xShimejyotai%>');
		<% end if %>

		//ｽｸﾛｰﾙされないﾊﾞｸﾞ対応
		$("#divMeisai_meisai").hide();
		$("#divMeisai_meisai").show();
	})

//-->
</script>
<%
End Sub
%>

<%
Function afInsertWkDataSummary()
'************************************************************************
'*  関数名　　　: Function afInsertWkDataSummary()
'*  機能概要　　: WKデータ作成(総合計)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
Dim xSql
	
	afInsertWkDataSummary = False

On Error Resume Next

	xSql = xSql & "INSERT INTO SVF_小口現金出納帳_新"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"	
	xSql = xSql & "     , 表示ﾌﾗｸﾞ"	
	xSql = xSql & "     , 購入日"
	xSql = xSql & "     , 伝票番号"
	xSql = xSql & "     , 行番号"
	xSql = xSql & "     , 科目CD"	
	xSql = xSql & "     , 科目名"
	xSql = xSql & "     , 品目"
	xSql = xSql & "     , 入金額"
	xSql = xSql & "     , 出金額"
	xSql = xSql & "     , 残高"
	xSql = xSql & "     , 購入先"
	xSql = xSql & "     , 締状態"
	xSql = xSql & "     , 対象期間 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 99999999"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 99999"
	xSql = xSql & "     , ''"	
	xSql = xSql & "     , 表示ﾌﾗｸﾞ"	
	xSql = xSql & "     , ''"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 科目CD"	
	xSql = xSql & "     , 科目名"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , SUM(入金額)"
	xSql = xSql & "     , SUM(出金額)"
	xSql = xSql & "     , SUM(残高)"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , 対象期間"
	xSql = xSql & "  FROM SVF_小口現金出納帳_新 WITH(NOLOCK)"
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       表示ﾌﾗｸﾞ"	
	xSql = xSql & "     , 科目CD"	
	xSql = xSql & "     , 科目名"
	xSql = xSql & "     , SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 対象期間"

	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkDataSummary(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End If

	afInsertWkDataSummary = True

End Function
%>

<%
Function afOpenReport()
'************************************************************************
'*  関数名　　　: Function afOpenReport()
'*  機能概要　　: 帳票表示
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
Dim xSql
Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenReport = False
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('00000' + CONVERT(Varchar,店舗CD), 5) AS 改ページキー"
	xSql = xSql & "     ,CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD"
	xSql = xSql & "  FROM SVF_小口現金出納帳_新 WITH(NOLOCK)"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
	If Cstr(apintPhase) = P_CON_PHASE_PDFSELECT Then
		'選択ﾃﾞｰﾀ出力ﾎﾞﾀﾝ押下時
		xSql = xSql & "    AND 企業CD = " & Clng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & Clng(Right(apstrMeisaiTenpoCd,5))
	ElseIf Cstr(apintSyuturyoku) = "1" Then
		'表示内容で「総合計」を選択した場合
		xSql = xSql & "    AND 店舗CD = 99999"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       SORT企業CD"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 購入日"
	xSql = xSql & "     , 表示ﾌﾗｸﾞ"
	xSql = xSql & "     , 科目CD"
	xSql = xSql & "     , 品目"
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
		'ｴﾗｰ
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afOpenReport(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			apintErrCd = 3
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tfr160.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "対象月度"     ,cfZeroFmt(Clng(apintYear),4) & "年" & cfZeroFmt(Clng(apintMonth),2) & "月度"
		
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")

	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSrchWriteTime)
	End If
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script type="text/javascript">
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
			SubPdfWin = window.open('../tfr160/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=1','',jOption)
			
		//-->
		</script>
<%
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenReport = True

End Function
%>

<%
Sub asAppendDownloadSql()
'************************************************************************
'*  関数名　　　: Sub asAppendDownloadSql()
'*  機能概要　　: ダウンロード時対象データ取得用
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'*             : Rev 24.12.02　V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
	Dim xSql
	Dim xIdx
	
	xSql = ""
	
	For xIdx = 0 To (aplngJskTenpoCnt - 1)
		
		If apstrDownloadSql <> "" Then
			xSql = " UNION ALL "
		End If

		'入金情報
		xSql = xSql & "SELECT "
		xSql = xSql & "       M_店舗.店舗名称"
		xSql = xSql & "     , 入金F.年月日"
		xSql = xSql & "     , 0 科目CD"
		xSql = xSql & "     , '小口入金'"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , '' AS 事業者情報"
		xSql = xSql & "     , '' AS 消費税率"
		xSql = xSql & "     , '' 品目"
		xSql = xSql & "     , 金額 入金額"
		xSql = xSql & "     , null 出金額"
		xSql = xSql & "     , M_店舗.店舗CD"
		xSql = xSql & "  FROM F_小口現金入金F 入金F WITH(NOLOCK)"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_店舗 WITH(NOLOCK)"
		xSql = xSql & "    ON M_店舗.企業CD = 入金F.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = 入金F.店舗CD"
		xSql = xSql & " WHERE 入金F.企業CD = " & apstrLoopKigyoCd
		xSql = xSql & "   AND 入金F.店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
		xSql = xSql & "   AND 入金F.年月日 >= '" & apstrStartDay & "'"
		xSql = xSql & "   AND 入金F.年月日 <= '" & apstrEndDay & "'"
		'出金情報
		xSql = xSql & " UNION ALL "	
		xSql = xSql & "SELECT "
		xSql = xSql & "       M_店舗.店舗名称"
		xSql = xSql & "     , 出金F.年月日"
		xSql = xSql & "     , 科目M.科目CD"
		xSql = xSql & "     , 科目M.科目名称"
		xSql = xSql & "     , 出金F.購入先名"
		xSql = xSql & "     , CASE WHEN 事業者情報区分 = 0"
		xSql = xSql & "            THEN '選択無し'"
		xSql = xSql & "            WHEN 事業者情報区分 = 1"
		xSql = xSql & "            THEN '登録番号あり'"
		xSql = xSql & "            WHEN 事業者情報区分 = 2"
		xSql = xSql & "            THEN '登録番号なし'"
		xSql = xSql & "            ELSE ''"
		xSql = xSql & "       END AS 事業者情報"
		xSql = xSql & "     , CASE WHEN 消費税率区分 = 0"
		xSql = xSql & "            THEN '選択無し'"
		xSql = xSql & "            WHEN 消費税率区分 = 1"
		xSql = xSql & "            THEN '標準'"
		xSql = xSql & "            WHEN 消費税率区分 = 2"
		xSql = xSql & "            THEN '軽減'"
		xSql = xSql & "            WHEN 消費税率区分 = 3"
		xSql = xSql & "            THEN 'その他'"
		xSql = xSql & "            ELSE ''"
		xSql = xSql & "       END AS 消費税率"
		xSql = xSql & "     , 出金F.品目"
		xSql = xSql & "     , null 入金額"
		xSql = xSql & "     , 出金F.金額 出金額"
		xSql = xSql & "     , M_店舗.店舗CD"
		xSql = xSql & "  FROM F_小口現金出金F 出金F WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_小口現金科目 科目M WITH(NOLOCK)"
		xSql = xSql & "    ON 出金F.企業CD = 科目M.企業CD"
		xSql = xSql & "   AND 出金F.科目CD = 科目M.科目CD"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_店舗 WITH(NOLOCK)"
		xSql = xSql & "    ON M_店舗.企業CD = 出金F.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = 出金F.店舗CD"
		xSql = xSql & " WHERE 出金F.企業CD = " & apstrLoopKigyoCd
		xSql = xSql & "   AND 出金F.店舗CD = " & cint(cfNullToZero(aparrJskTenpoTbl(1,xIdx)))
		xSql = xSql & "   AND 出金F.年月日 >= '" & apstrStartDay & "'"
		xSql = xSql & "   AND 出金F.年月日 <= '" & apstrEndDay & "'"
		xSql = xSql & "   AND 出金F.科目CD <> 0"				
		'事業者情報
		Select Case apstrJigyosha
			Case "0"
				xSql = xSql & "   AND 出金F.事業者情報区分 = 0 "
			Case "1"
				xSql = xSql & "   AND 出金F.事業者情報区分 = 1 "
			Case "2"
				xSql = xSql & "   AND 出金F.事業者情報区分 = 2 "
		End Select

		apstrDownloadSql = apstrDownloadSql & xSql
	
	Next
	
End Sub
%>

<%
Function afDownLoadExecute()
'************************************************************************
'*  関数名　　　: Function afDownLoadExecute()
'*  機能概要　　: ダウンロード処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
	Dim xCol
	Dim xRow
	Dim xSqlOrder
	Dim xintTempDataCnt
	Dim xarrTempDataTbl()
	Dim xFileName

		
	xFileName = ""

	afDownLoadExecute = False
	
	'ダウンロードデータ取得SQLがない場合、処理を行わない
	If apstrDownloadSql = "" Then
		apintErrCd = 3
		Exit Function
	End If
		
	'ORDER句を作成
	xSqlOrder = " ORDER BY 店舗CD,年月日,科目CD,品目 "
		
	'SQL実行
	Select Case cfMkArraySearchData(apstrDownloadSql & xSqlOrder, xintTempDataCnt, xarrTempDataTbl, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afDownLoadExecute(crw.asp):" & err.Description & "【SQL】" & apstrDownloadSql & xSqlOrder, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 3
			Exit Function
	End Select
%>
	
	<%'ダウンロード用%>
	<form name="frmDownload" id="idfrmDownload" target="_self" method="POST" action="../tfr160/file_download.asp">
			<input type="hidden" name="hidDownloadFileName" value="小口現金出納帳.csv">
<%
	'店舗CDを配列から除去
	Redim xarrDLDataTbl(UBound(xarrTempDataTbl, 1) - 1, UBound(xarrTempDataTbl, 2))
	For xCol = 0 To UBound(xarrTempDataTbl, 1) - 1
		For xRow = 0 To UBound(xarrTempDataTbl, 2)
%>
			<input type="hidden" name="hidarrTempDataTbl_<%=xCol%>_<%=xRow%>" value="<%=xarrTempDataTbl(xCol, xRow)%>">
<%
		Next
	Next
%>
			<input type="hidden" name="hidRow" value="<%=UBound(xarrTempDataTbl, 2)%>">
	</form>

<%
	'正常終了
	afDownLoadExecute = True
	
End Function
%>