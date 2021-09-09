<%@ Language=VBScript %>
<%option explicit%>
<%Response.Buffer = TRUE%> 
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名: crw.asp
'*  機能概要　: レポートのプレビュー画面を作成
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'*            : Rev 14.10.21 includeファイルの変更  by 末永
'*            : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'*            : Rev 21.6.10  No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'*            : Rev 21.9.8   No.283 値割引明細・支払内訳で設定のない売上区分が表示される(help-7039) by tamura
'************************************************************************
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common/fccommon.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->

<!--#INCLUDE FILE="common.asp"-->
<%
	'■ 変数宣言
	Dim apstrSysDate			'ｼｽﾃﾑ日付
	Dim apintErrCd				'ｴﾗｰｺｰﾄﾞ
	Dim aplngKigyoCd			'ﾛｸﾞｵﾝ企業CD
	Dim apblnFlgSummary			'総合計表示ﾌﾗｸﾞ(日付比較による対象期間が異なる場合は非表示、店舗絞込み時も非表示)
	'前画面入力値
	Dim apintReqJyoken			'引継検索条件【1:年度 2:月度 3:日】
	Dim apstrReqFromY			'対象年FROM
	Dim apstrReqFromM			'対象月FROM(ｾﾞﾛﾌｫｰﾏｯﾄ)
	Dim apstrReqFromD			'対象日FROM(ｾﾞﾛﾌｫｰﾏｯﾄ)
	Dim apstrReqToY				'対象年TO
	Dim apstrReqToM				'対象月TO(ｾﾞﾛﾌｫｰﾏｯﾄ)
	Dim apstrReqToD				'対象日TO(ｾﾞﾛﾌｫｰﾏｯﾄ)
	Dim apstrReqDateFrom		'明細対象期間FROM
	Dim apstrReqDateTo			'明細対象期間TO
	Dim apstrReqHeader			'対象期間ヘッダ
	Dim apstrReqSelKigyo		'選択企業CD(未選択時"0")
	Dim apstrReqSelTenpoCSV		'選択店舗CD(未選択時"NOSELECT"、gar021以降の場合"企業CD + 店舗CD")

	'企業ループ処理用変数
	Dim aparrKigyoTbl()			'表示企業情報配列
	Dim apintKigyoCnt			'表示企業配列件数
	Dim apstrLoopKigyoCd		'企業CD
	Dim apstrLoopTenpoCdCSV		'店舗CD(カンマ区切り)
	Dim apintLoopKessanD		'決算日
	Dim apintLoopKessanM		'決算月
	Dim apintLoopFlgGetudo		'月度ﾌﾗｸﾞ
	Dim apintLoopFlgNendo		'年度ﾌﾗｸﾞ
	Dim apstrLoopDateFrom		'明細対象期間FROM(日付)
	Dim apstrLoopDateTo			'明細対象期間TO(日付)
	
	Dim apintFcKbn              'FC区分
	Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	Dim apstrKiten              '基点日
	Dim apstrSelKigyoCd			'選択企業コード
	Dim apstrTenpoData			'店舗選択
	Dim apintTenpoKbn			'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	
	Dim apTaishoubi_KigyouTenpo()	'明細部の対象日表示用
	Dim apTaishoubi_Meisai()		'明細部の対象日表示用
	
	Dim apstrCreditDataSql		'--- ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀ取得SQL格納用
	Dim apintCreditDataFlg		'--- ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀの有無(ﾃﾞｰﾀ 0：なし、1：あり）

	'主処理
	Call asMain

'************************************************************************
'*	関数名	  : asMain 
'*	機能概要  : メイン
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.11.7.13 新規作成 by 田坂
'*			  : Rev 12.1.26 NEC/日幸商事(No337)　対応　by　高木
'*            : Rev 21.6.10   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
Sub asMain()
	Dim xIdx
	Dim xCol

On Error Resume Next

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	aplngKigyoCd = CLng(Session("wk_ComCD"))	'ﾛｸﾞｵﾝ企業CD
	apstrSysDate = cfSetDatetime()				'システム日付を取得
	apblnFlgSummary = False
	
	apintFcKbn       = Right(Trim(CStr(SESSION("PROCID"))), 1)
	
	apstrSvrUserId   = Session("LogonId")			'ﾛｸﾞｲﾝﾕｰｻﾞｰID

    apintTenpoKbn	 = Session("Wk_ComType")
	
	Select Case Cint(Request("processing"))
'    Case P_CON_PHASE_CHANGEPAGE
	    '----------------------------------------------
	    '　明細HTML生成
	    '----------------------------------------------
'        Call asCreateHtml_Meisai
'        exit sub
    Case P_CON_PHASE_PDFALL,P_CON_PHASE_PDFSELECT
	    If Not afOpenRpt Then
		    Call asErrorHTML(apintErrCd)
		    Call cfCloseDatabase
		    Exit Sub
	    End If
        exit sub
    End Select
	
	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------
	apintReqJyoken = CInt(Request("hidJyoken"))		'検索条件【1:年度 2:月度 3:日】
	apstrReqFromY  = Request("TaisyoFrom_Year")		'対象年FROM
	apstrReqFromM  = Request("TaisyoFrom_Month")	'対象月FROM
	apstrReqFromD  = Request("TaisyoFrom_Day")		'対象日FROM
	apstrReqToY    = Request("TaisyoTo_Year")		'対象年TO
	apstrReqToM    = Request("TaisyoTo_Month")		'対象月TO
	apstrReqToD    = Request("TaisyoTo_Day")		'対象日TO
	apstrReqSelKigyo    = Replace(CStr(Request("selKigyoList")), " ", "")		'選択企業CD
	apstrReqSelTenpoCSV = Replace(CStr(Request("selTenpoList")), " ", "")		'選択店舗CD

	'店舗が複数の場合、合計表示ﾌﾗｸﾞを立てる
	if Cstr(apintTenpoKbn) <> CON_TENPO then
		Select Case Cint(Request("Shuturyoku"))
		Case P_CON_SHUTURYOKU_GOUKEI,P_CON_SHUTURYOKU_ALL
			apblnFlgSummary = true
		end select
	end if

	apstrKiten       = Request("kitenbi")           '基点日
	select case Session("PROCID") 
	case P_CON_PROGRAM_ID_SVR
		apstrSelKigyoCd	 = "0"
	case else
		apstrSelKigyoCd	 = Request("selKigyoList")		'引継選択企業CD
	end select
	
	if Cstr(apintTenpoKbn) = CON_TENPO then
		apstrTenpoData	 = afGetHyoujijun()
	else
		apstrTenpoData	 = Request("selTenpoList")		'引継選択店舗ｾｯﾄ
	end if

	'----------------------------------------------
	'　対象期間、ヘッダ文字列を設定
	'----------------------------------------------
	apstrReqHeader = ""
	Select Case apintReqJyoken
		Case 1	'年度指定
			apstrReqDateFrom = apstrReqFromY
			apstrReqDateTo   = apstrReqToY
			apstrReqHeader   = apstrReqHeader & apstrReqFromY & "年度 ～ "
			apstrReqHeader   = apstrReqHeader & apstrReqToY   & "年度"
		Case 2	'年月度指定
			apstrReqDateFrom = apstrReqFromY & "/" & apstrReqFromM
			apstrReqDateTo   = apstrReqToY & "/" & apstrReqToM
			apstrReqHeader   = apstrReqHeader & apstrReqFromY & "年" & apstrReqFromM & "月度 ～ "
			apstrReqHeader   = apstrReqHeader & apstrReqToY   & "年" & apstrReqToM   & "月度"
		Case 3	'年月日指定
			apstrReqDateFrom = apstrReqFromY & "/" & apstrReqFromM & "/" & apstrReqFromD
			apstrReqDateTo   = apstrReqToY & "/" & apstrReqToM & "/" & apstrReqToD
			apstrReqHeader   = apstrReqHeader & apstrReqFromY & "年"
			apstrReqHeader   = apstrReqHeader & apstrReqFromM & "月"
			apstrReqHeader   = apstrReqHeader & apstrReqFromD & "日 "
			apstrReqHeader = apstrReqHeader & "～ "
			apstrReqHeader = apstrReqHeader & apstrReqToY & "年"
			apstrReqHeader = apstrReqHeader & apstrReqToM & "月"
			apstrReqHeader = apstrReqHeader & apstrReqToD & "日"
	End Select
	
	Select Case Cint(Request("rdoDateKikan"))
	Case P_CON_KIKAN_TANJITU
		apstrReqDateTo = apstrReqDateFrom
	End Select

	'From-Toが同じ場合、明細表示はひとつにする
	If apstrReqDateFrom = apstrReqDateTo Then
		apstrReqHeader = Left(apstrReqHeader,Instr(apstrReqHeader,"～")-1)
		Select Case apintReqJyoken
		Case 3 '年月日指定時は曜日を追加
			apstrReqHeader = apstrReqHeader & afGetWeekDay(apstrReqDateFrom)
		end select
	End if

	
	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	If Not(cfConnectDatabase) Then
        Call asOutputLogTxt("asMain","crw.asp","","DB接続ｴﾗｰ")
		Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Exit Sub
	End If

	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_CHANGEPAGE
	    '----------------------------------------------
	    '　明細HTML生成
	    '----------------------------------------------
        Call asCreateHtml_Meisai
        exit sub
	End Select


	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	'----------------------------------------------
	'　表示対象企業データ取得
	'----------------------------------------------
	If Not afGetDispKigyoInfo() Then
		Call asErrorHTML(apintErrCd)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	Dim xstrPrevDateFrom	'前処理の対象日付FROM
	Dim xstrPrevDateTo		'前処理の対象日付TO
	Dim xIdx_MeisaiTenpo
	Dim xTempTenpoCode
	xIdx_MeisaiTenpo = 0

    'ワークテーブルのデータ削除
    If Not (afDelWork_NewaribikiMeisai()) Then
        Exit Sub
    End If

	'▽▽▽▽▽ 企業分ループ - ここから ▽▽▽▽▽
	For xIdx = 0 To UBound(aparrKigyoTbl, 2)

		'前処理のデータを格納
		If xIdx <> 0 Then
			xPrevBunseki = apintLoopBunseki
			For xCol = 0 To 47
				xPrevOutSort(xCol, 0) = aparrLoopOutSort(xCol)
			Next
			xstrPrevDateFrom = apstrLoopDateFrom
			xstrPrevDateTo   = apstrLoopDateTo
		End If

		'処理用変数に値を格納
		apstrLoopKigyoCd    = aparrKigyoTbl(0, xIdx)
		apstrLoopTenpoCdCSV = aparrKigyoTbl(1, xIdx)
		apintLoopKessanD    = CInt(aparrKigyoTbl(2, xIdx))
		apintLoopKessanM    = CInt(aparrKigyoTbl(3, xIdx))
		apintLoopFlgGetudo  = CInt(aparrKigyoTbl(4, xIdx))
		apintLoopFlgNendo   = CInt(aparrKigyoTbl(5, xIdx))

		'初回時と企業CDブレイク時、日付を取得(apstrLoopDateFrom、apstrLoopDateTo)
		If xIdx = 0 Then
			If Not afGetHiduke() Then
				Exit Sub
			End If
		Else
			If Cstr(aparrKigyoTbl(0, (xIdx - 1))) <> Cstr(apstrLoopKigyoCd) Then
				If Not afGetHiduke() Then
					Exit Sub
				End If
			End If
		End If


		'明細表示用の対象日を生成
		Select Case Cint(Request("processing"))
		Case P_CON_PHASE_SEARCH
			Select Case apintReqJyoken
			Case 1,2	'年度,月度
				For Each xTempTenpoCode In Split(apstrLoopTenpoCdCSV,",")
					Redim Preserve apTaishoubi_KigyouTenpo(xIdx_MeisaiTenpo)
					Redim Preserve apTaishoubi_Meisai(xIdx_MeisaiTenpo)
					apTaishoubi_KigyouTenpo(xIdx_MeisaiTenpo) = Right("0000000" & apstrLoopKigyoCd,8) & Right("0000" & xTempTenpoCode,5)
					apTaishoubi_Meisai(xIdx_MeisaiTenpo) = apstrReqHeader & "  " & Left(apstrLoopDateFrom, 4) & "年" & Mid(apstrLoopDateFrom, 6, 2) & "月" & Right(apstrLoopDateFrom,2) & "日 ～ " & Left(apstrLoopDateTo, 4) & "年" & Mid(apstrLoopDateTo, 6, 2) & "月" & Right(apstrLoopDateTo,2) & "日"
					xIdx_MeisaiTenpo = xIdx_MeisaiTenpo + 1
				Next
			End Select
		End Select

		'合計出力、売上基本マスタ相違判断
		If (xIdx <> 0) And (apblnFlgSummary = True) Then
			'対象期間が異なるかチェック
			If (xstrPrevDateFrom <> apstrLoopDateFrom) Or (xstrPrevDateTo <> apstrLoopDateTo) Then
				apblnFlgSummary      = False
			End If
		End If
			
		'--- ▼ (Rev 12.1.26)
		'--- 支払内訳の場合、表示対象のｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀがあるか
		If Cint(Request("Naiyou")) = P_CON_NAIYOU_SIHARAI Then
			If Not afGetCreditData() Then
				Call asErrorHTML(apintErrCd)
				Call cfCloseDatabase
				Exit Sub
			End If
		End If

		'WKデータ作成
		If Not afInsertWorkData() Then
			Call asErrorHTML(apintErrCd)
			Call cfCloseDatabase
			Exit Sub
		End If
		'--- ▲ (Rev 12.1.26)
			
	Next
	'△△△△△ 企業分ループ - ここまで △△△△△
	
	'----------------------------------------------
	'　合計データをワークに登録
	'----------------------------------------------
	Select Case Cint(Request("Shuturyoku"))
    Case P_CON_SHUTURYOKU_GOUKEI,P_CON_SHUTURYOKU_ALL
		If apblnFlgSummary Then
			If Not afInsertWorkTotalData() Then
				Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
				Call cfCloseDatabase
				Exit Sub
			End If
		End If

		Select Case CInt(Request("Shuturyoku"))
		Case P_CON_SHUTURYOKU_GOUKEI
			If not apblnFlgSummary then
				Call asErrorHTML(P_CON_ERR_TAISHOKIKAN)
				Call cfCloseDatabase
				exit sub
			end if
		End Select
	end select
	
	'----------------------------------------------
	'　帳票表示名を取得
	'----------------------------------------------
	If Not afUpdateWorkDataDisplayName() Then
		Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_SEARCH
	    '----------------------------------------------
	    '　検索条件HTML生成
	    '----------------------------------------------
        Call asCreateHtml_Jouken
    Case P_CON_PHASE_PREVIEW
	    '----------------------------------------------
	    '　レポート生成・表示処理実行
	    '----------------------------------------------
	    If Not afOpenRpt Then
		    Call asErrorHTML(apintErrCd)
		    Call cfCloseDatabase
		    Exit Sub
	    End If
    End Select
	
	'DB接続解除
	Call cfCloseDatabase
End Sub

'************************************************************************
'*  関数名　　: afGetKigyoInfo() 
'*  機能概要　: 表示対象企業情報配列の取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'************************************************************************
Function afGetDispKigyoInfo()
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xarrTempTbl()
	Dim xintTempCnt
	Const CON_COLUMN_COUNT = 5
	
On Error Resume Next
	
	afGetDispKigyoInfo = False

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     M_店舗.企業CD"
	xSql = xSql & "     , M_店舗.店舗CD "
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.決算月"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & " FROM"
	xSql = xSql & "     M_店舗"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "     M_企業"
	xSql = xSql & " ON M_企業.企業CD = M_店舗.企業CD"
    '店舗絞込み
    xSql = xSql & " INNER JOIN ("
    xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, "", apstrSelKigyoCd, apstrTenpoData)
    xSql = xSql & " ) WK_選択店舗 "
    xSql = xSql & " ON "
    xSql = xSql & "     M_店舗.企業CD = WK_選択店舗.企業CD "
    xSql = xSql & " AND M_店舗.店舗CD = WK_選択店舗.店舗CD "

    'SQL実行
    Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
    Case SQL_NG
        Call asOutputLogTxt("afGetDispKigyoInfo", "crw.asp", xSql, "")
        apintErrCd = P_CON_ERR_DATABASE_ERROR
        Exit Function
    Case SQL_DATA_NONE, SQL_DATA_DEL
        apintErrCd = P_CON_ERR_NODATA
        Exit Function
    End Select

    '取得データを企業別に分類しながら配列にセット
    apintKigyoCnt = 0
    For xIdx = 0 To (xintTempCnt - 1)
        If xIdx = 0 Then
            '初回時、データセット
            ReDim aparrKigyoTbl(CON_COLUMN_COUNT, 0)
            For xJdx = 0 To CON_COLUMN_COUNT
                aparrKigyoTbl(xJdx, 0) = xarrTempTbl(xJdx, 0)
            Next
            apintKigyoCnt = 1
        Else
            '２回目以降、企業ブレイクを監視
            If (Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx)))) Then
                '企業のブレイク時、新たな配列を確保
                ReDim Preserve aparrKigyoTbl(CON_COLUMN_COUNT, apintKigyoCnt)
                For xJdx = 0 To CON_COLUMN_COUNT
                    aparrKigyoTbl(xJdx, apintKigyoCnt) = xarrTempTbl(xJdx, xIdx)
                Next
                apintKigyoCnt = apintKigyoCnt + 1
            Else
                '同一企業の場合、店舗CDを追加
                aparrKigyoTbl(1, (apintKigyoCnt - 1)) = aparrKigyoTbl(1, (apintKigyoCnt - 1)) & "," & xarrTempTbl(1, xIdx)
            End If
        End If
    Next
	
	'正常終了
	afGetDispKigyoInfo = True
End Function

'************************************************************************
'*  関数名　　: afGetHiduke
'*  機能概要　: 対象日付・累積日付を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'************************************************************************
Function afGetHiduke()
	Dim xDateF_F		'明細対象期間FROM(日付)
	Dim xDateF_T		'明細対象期間FROM_To(日付)
	Dim xDateT_F		'明細対象期間TO_From(日付)
	Dim xDateT_T		'明細対象期間TO(日付)

On Error Resume Next
	
	afGetHiduke = False
	
	'◇ 対象期間を設定する ◇
	Select Case apintReqJyoken
		Case 1	'年度指定
			Call csChangeNendo(apstrReqDateFrom, apintLoopKessanM, apintLoopKessanD, apintLoopFlgNendo, apintLoopFlgGetudo, xDateF_F, xDateF_T)
			Call csChangeNendo(apstrReqDateTo, apintLoopKessanM, apintLoopKessanD, apintLoopFlgNendo, apintLoopFlgGetudo, xDateT_F, xDateT_T)
		Case 2	'年月度指定
			Call csGetGetudoDate(apstrReqDateFrom, apintLoopKessanD, apintLoopFlgGetudo, xDateF_F, xDateF_T)
			Call csGetGetudoDate(apstrReqDateTo, apintLoopKessanD, apintLoopFlgGetudo, xDateT_F, xDateT_T)
		Case 3	'年月日指定
			xDateF_F = apstrReqDateFrom
			xDateT_T = apstrReqDateTo
	End Select
	
	'取得日付をセット
	apstrLoopDateFrom = xDateF_F
	apstrLoopDateTo = xDateT_T
	
	'正常終了
	afGetHiduke = True
End Function

'************************************************************************
'*  関数名　　: afGetCreditData() 
'*  機能概要　: ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀの有無
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.1.26 新規作成 by 高木
'************************************************************************
Function afGetCreditData()
Dim xSql
Dim xarrTempTbl()
Dim xintTempCnt
Dim xTempTable
Dim xDateColumn
Dim xDateFrom
Dim xDateTo
	
On Error Resume Next
	
	afGetCreditData = False


	Select Case Cint(Request("hidJyoken"))
	Case 1,2	'年度,月度
		xDateColumn = "売上年月"
		xDateFrom	= Left(apstrLoopDateFrom,7)
		xDateTo		= Left(apstrLoopDateTo,7)
		xTempTable	= afGetJissekiDataSubQuery("A_月別ｸﾚｼﾞｯﾄ売上F","A3")
	Case 3		'日
		xDateColumn = "売上日"
		xDateFrom	= apstrLoopDateFrom
		xDateTo		= apstrLoopDateTo
		xTempTable	= afGetJissekiDataSubQuery("A_日別ｸﾚｼﾞｯﾄ売上F","A3")
	End Select
	
	xSql = ""
	xSql = xSql & "     " & xTempTable
	xSql = xSql & "		INNER JOIN"
	xSql = xSql & "     M_店舗"
	xSql = xSql & "		ON" 
	xSql = xSql & "			A3.企業CD = M_店舗.企業CD"
	xSql = xSql & "		AND A3.店舗CD = M_店舗.店舗CD"
    xSql = xSql & "		INNER JOIN ("
''    xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrLoopKigyoCd, apstrLoopTenpoCdCSV)
    xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrKiten, apstrSelKigyoCd, apstrTenpoData)
    xSql = xSql & "		) WK_選択店舗 "
    xSql = xSql & "		ON "
    xSql = xSql & "			M_店舗.企業CD = WK_選択店舗.企業CD "
    xSql = xSql & "		AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & " WHERE"
	xSql = xSql & "		A3." & xDateColumn & " BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
	xSql = xSql & "		AND A3.企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "		AND A3.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	
	'--- ｸﾚｼﾞｯﾄﾃﾞｰﾀ取得sql格納
	apstrCreditDataSql = xSql

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     'X'"
	xSql = xSql & " FROM"
	xSql = xSql & apstrCreditDataSql
	
    'SQL実行
    Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
    Case SQL_NG
        Call asOutputLogTxt("afGetCreditData", "crw.asp", xSql, "")
        apintErrCd = P_CON_ERR_DATABASE_ERROR
        Exit Function
    Case SQL_DATA_NONE, SQL_DATA_DEL
		apintCreditDataFlg = 0
	Case Else
	'--- SQL_SUCCESS
		apintCreditDataFlg = 1
    End Select
	
	'正常終了
	afGetCreditData = True
End Function

'************************************************************************
'*	関数名	  : afInsertWorkData 
'*	機能概要  : SQL文作成
'*	引数	  : 無し
'*	戻り値	  : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.11.7.13 新規作成 by 田坂
'*			  : Rev 12.1.26 NEC/日幸商事(No337)　対応　by　高木
'*            : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'*            : Rev 21.6.10  No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'*            : Rev 21.8.5   No.208 NEC集信売上区分取込処理拡張の件（s-1087) 値引/支払明細1が存在せず、値引/支払明細2だけ存在する場合に正しく表示されるよう対応 by 西野
'*            : Rev 21.9.8   No.283 値割引明細・支払内訳で設定のない売上区分が表示される(help-7039) by tamura
'************************************************************************
Function afInsertWorkData()
	Const CON_NEBIKI_MAX1 = 15
	Const CON_NEBIKI_MAX2 = 91
	Const CON_SHIHARAI_MAX1 = 21
	Const CON_SHIHARAI_MAX2 = 42

	Dim xSql
	Dim xIdx
	Dim xTempTable
	Dim xTempTable2
	Dim xDateColumn
	Dim xDateFrom
	Dim xDateTo

	Dim xWkSql
	Dim xintTempCnt
	Dim xPOSShiharaiDataSql		'--- POSﾃﾞｰﾀ(売上支払内訳明細)取得SQL格納用
	Dim xSubtractDataSsql		'--- 差分ﾃﾞｰﾀ取得SQL格納用
	Dim xSubtractDat()			'--- 差分ﾃﾞｰﾀ納用
	Dim xSubtractFlg			'--- POS集計とｸﾚｼﾞｯﾄ集計の差分の有無（差分 0：なし、1：あり）

	afInsertWorkData = False

	Select Case Cint(Request("hidJyoken"))
	Case 1,2	'年度,月度
		xDateColumn = "売上年月"
		xDateFrom = Left(apstrLoopDateFrom,7)
		xDateTo = Left(apstrLoopDateTo,7)
	Case 3		'日
		xDateColumn = "売上日"
		xDateFrom = apstrLoopDateFrom
		xDateTo = apstrLoopDateTo
	End Select

	xSql = ""
	xSql = xSql & " INSERT"
	xSql = xSql & " INTO SVA_値割引明細支払内訳"
	xSql = xSql & " SELECT * FROM ("
	Select Case Cint(Request("Naiyou"))
	Case P_CON_NAIYOU_NEWARIBIKI
		Select Case Cint(Request("hidJyoken"))
		Case 1,2	'年度,月度
			xTempTable = afGetJissekiDataSubQuery("A_月別値引明細F", "A")
			xTempTable2 = afGetJissekiDataSubQuery("A_月別値引明細F2", "A2")
		Case 3		'日
			xTempTable = afGetJissekiDataSubQuery("A_日別値引明細F", "A")
			xTempTable2 = afGetJissekiDataSubQuery("A_日別値引明細F2", "A2")
		End Select

		xSql = xSql & " SELECT"
        xSql = xSql & "     '" & apstrSysDate & "' 作成日時"
        xSql = xSql & "     , '" & CStr(Session("AspitId")) & "' AspitId"
		xSql = xSql & "     , KAI.企業CD"
		xSql = xSql & "     , 0 企業CDL"
		xSql = xSql & "     , '' 企業名称L"
		xSql = xSql & "     , KAI.店舗CD"
		xSql = xSql & "     , '' 店舗名称"
		xSql = xSql & "     , '' 企業名称R"
        xSql = xSql & "     , " & P_CON_NAIYOU_NEWARIBIKI & " KEYCD"
		xSql = xSql & "     , '値割引明細' KEY名称"
		Select Case Cint(Request("hidJyoken"))
		Case 1,2	'年度,月度
			'年度、年月度指定の場合、対象日From～Toも表示する
			xSql = xSql & "     , '" & apstrReqHeader & "  '"
			xSql = xSql & "       + '" & Left (apstrLoopDateFrom, 4)    & "年'"
			xSql = xSql & "       + '" & Mid  (apstrLoopDateFrom, 6, 2) & "月'"
			xSql = xSql & "       + '" & Right(apstrLoopDateFrom, 2)    & "日 ～ '"
			xSql = xSql & "       + '" & Left (apstrLoopDateTo, 4)      & "年'"
			xSql = xSql & "       + '" & Mid  (apstrLoopDateTo, 6, 2)   & "月'"
			xSql = xSql & "       + '" & Right(apstrLoopDateTo, 2)      & "日'"
		Case 3		'日
			xSql = xSql & "     , CASE KAI.店舗CD WHEN 99999 THEN '" & apstrReqHeader & "' ELSE"		
			xSql = xSql & "      '" & apstrReqHeader & "'"
			If apstrReqDateFrom = apstrReqDateTo Then
				xSql = xSql & "       + CASE ISNULL(天候,0)"
				xSql = xSql & "              WHEN 0 THEN '  天候：未入力'"
				xSql = xSql & "              WHEN 1 THEN '  天候：晴'"
				xSql = xSql & "              WHEN 2 THEN '  天候：曇'"
				xSql = xSql & "              WHEN 3 THEN '  天候：雨'"
				xSql = xSql & "              WHEN 4 THEN '  天候：雪'"
				xSql = xSql & "              ELSE '  天候：その他'"
				xSql = xSql & "          END "
			End If
			xSql = xSql & "       END "
		End Select
		xSql = xSql & "      対象期間"
		xSql = xSql & "     , KAI.区分CD コード"
		xSql = xSql & "     , CASE ISNULL(M.値引区分, M0.値引区分) "
		xSql = xSql & "         WHEN 1 THEN '割引' "
		xSql = xSql & "         WHEN 2 THEN '値引' "
		xSql = xSql & "         WHEN 3 THEN '販促券' "
		xSql = xSql & "         ELSE '値引' "
		xSql = xSql & "         END 区分名"
		xSql = xSql & "     , ISNULL(M.項目名, ISNULL(M0.項目名,'')) 名称"
		xSql = xSql & "     , SUM(KAI.値引回数) 回数"
		xSql = xSql & "     , SUM(KIN.値引金額) 金額"
		xSql = xSql & " FROM"
		xSql = xSql & "     ( "
		xSql = xSql & "         SELECT"
		xSql = xSql & "             区分CD"
		xSql = xSql & "             , ISNULL(A.企業CD,A2.企業CD) AS 企業CD"
		xSql = xSql & "             , ISNULL(A.店舗CD,A2.店舗CD) AS 店舗CD"
		xSql = xSql & "             , ISNULL(A." & xDateColumn & ",A2." & xDateColumn & ") AS " & xDateColumn
		xSql = xSql & "             , 値引回数 "
		xSql = xSql & "                 FROM"    
        Select Case Cint(Request("hidJyoken"))
        Case 1,2	'年度,月度
    	xSql = xSql & "                      (SELECT DISTINCT M_店舗.企業CD,M_店舗.店舗CD,Left(年月日,7) AS " & xDateColumn & " FROM Z_年月日 WITH(NOLOCK)"
        xSql = xSql & "                        CROSS JOIN M_店舗 WITH(NOLOCK) "
        xSql = xSql & "                        WHERE M_店舗.企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
        xSql = xSql & "                          AND Left(年月日,7) BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"    
        Case 3		'日
		xSql = xSql & "                      (SELECT M_店舗.企業CD,M_店舗.店舗CD,年月日 AS " & xDateColumn & " FROM Z_年月日 WITH(NOLOCK)"
        xSql = xSql & "                        CROSS JOIN M_店舗 WITH(NOLOCK) "
        xSql = xSql & "                        WHERE M_店舗.企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
      	xSql = xSql & "                          AND 年月日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
        End Select
        xSql = xSql & "                       )期間TMP "  
        xSql = xSql & "                        LEFT JOIN (SELECT * FROM " & xTempTable & " WHERE 企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
        xSql = xSql & "                                      AND " & xDateColumn & " BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "') A "
        xSql = xSql & "                               ON 期間TMP.企業CD = A.企業CD "
        xSql = xSql & "                              AND 期間TMP.店舗CD = A.店舗CD "
        xSql = xSql & "                              AND 期間TMP." &  xDateColumn & "= A." &  xDateColumn 
        xSql = xSql & "                        LEFT JOIN (SELECT * FROM " & xTempTable2 & " WHERE 企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
        xSql = xSql & "                                      AND " & xDateColumn & " BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "') A2"
        xSql = xSql & "                               ON 期間TMP.企業CD = A2.企業CD "
        xSql = xSql & "                              AND 期間TMP.店舗CD = A2.店舗CD "
        xSql = xSql & "                              AND 期間TMP." &  xDateColumn & "= A2." &  xDateColumn 
		xSql = xSql & "             CROSS APPLY"
		xSql = xSql & "               (VALUES  (0  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.単品値引回数, 0)),"
		xSql = xSql & "                        (1  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引1回数, 0)),"
		xSql = xSql & "                        (2  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引2回数, 0)),"
		xSql = xSql & "                        (3  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引3回数, 0)),"
		xSql = xSql & "                        (4  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引4回数, 0)),"
		xSql = xSql & "                        (5  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引5回数, 0)),"
		xSql = xSql & "                        (6  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引6回数, 0)),"
		xSql = xSql & "                        (7  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引7回数, 0)),"
		xSql = xSql & "                        (8  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引8回数, 0)),"
		xSql = xSql & "                        (9  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引9回数, 0)),"
		xSql = xSql & "                        (10 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引10回数, 0)),"
		xSql = xSql & "                        (11 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引11回数, 0)),"
		xSql = xSql & "                        (12 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引12回数, 0)),"
		xSql = xSql & "                        (13 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引13回数, 0)),"
		xSql = xSql & "                        (14 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引14回数, 0)),"
		xSql = xSql & "                        (15 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引15回数, 0)),"
		xSql = xSql & "                        (16 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引16回数, 0)),"
		xSql = xSql & "                        (17 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引17回数, 0)),"
		xSql = xSql & "                        (18 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引18回数, 0)),"
		xSql = xSql & "                        (19 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引19回数, 0)),"
		xSql = xSql & "                        (20 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引20回数, 0)),"
		xSql = xSql & "                        (21 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引21回数, 0)),"
		xSql = xSql & "                        (22 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引22回数, 0)),"
		xSql = xSql & "                        (23 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引23回数, 0)),"
		xSql = xSql & "                        (24 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引24回数, 0)),"
		xSql = xSql & "                        (25 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引25回数, 0)),"
		xSql = xSql & "                        (26 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引26回数, 0)),"
		xSql = xSql & "                        (27 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引27回数, 0)),"
		xSql = xSql & "                        (28 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引28回数, 0)),"
		xSql = xSql & "                        (29 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引29回数, 0)),"
		xSql = xSql & "                        (30 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引30回数, 0)),"
		xSql = xSql & "                        (31 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引31回数, 0)),"
		xSql = xSql & "                        (32 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引32回数, 0)),"
		xSql = xSql & "                        (33 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引33回数, 0)),"
		xSql = xSql & "                        (34 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引34回数, 0)),"
		xSql = xSql & "                        (35 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引35回数, 0)),"
		xSql = xSql & "                        (36 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引36回数, 0)),"
		xSql = xSql & "                        (37 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引37回数, 0)),"
		xSql = xSql & "                        (38 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引38回数, 0)),"
		xSql = xSql & "                        (39 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引39回数, 0)),"
		xSql = xSql & "                        (40 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引40回数, 0)),"
		xSql = xSql & "                        (41 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引41回数, 0)),"
		xSql = xSql & "                        (42 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引42回数, 0)),"
		xSql = xSql & "                        (43 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引43回数, 0)),"
		xSql = xSql & "                        (44 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引44回数, 0)),"
		xSql = xSql & "                        (45 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引45回数, 0)),"
		xSql = xSql & "                        (46 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引46回数, 0)),"
		xSql = xSql & "                        (47 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引47回数, 0)),"
		xSql = xSql & "                        (48 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引48回数, 0)),"
		xSql = xSql & "                        (49 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引49回数, 0)),"
		xSql = xSql & "                        (50 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引50回数, 0)),"
		xSql = xSql & "                        (51 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引51回数, 0)),"
		xSql = xSql & "                        (52 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引52回数, 0)),"
		xSql = xSql & "                        (53 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引53回数, 0)),"
		xSql = xSql & "                        (54 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引54回数, 0)),"
		xSql = xSql & "                        (55 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引55回数, 0)),"
		xSql = xSql & "                        (56 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引56回数, 0)),"
		xSql = xSql & "                        (57 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引57回数, 0)),"
		xSql = xSql & "                        (58 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引58回数, 0)),"
		xSql = xSql & "                        (59 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引59回数, 0)),"
		xSql = xSql & "                        (60 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引60回数, 0)),"
		xSql = xSql & "                        (61 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引61回数, 0)),"
		xSql = xSql & "                        (62 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引62回数, 0)),"
		xSql = xSql & "                        (63 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引63回数, 0)),"
		xSql = xSql & "                        (64 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引64回数, 0)),"
		xSql = xSql & "                        (65 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引65回数, 0)),"
		xSql = xSql & "                        (66 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引66回数, 0)),"
		xSql = xSql & "                        (67 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引67回数, 0)),"
		xSql = xSql & "                        (68 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引68回数, 0)),"
		xSql = xSql & "                        (69 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引69回数, 0)),"
		xSql = xSql & "                        (70 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引70回数, 0)),"
		xSql = xSql & "                        (71 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引71回数, 0)),"
		xSql = xSql & "                        (72 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引72回数, 0)),"
		xSql = xSql & "                        (73 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引73回数, 0)),"
		xSql = xSql & "                        (74 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引74回数, 0)),"
		xSql = xSql & "                        (75 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引75回数, 0)),"
		xSql = xSql & "                        (76 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引76回数, 0)),"
		xSql = xSql & "                        (77 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引77回数, 0)),"
		xSql = xSql & "                        (78 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引78回数, 0)),"
		xSql = xSql & "                        (79 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引79回数, 0)),"
		xSql = xSql & "                        (80 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引80回数, 0)),"
		xSql = xSql & "                        (81 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引81回数, 0)),"
		xSql = xSql & "                        (82 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引82回数, 0)),"
		xSql = xSql & "                        (83 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引83回数, 0)),"
		xSql = xSql & "                        (84 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引84回数, 0)),"
		xSql = xSql & "                        (85 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引85回数, 0)),"
		xSql = xSql & "                        (86 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引86回数, 0)),"
		xSql = xSql & "                        (87 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引87回数, 0)),"
		xSql = xSql & "                        (88 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引88回数, 0)),"
		xSql = xSql & "                        (89 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引89回数, 0)),"
		xSql = xSql & "                        (90 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引90回数, 0)),"
		xSql = xSql & "                        (91 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引91回数, 0)) "
		xSql = xSql & "              ) v(区分CD"
		xSql = xSql & "                 ,企業CD"
		xSql = xSql & "                 ,店舗CD"
		xSql = xSql & "                 ," & xDateColumn
		xSql = xSql & "                 ,値引回数)"
		xSql = xSql & "     ) KAI "
		xSql = xSql & "     INNER JOIN ( "
		xSql = xSql & "         SELECT"
		xSql = xSql & "             区分CD"
		xSql = xSql & "             , ISNULL(A.企業CD,A2.企業CD) AS 企業CD"
		xSql = xSql & "             , ISNULL(A.店舗CD,A2.店舗CD) AS 店舗CD"
		xSql = xSql & "             , ISNULL(A." & xDateColumn & ",A2." & xDateColumn & ") AS " & xDateColumn
		xSql = xSql & "             , 値引金額 "
		xSql = xSql & "                 FROM"
        Select Case Cint(Request("hidJyoken"))
        Case 1,2	'年度,月度
    	xSql = xSql & "                      (SELECT DISTINCT M_店舗.企業CD,M_店舗.店舗CD,Left(年月日,7) AS " & xDateColumn & " FROM Z_年月日 WITH(NOLOCK)"
        xSql = xSql & "                        CROSS JOIN M_店舗 WITH(NOLOCK) "
        xSql = xSql & "                        WHERE M_店舗.企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
        xSql = xSql & "                          AND Left(年月日,7) BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"    
        Case 3		'日
		xSql = xSql & "                      (SELECT M_店舗.企業CD,M_店舗.店舗CD,年月日 AS " & xDateColumn & " FROM Z_年月日 WITH(NOLOCK)"
        xSql = xSql & "                        CROSS JOIN M_店舗 WITH(NOLOCK) "
        xSql = xSql & "                        WHERE M_店舗.企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
      	xSql = xSql & "                          AND 年月日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
        End Select
        xSql = xSql & "                       )期間TMP "  
        xSql = xSql & "                        LEFT JOIN (SELECT * FROM " & xTempTable & " WHERE 企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
        xSql = xSql & "                                      AND " & xDateColumn & " BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "') A "
        xSql = xSql & "                               ON 期間TMP.企業CD = A.企業CD "
        xSql = xSql & "                              AND 期間TMP.店舗CD = A.店舗CD "
        xSql = xSql & "                              AND 期間TMP." &  xDateColumn & "= A." &  xDateColumn 
        xSql = xSql & "                        LEFT JOIN (SELECT * FROM " & xTempTable2 & " WHERE 企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
        xSql = xSql & "                                      AND " & xDateColumn & " BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "') A2"
        xSql = xSql & "                               ON 期間TMP.企業CD = A2.企業CD "
        xSql = xSql & "                              AND 期間TMP.店舗CD = A2.店舗CD "
        xSql = xSql & "                              AND 期間TMP." &  xDateColumn & "= A2." &  xDateColumn 
		xSql = xSql & "             CROSS APPLY"
		xSql = xSql & "               (VALUES  (0  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.単品値引金額, 0)),"
		xSql = xSql & "                        (1  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引1金額, 0)),"
		xSql = xSql & "                        (2  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引2金額, 0)),"
		xSql = xSql & "                        (3  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引3金額, 0)),"
		xSql = xSql & "                        (4  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引4金額, 0)),"
		xSql = xSql & "                        (5  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引5金額, 0)),"
		xSql = xSql & "                        (6  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引6金額, 0)),"
		xSql = xSql & "                        (7  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引7金額, 0)),"
		xSql = xSql & "                        (8  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引8金額, 0)),"
		xSql = xSql & "                        (9  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引9金額, 0)),"
		xSql = xSql & "                        (10 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引10金額, 0)),"
		xSql = xSql & "                        (11 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引11金額, 0)),"
		xSql = xSql & "                        (12 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引12金額, 0)),"
		xSql = xSql & "                        (13 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引13金額, 0)),"
		xSql = xSql & "                        (14 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引14金額, 0)),"
		xSql = xSql & "                        (15 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.値引15金額, 0)),"
		xSql = xSql & "                        (16 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引16金額, 0)),"
		xSql = xSql & "                        (17 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引17金額, 0)),"
		xSql = xSql & "                        (18 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引18金額, 0)),"
		xSql = xSql & "                        (19 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引19金額, 0)),"
		xSql = xSql & "                        (20 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引20金額, 0)),"
		xSql = xSql & "                        (21 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引21金額, 0)),"
		xSql = xSql & "                        (22 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引22金額, 0)),"
		xSql = xSql & "                        (23 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引23金額, 0)),"
		xSql = xSql & "                        (24 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引24金額, 0)),"
		xSql = xSql & "                        (25 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引25金額, 0)),"
		xSql = xSql & "                        (26 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引26金額, 0)),"
		xSql = xSql & "                        (27 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引27金額, 0)),"
		xSql = xSql & "                        (28 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引28金額, 0)),"
		xSql = xSql & "                        (29 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引29金額, 0)),"
		xSql = xSql & "                        (30 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引30金額, 0)),"
		xSql = xSql & "                        (31 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引31金額, 0)),"
		xSql = xSql & "                        (32 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引32金額, 0)),"
		xSql = xSql & "                        (33 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引33金額, 0)),"
		xSql = xSql & "                        (34 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引34金額, 0)),"
		xSql = xSql & "                        (35 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引35金額, 0)),"
		xSql = xSql & "                        (36 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引36金額, 0)),"
		xSql = xSql & "                        (37 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引37金額, 0)),"
		xSql = xSql & "                        (38 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引38金額, 0)),"
		xSql = xSql & "                        (39 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引39金額, 0)),"
		xSql = xSql & "                        (40 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引40金額, 0)),"
		xSql = xSql & "                        (41 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引41金額, 0)),"
		xSql = xSql & "                        (42 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引42金額, 0)),"
		xSql = xSql & "                        (43 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引43金額, 0)),"
		xSql = xSql & "                        (44 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引44金額, 0)),"
		xSql = xSql & "                        (45 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引45金額, 0)),"
		xSql = xSql & "                        (46 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引46金額, 0)),"
		xSql = xSql & "                        (47 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引47金額, 0)),"
		xSql = xSql & "                        (48 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引48金額, 0)),"
		xSql = xSql & "                        (49 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引49金額, 0)),"
		xSql = xSql & "                        (50 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引50金額, 0)),"
		xSql = xSql & "                        (51 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引51金額, 0)),"
		xSql = xSql & "                        (52 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引52金額, 0)),"
		xSql = xSql & "                        (53 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引53金額, 0)),"
		xSql = xSql & "                        (54 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引54金額, 0)),"
		xSql = xSql & "                        (55 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引55金額, 0)),"
		xSql = xSql & "                        (56 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引56金額, 0)),"
		xSql = xSql & "                        (57 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引57金額, 0)),"
		xSql = xSql & "                        (58 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引58金額, 0)),"
		xSql = xSql & "                        (59 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引59金額, 0)),"
		xSql = xSql & "                        (60 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引60金額, 0)),"
		xSql = xSql & "                        (61 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引61金額, 0)),"
		xSql = xSql & "                        (62 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引62金額, 0)),"
		xSql = xSql & "                        (63 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引63金額, 0)),"
		xSql = xSql & "                        (64 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引64金額, 0)),"
		xSql = xSql & "                        (65 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引65金額, 0)),"
		xSql = xSql & "                        (66 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引66金額, 0)),"
		xSql = xSql & "                        (67 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引67金額, 0)),"
		xSql = xSql & "                        (68 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引68金額, 0)),"
		xSql = xSql & "                        (69 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引69金額, 0)),"
		xSql = xSql & "                        (70 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引70金額, 0)),"
		xSql = xSql & "                        (71 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引71金額, 0)),"
		xSql = xSql & "                        (72 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引72金額, 0)),"
		xSql = xSql & "                        (73 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引73金額, 0)),"
		xSql = xSql & "                        (74 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引74金額, 0)),"
		xSql = xSql & "                        (75 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引75金額, 0)),"
		xSql = xSql & "                        (76 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引76金額, 0)),"
		xSql = xSql & "                        (77 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引77金額, 0)),"
		xSql = xSql & "                        (78 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引78金額, 0)),"
		xSql = xSql & "                        (79 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引79金額, 0)),"
		xSql = xSql & "                        (80 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引80金額, 0)),"
		xSql = xSql & "                        (81 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引81金額, 0)),"
		xSql = xSql & "                        (82 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引82金額, 0)),"
		xSql = xSql & "                        (83 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引83金額, 0)),"
		xSql = xSql & "                        (84 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引84金額, 0)),"
		xSql = xSql & "                        (85 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引85金額, 0)),"
		xSql = xSql & "                        (86 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引86金額, 0)),"
		xSql = xSql & "                        (87 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引87金額, 0)),"
		xSql = xSql & "                        (88 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引88金額, 0)),"
		xSql = xSql & "                        (89 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引89金額, 0)),"
		xSql = xSql & "                        (90 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引90金額, 0)),"
		xSql = xSql & "                        (91 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.値引91金額, 0)) "
		xSql = xSql & "              ) v(区分CD"
		xSql = xSql & "                 ,企業CD"
		xSql = xSql & "                 ,店舗CD"
		xSql = xSql & "                 ," & xDateColumn
		xSql = xSql & "                 ,値引金額)"
		xSql = xSql & "     ) KIN "
		xSql = xSql & "         ON KAI.区分CD = KIN.区分CD "
		xSql = xSql & "         AND KAI.企業CD = KIN.企業CD "
		xSql = xSql & "         AND KAI.店舗CD = KIN.店舗CD "
		xSql = xSql & "         AND KAI." & xDateColumn & " = KIN." & xDateColumn
		xSql = xSql & "     LEFT JOIN ( "
		xSql = xSql & "         SELECT"
		xSql = xSql & "             M.企業CD"
		xSql = xSql & "             , M.店舗CD"
		xSql = xSql & "             , M.値引区分CD"
		xSql = xSql & "             , M.値引区分"
		xSql = xSql & "             , M.項目名 "
		xSql = xSql & "         FROM"
		xSql = xSql & "             M_値引区分 M "
		xSql = xSql & "         UNION "
		xSql = xSql & "         SELECT"
		xSql = xSql & "             M.企業CD"
		xSql = xSql & "             , M.店舗CD"
		xSql = xSql & "             , M.値引区分CD"
		xSql = xSql & "             , M.値引区分"
		xSql = xSql & "             , M.項目名 "
		xSql = xSql & "         FROM"
		xSql = xSql & "             M_値引区分2 M"
		xSql = xSql & "     ) M "
		xSql = xSql & "         ON KAI.企業CD = M.企業CD "
		xSql = xSql & "         AND KAI.店舗CD = M.店舗CD "
		xSql = xSql & "         AND KAI.区分CD = M.値引区分CD "
		xSql = xSql & "     LEFT JOIN ( "
		xSql = xSql & "         SELECT"
		xSql = xSql & "             M.企業CD"
		xSql = xSql & "             , M.店舗CD"
		xSql = xSql & "             , M.値引区分CD"
		xSql = xSql & "             , M.値引区分"
		xSql = xSql & "             , M.項目名 "
		xSql = xSql & "         FROM"
		xSql = xSql & "             M_値引区分 M "
		xSql = xSql & "         WHERE"
		xSql = xSql & "             M.店舗CD = 0 "
		xSql = xSql & "         UNION "
		xSql = xSql & "         SELECT"
		xSql = xSql & "             M.企業CD"
		xSql = xSql & "             , M.店舗CD"
		xSql = xSql & "             , M.値引区分CD"
		xSql = xSql & "             , M.値引区分"
		xSql = xSql & "             , M.項目名 "
		xSql = xSql & "         FROM"
		xSql = xSql & "             M_値引区分2 M "
		xSql = xSql & "         WHERE"
		xSql = xSql & "             M.店舗CD = 0"
		xSql = xSql & "     ) M0 "
		xSql = xSql & "         ON KAI.企業CD = M0.企業CD "
		xSql = xSql & "         AND KAI.区分CD = M0.値引区分CD "
		xSql = xSql & "         AND NOT EXISTS( "
		xSql = xSql & "             SELECT"
		xSql = xSql & "                 M.企業CD"
		xSql = xSql & "                 , M.店舗CD"
		xSql = xSql & "                 , M.値引区分CD"
		xSql = xSql & "                 , M.値引区分"
		xSql = xSql & "                 , M.項目名 "
		xSql = xSql & "             FROM"
		xSql = xSql & "                 M_値引区分 M "
		xSql = xSql & "             WHERE"
		xSql = xSql & "                 M.企業CD = KAI.企業CD "
		xSql = xSql & "                 AND M.店舗CD = KAI.店舗CD "
		xSql = xSql & "             UNION "
		xSql = xSql & "             SELECT"
		xSql = xSql & "                 M.企業CD"
		xSql = xSql & "                 , M.店舗CD"
		xSql = xSql & "                 , M.値引区分CD"
		xSql = xSql & "                 , M.値引区分"
		xSql = xSql & "                 , M.項目名 "
		xSql = xSql & "             FROM"
		xSql = xSql & "                 M_値引区分2 M "
		xSql = xSql & "             WHERE"
		xSql = xSql & "                 M.企業CD = KAI.企業CD "
		xSql = xSql & "                 AND M.店舗CD = KAI.店舗CD"
		xSql = xSql & "         ) "
		Select Case Cint(Request("hidJyoken"))
		Case 3		'日
			If apstrReqDateFrom = apstrReqDateTo Then
				xSql = xSql & "     LEFT JOIN A_日別売上F AA "
				xSql = xSql & "         ON KAI.企業CD = AA.企業CD "
				xSql = xSql & "         AND KAI.店舗CD = AA.店舗CD "
				xSql = xSql & "         AND KAI.売上日 = AA.売上日 "
			End If
		End Select
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "             KAI.企業CD"
		xSql = xSql & "             , KAI.店舗CD"
		xSql = xSql & "             , KAI.区分CD"
		xSql = xSql & "             , M.値引区分"
		xSql = xSql & "             , M0.値引区分"
		xSql = xSql & "             , M.項目名"
		xSql = xSql & "             , M0.項目名"
		Select Case Cint(Request("hidJyoken"))
		Case 3		'日
			If apstrReqDateFrom = apstrReqDateTo Then
				xSql = xSql & "             , AA.天候"
			End If
		End Select
		
		xSql = xSql & " ) WK_TABLE"
		xSql = xSql & " WHERE "
		xSql = xSql & " 0 < WK_TABLE.回数"
		xSql = xSql & " OR 0 < WK_TABLE.金額"
		
	Case P_CON_NAIYOU_SIHARAI
	
'--- ▼ (Rev 12.1.26)
		Select Case Cint(Request("hidJyoken"))
		Case 1,2	'年度,月度
			xTempTable = afGetJissekiDataSubQuery("A_月別売上支払明細F","A")
			xTempTable2 = afGetJissekiDataSubQuery("A_月別売上支払明細F2","A2")
		Case 3		'日
			xTempTable = afGetJissekiDataSubQuery("A_日別売上支払明細F","A")
			xTempTable2 = afGetJissekiDataSubQuery("A_日別売上支払明細F2","A2")
		End Select


		xWkSql = xWkSql & "         SELECT"
		xWkSql = xWkSql & "               区分CD"
		xWkSql = xWkSql & "             , ISNULL(A.企業CD,A2.企業CD) AS 企業CD"
		xWkSql = xWkSql & "             , ISNULL(A.店舗CD,A2.店舗CD) AS 店舗CD"
		xWkSql = xWkSql & "             , ISNULL(A." & xDateColumn & ",A2." & xDateColumn & ") AS " & xDateColumn
		xWkSql = xWkSql & "             , 計回数 "
     	xWkSql = xWkSql & "                 FROM "
		Select Case Cint(Request("hidJyoken"))
        Case 1,2	'年度,月度
    	xWkSql = xWkSql & "                      (SELECT DISTINCT M_店舗.企業CD,M_店舗.店舗CD,Left(年月日,7) AS " & xDateColumn & " FROM Z_年月日 WITH(NOLOCK)"
        xWkSql = xWkSql & "                        CROSS JOIN M_店舗 WITH(NOLOCK) "
        xWkSql = xWkSql & "                        WHERE M_店舗.企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
        xWkSql = xWkSql & "                          AND Left(年月日,7) BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"    
        Case 3		'日
		xWkSql = xWkSql & "                      (SELECT M_店舗.企業CD,M_店舗.店舗CD,年月日 AS " & xDateColumn & " FROM Z_年月日 WITH(NOLOCK)"
        xWkSql = xWkSql & "                        CROSS JOIN M_店舗 WITH(NOLOCK) "
        xWkSql = xWkSql & "                        WHERE M_店舗.企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
      	xWkSql = xWkSql & "                          AND 年月日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
        End Select
        xWkSql = xWkSql & "                       )期間TMP "  
        xWkSql = xWkSql & "                        LEFT JOIN (SELECT * FROM " & xTempTable & " WHERE 企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
        xWkSql = xWkSql & "                                      AND " & xDateColumn & " BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "') A "
        xWkSql = xWkSql & "                               ON 期間TMP.企業CD = A.企業CD "
        xWkSql = xWkSql & "                              AND 期間TMP.店舗CD = A.店舗CD "
        xWkSql = xWkSql & "                              AND 期間TMP." &  xDateColumn & "= A." &  xDateColumn 
        xWkSql = xWkSql & "                        LEFT JOIN (SELECT * FROM " & xTempTable2 & " WHERE 企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
        xWkSql = xWkSql & "                                      AND " & xDateColumn & " BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "') A2"
        xWkSql = xWkSql & "                               ON 期間TMP.企業CD = A2.企業CD "
        xWkSql = xWkSql & "                              AND 期間TMP.店舗CD = A2.店舗CD "
        xWkSql = xWkSql & "                              AND 期間TMP." &  xDateColumn & "= A2." &  xDateColumn 

		xWkSql = xWkSql & "             CROSS APPLY"
		xWkSql = xWkSql & "               (VALUES  (0  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計0回数, 0)),"
		xWkSql = xWkSql & "                        (1  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計1回数, 0)),"
		xWkSql = xWkSql & "                        (2  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計2回数, 0)),"
		xWkSql = xWkSql & "                        (3  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計3回数, 0)),"
		xWkSql = xWkSql & "                        (4  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計4回数, 0)),"
		xWkSql = xWkSql & "                        (5  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計5回数, 0)),"
		xWkSql = xWkSql & "                        (6  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計6回数, 0)),"
		xWkSql = xWkSql & "                        (7  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計7回数, 0)),"
		xWkSql = xWkSql & "                        (8  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計8回数, 0)),"
		xWkSql = xWkSql & "                        (9  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計9回数, 0)),"
		xWkSql = xWkSql & "                        (10 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計10回数, 0)),"
		xWkSql = xWkSql & "                        (11 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計11回数, 0)),"
		xWkSql = xWkSql & "                        (12 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計12回数, 0)),"
		xWkSql = xWkSql & "                        (13 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計13回数, 0)),"
		xWkSql = xWkSql & "                        (14 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計14回数, 0)),"
		xWkSql = xWkSql & "                        (15 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計15回数, 0)),"
		xWkSql = xWkSql & "                        (16 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計16回数, 0)),"
		xWkSql = xWkSql & "                        (17 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計17回数, 0)),"
		xWkSql = xWkSql & "                        (18 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計18回数, 0)),"
		xWkSql = xWkSql & "                        (19 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計19回数, 0)),"
		xWkSql = xWkSql & "                        (20 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計20回数, 0)),"
		xWkSql = xWkSql & "                        (21 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計21回数, 0)),"
		xWkSql = xWkSql & "                        (22 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計22回数, 0)),"
		xWkSql = xWkSql & "                        (23 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計23回数, 0)),"
		xWkSql = xWkSql & "                        (24 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計24回数, 0)),"
		xWkSql = xWkSql & "                        (25 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計25回数, 0)),"
		xWkSql = xWkSql & "                        (26 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計26回数, 0)),"
		xWkSql = xWkSql & "                        (27 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計27回数, 0)),"
		xWkSql = xWkSql & "                        (28 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計28回数, 0)),"
		xWkSql = xWkSql & "                        (29 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計29回数, 0)),"
		xWkSql = xWkSql & "                        (30 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計30回数, 0)),"
		xWkSql = xWkSql & "                        (31 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計31回数, 0)),"
		xWkSql = xWkSql & "                        (32 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計32回数, 0)),"
		xWkSql = xWkSql & "                        (33 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計33回数, 0)),"
		xWkSql = xWkSql & "                        (34 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計34回数, 0)),"
		xWkSql = xWkSql & "                        (35 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計35回数, 0)),"
		xWkSql = xWkSql & "                        (36 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計36回数, 0)),"
		xWkSql = xWkSql & "                        (37 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計37回数, 0)),"
		xWkSql = xWkSql & "                        (38 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計38回数, 0)),"
		xWkSql = xWkSql & "                        (39 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計39回数, 0)),"
		xWkSql = xWkSql & "                        (40 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計40回数, 0)),"
		xWkSql = xWkSql & "                        (41 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計41回数, 0)),"
		xWkSql = xWkSql & "                        (42 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計42回数, 0)),"
		xWkSql = xWkSql & "                        (43 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計43回数, 0)),"
		xWkSql = xWkSql & "                        (44 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計44回数, 0)),"
		xWkSql = xWkSql & "                        (45 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計45回数, 0)),"
		xWkSql = xWkSql & "                        (46 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計46回数, 0)),"
		xWkSql = xWkSql & "                        (47 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計47回数, 0)),"
		xWkSql = xWkSql & "                        (48 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計48回数, 0)),"
		xWkSql = xWkSql & "                        (49 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計49回数, 0)),"
		xWkSql = xWkSql & "                        (50 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計50回数, 0)),"
		xWkSql = xWkSql & "                        (51 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計51回数, 0)),"
		xWkSql = xWkSql & "                        (52 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計52回数, 0)),"
		xWkSql = xWkSql & "                        (53 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計53回数, 0)),"
		xWkSql = xWkSql & "                        (54 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計54回数, 0)),"
		xWkSql = xWkSql & "                        (55 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計55回数, 0)),"
		xWkSql = xWkSql & "                        (56 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計56回数, 0)),"
		xWkSql = xWkSql & "                        (57 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計57回数, 0)),"
		xWkSql = xWkSql & "                        (58 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計58回数, 0)),"
		xWkSql = xWkSql & "                        (59 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計59回数, 0)),"
		xWkSql = xWkSql & "                        (60 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計60回数, 0)),"
		xWkSql = xWkSql & "                        (61 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計61回数, 0)),"
		xWkSql = xWkSql & "                        (62 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計62回数, 0)),"
		xWkSql = xWkSql & "                        (63 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計63回数, 0)),"
		xWkSql = xWkSql & "                        (64 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計64回数, 0)),"
		xWkSql = xWkSql & "                        (65 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計65回数, 0)),"
		xWkSql = xWkSql & "                        (66 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計66回数, 0)),"
		xWkSql = xWkSql & "                        (67 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計67回数, 0)),"
		xWkSql = xWkSql & "                        (68 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計68回数, 0)),"
		xWkSql = xWkSql & "                        (69 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計69回数, 0)),"
		xWkSql = xWkSql & "                        (70 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計70回数, 0)),"
		xWkSql = xWkSql & "                        (71 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計71回数, 0)),"
		xWkSql = xWkSql & "                        (72 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計72回数, 0)),"
		xWkSql = xWkSql & "                        (73 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計73回数, 0)),"
		xWkSql = xWkSql & "                        (74 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計74回数, 0)),"
		xWkSql = xWkSql & "                        (75 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計75回数, 0)),"
		xWkSql = xWkSql & "                        (76 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計76回数, 0)),"
		xWkSql = xWkSql & "                        (77 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計77回数, 0)),"
		xWkSql = xWkSql & "                        (78 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計78回数, 0)),"
		xWkSql = xWkSql & "                        (79 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計79回数, 0)),"
		xWkSql = xWkSql & "                        (80 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計80回数, 0)),"
		xWkSql = xWkSql & "                        (81 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計81回数, 0)),"
		xWkSql = xWkSql & "                        (82 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計82回数, 0)),"
		xWkSql = xWkSql & "                        (83 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計83回数, 0)),"
		xWkSql = xWkSql & "                        (84 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計84回数, 0)),"
		xWkSql = xWkSql & "                        (85 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計85回数, 0)),"
		xWkSql = xWkSql & "                        (86 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計86回数, 0)),"
		xWkSql = xWkSql & "                        (87 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計87回数, 0)),"
		xWkSql = xWkSql & "                        (88 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計88回数, 0)),"
		xWkSql = xWkSql & "                        (89 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計89回数, 0)),"
		xWkSql = xWkSql & "                        (90 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計90回数, 0)),"
		xWkSql = xWkSql & "                        (91 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計91回数, 0)),"
		xWkSql = xWkSql & "                        (92 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計92回数, 0)),"
		xWkSql = xWkSql & "                        (93 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計93回数, 0)),"
		xWkSql = xWkSql & "                        (94 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計94回数, 0)),"
		xWkSql = xWkSql & "                        (95 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計95回数, 0)),"
		xWkSql = xWkSql & "                        (96 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計96回数, 0)),"
		xWkSql = xWkSql & "                        (97 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計97回数, 0)),"
		xWkSql = xWkSql & "                        (98 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計98回数, 0)),"
		xWkSql = xWkSql & "                        (99 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計99回数, 0)) "
		xWkSql = xWkSql & "              ) v(区分CD"
		xWkSql = xWkSql & "                 ,企業CD"
		xWkSql = xWkSql & "                 ,店舗CD"
		xWkSql = xWkSql & "                 ," & xDateColumn
		xWkSql = xWkSql & "                 ,計回数)"
		xWkSql = xWkSql & "     ) KAI "
		xWkSql = xWkSql & "     INNER JOIN ( "
		xWkSql = xWkSql & "         SELECT"
		xWkSql = xWkSql & "               区分CD"
		xWkSql = xWkSql & "             , ISNULL(A.企業CD,A2.企業CD) AS 企業CD"
		xWkSql = xWkSql & "             , ISNULL(A.店舗CD,A2.店舗CD) AS 店舗CD"
		xWkSql = xWkSql & "             , ISNULL(A." & xDateColumn & ",A2." & xDateColumn & ") AS " & xDateColumn
		xWkSql = xWkSql & "             , 計金額 "
      	xWkSql = xWkSql & "                 FROM "
		Select Case Cint(Request("hidJyoken"))
        Case 1,2	'年度,月度
		xWkSql = xWkSql & "                      (SELECT DISTINCT M_店舗.企業CD,M_店舗.店舗CD,Left(年月日,7) AS " & xDateColumn & " FROM Z_年月日 WITH(NOLOCK)"
        xWkSql = xWkSql & "                        CROSS JOIN M_店舗 WITH(NOLOCK) "
        xWkSql = xWkSql & "                        WHERE M_店舗.企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
        xWkSql = xWkSql & "                          AND Left(年月日,7) BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"    
        Case 3		'日
    	xWkSql = xWkSql & "                      (SELECT M_店舗.企業CD,M_店舗.店舗CD,年月日 AS " & xDateColumn & " FROM Z_年月日 WITH(NOLOCK)"
        xWkSql = xWkSql & "                        CROSS JOIN M_店舗 WITH(NOLOCK) "
        xWkSql = xWkSql & "                        WHERE M_店舗.企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
        xWkSql = xWkSql & "                          AND 年月日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "'"
        End Select
        xWkSql = xWkSql & "                       )期間TMP "  
        xWkSql = xWkSql & "                        LEFT JOIN (SELECT * FROM " & xTempTable & " WHERE 企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
        xWkSql = xWkSql & "                                      AND " & xDateColumn & " BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "') A "
        xWkSql = xWkSql & "                               ON 期間TMP.企業CD = A.企業CD "
        xWkSql = xWkSql & "                              AND 期間TMP.店舗CD = A.店舗CD "
        xWkSql = xWkSql & "                              AND 期間TMP." &  xDateColumn & "= A." &  xDateColumn 
        xWkSql = xWkSql & "                        LEFT JOIN (SELECT * FROM " & xTempTable2 & " WHERE 企業CD=" & apstrLoopKigyoCd & " AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
        xWkSql = xWkSql & "                                      AND " & xDateColumn & " BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "') A2"
        xWkSql = xWkSql & "                               ON 期間TMP.企業CD = A2.企業CD "
        xWkSql = xWkSql & "                              AND 期間TMP.店舗CD = A2.店舗CD "
        xWkSql = xWkSql & "                              AND 期間TMP." &  xDateColumn & "= A2." &  xDateColumn                               
		xWkSql = xWkSql & "             CROSS APPLY"
		xWkSql = xWkSql & "               (VALUES  (0  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計0金額, 0)),"
		xWkSql = xWkSql & "                        (1  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計1金額, 0)),"
		xWkSql = xWkSql & "                        (2  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計2金額, 0)),"
		xWkSql = xWkSql & "                        (3  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計3金額, 0)),"
		xWkSql = xWkSql & "                        (4  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計4金額, 0)),"
		xWkSql = xWkSql & "                        (5  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計5金額, 0)),"
		xWkSql = xWkSql & "                        (6  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計6金額, 0)),"
		xWkSql = xWkSql & "                        (7  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計7金額, 0)),"
		xWkSql = xWkSql & "                        (8  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計8金額, 0)),"
		xWkSql = xWkSql & "                        (9  ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計9金額, 0)),"
		xWkSql = xWkSql & "                        (10 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計10金額, 0)),"
		xWkSql = xWkSql & "                        (11 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計11金額, 0)),"
		xWkSql = xWkSql & "                        (12 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計12金額, 0)),"
		xWkSql = xWkSql & "                        (13 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計13金額, 0)),"
		xWkSql = xWkSql & "                        (14 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計14金額, 0)),"
		xWkSql = xWkSql & "                        (15 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計15金額, 0)),"
		xWkSql = xWkSql & "                        (16 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計16金額, 0)),"
		xWkSql = xWkSql & "                        (17 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計17金額, 0)),"
		xWkSql = xWkSql & "                        (18 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計18金額, 0)),"
		xWkSql = xWkSql & "                        (19 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計19金額, 0)),"
		xWkSql = xWkSql & "                        (20 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計20金額, 0)),"
		xWkSql = xWkSql & "                        (21 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A.計21金額, 0)),"
		xWkSql = xWkSql & "                        (22 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計22金額, 0)),"
		xWkSql = xWkSql & "                        (23 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計23金額, 0)),"
		xWkSql = xWkSql & "                        (24 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計24金額, 0)),"
		xWkSql = xWkSql & "                        (25 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計25金額, 0)),"
		xWkSql = xWkSql & "                        (26 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計26金額, 0)),"
		xWkSql = xWkSql & "                        (27 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計27金額, 0)),"
		xWkSql = xWkSql & "                        (28 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計28金額, 0)),"
		xWkSql = xWkSql & "                        (29 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計29金額, 0)),"
		xWkSql = xWkSql & "                        (30 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計30金額, 0)),"
		xWkSql = xWkSql & "                        (31 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計31金額, 0)),"
		xWkSql = xWkSql & "                        (32 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計32金額, 0)),"
		xWkSql = xWkSql & "                        (33 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計33金額, 0)),"
		xWkSql = xWkSql & "                        (34 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計34金額, 0)),"
		xWkSql = xWkSql & "                        (35 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計35金額, 0)),"
		xWkSql = xWkSql & "                        (36 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計36金額, 0)),"
		xWkSql = xWkSql & "                        (37 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計37金額, 0)),"
		xWkSql = xWkSql & "                        (38 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計38金額, 0)),"
		xWkSql = xWkSql & "                        (39 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計39金額, 0)),"
		xWkSql = xWkSql & "                        (40 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計40金額, 0)),"
		xWkSql = xWkSql & "                        (41 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計41金額, 0)),"
		xWkSql = xWkSql & "                        (42 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計42金額, 0)),"
		xWkSql = xWkSql & "                        (43 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計43金額, 0)),"
		xWkSql = xWkSql & "                        (44 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計44金額, 0)),"
		xWkSql = xWkSql & "                        (45 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計45金額, 0)),"
		xWkSql = xWkSql & "                        (46 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計46金額, 0)),"
		xWkSql = xWkSql & "                        (47 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計47金額, 0)),"
		xWkSql = xWkSql & "                        (48 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計48金額, 0)),"
		xWkSql = xWkSql & "                        (49 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計49金額, 0)),"
		xWkSql = xWkSql & "                        (50 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計50金額, 0)),"
		xWkSql = xWkSql & "                        (51 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計51金額, 0)),"
		xWkSql = xWkSql & "                        (52 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計52金額, 0)),"
		xWkSql = xWkSql & "                        (53 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計53金額, 0)),"
		xWkSql = xWkSql & "                        (54 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計54金額, 0)),"
		xWkSql = xWkSql & "                        (55 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計55金額, 0)),"
		xWkSql = xWkSql & "                        (56 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計56金額, 0)),"
		xWkSql = xWkSql & "                        (57 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計57金額, 0)),"
		xWkSql = xWkSql & "                        (58 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計58金額, 0)),"
		xWkSql = xWkSql & "                        (59 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計59金額, 0)),"
		xWkSql = xWkSql & "                        (60 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計60金額, 0)),"
		xWkSql = xWkSql & "                        (61 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計61金額, 0)),"
		xWkSql = xWkSql & "                        (62 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計62金額, 0)),"
		xWkSql = xWkSql & "                        (63 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計63金額, 0)),"
		xWkSql = xWkSql & "                        (64 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計64金額, 0)),"
		xWkSql = xWkSql & "                        (65 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計65金額, 0)),"
		xWkSql = xWkSql & "                        (66 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計66金額, 0)),"
		xWkSql = xWkSql & "                        (67 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計67金額, 0)),"
		xWkSql = xWkSql & "                        (68 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計68金額, 0)),"
		xWkSql = xWkSql & "                        (69 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計69金額, 0)),"
		xWkSql = xWkSql & "                        (70 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計70金額, 0)),"
		xWkSql = xWkSql & "                        (71 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計71金額, 0)),"
		xWkSql = xWkSql & "                        (72 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計72金額, 0)),"
		xWkSql = xWkSql & "                        (73 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計73金額, 0)),"
		xWkSql = xWkSql & "                        (74 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計74金額, 0)),"
		xWkSql = xWkSql & "                        (75 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計75金額, 0)),"
		xWkSql = xWkSql & "                        (76 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計76金額, 0)),"
		xWkSql = xWkSql & "                        (77 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計77金額, 0)),"
		xWkSql = xWkSql & "                        (78 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計78金額, 0)),"
		xWkSql = xWkSql & "                        (79 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計79金額, 0)),"
		xWkSql = xWkSql & "                        (80 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計80金額, 0)),"
		xWkSql = xWkSql & "                        (81 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計81金額, 0)),"
		xWkSql = xWkSql & "                        (82 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計82金額, 0)),"
		xWkSql = xWkSql & "                        (83 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計83金額, 0)),"
		xWkSql = xWkSql & "                        (84 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計84金額, 0)),"
		xWkSql = xWkSql & "                        (85 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計85金額, 0)),"
		xWkSql = xWkSql & "                        (86 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計86金額, 0)),"
		xWkSql = xWkSql & "                        (87 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計87金額, 0)),"
		xWkSql = xWkSql & "                        (88 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計88金額, 0)),"
		xWkSql = xWkSql & "                        (89 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計89金額, 0)),"
		xWkSql = xWkSql & "                        (90 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計90金額, 0)),"
		xWkSql = xWkSql & "                        (91 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計91金額, 0)),"
		xWkSql = xWkSql & "                        (92 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計92金額, 0)),"
		xWkSql = xWkSql & "                        (93 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計93金額, 0)),"
		xWkSql = xWkSql & "                        (94 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計94金額, 0)),"
		xWkSql = xWkSql & "                        (95 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計95金額, 0)),"
		xWkSql = xWkSql & "                        (96 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計96金額, 0)),"
		xWkSql = xWkSql & "                        (97 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計97金額, 0)),"
		xWkSql = xWkSql & "                        (98 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計98金額, 0)),"
		xWkSql = xWkSql & "                        (99 ,ISNULL(A.企業CD, A2.企業CD) ,ISNULL(A.店舗CD, A2.店舗CD),ISNULL(A." & xDateColumn & ", A2." & xDateColumn & "),ISNULL(A2.計99金額, 0)) "
		xWkSql = xWkSql & "              ) v(区分CD"
		xWkSql = xWkSql & "                 ,企業CD"
		xWkSql = xWkSql & "                 ,店舗CD"
		xWkSql = xWkSql & "                 ," & xDateColumn
		xWkSql = xWkSql & "                 ,計金額)"
		xWkSql = xWkSql & "     ) KIN "
		xWkSql = xWkSql & "         ON KAI.区分CD = KIN.区分CD "
		xWkSql = xWkSql & "         AND KAI.企業CD = KIN.企業CD "
		xWkSql = xWkSql & "         AND KAI.店舗CD = KIN.店舗CD "
		xWkSql = xWkSql & "         AND KAI." & xDateColumn & " = KIN." & xDateColumn
		xWkSql = xWkSql & "     LEFT JOIN ( "
		xWkSql = xWkSql & "         SELECT"
		xWkSql = xWkSql & "             M.企業CD"
		xWkSql = xWkSql & "             , M.店舗CD"
		xWkSql = xWkSql & "             , M.売上区分CD"
		xWkSql = xWkSql & "             , M.売上区分"
		xWkSql = xWkSql & "             , M.支払項目名 "
		xWkSql = xWkSql & "         FROM"
		xWkSql = xWkSql & "             M_売上区分 M "
		xWkSql = xWkSql & "         UNION "
		xWkSql = xWkSql & "         SELECT"
		xWkSql = xWkSql & "             M.企業CD"
		xWkSql = xWkSql & "             , M.店舗CD"
		xWkSql = xWkSql & "             , M.売上区分CD"
		xWkSql = xWkSql & "             , M.売上区分"
		xWkSql = xWkSql & "             , M.支払項目名 "
		xWkSql = xWkSql & "         FROM"
		xWkSql = xWkSql & "             M_売上区分2 M"
		xWkSql = xWkSql & "     ) M "
		xWkSql = xWkSql & "         ON KAI.企業CD = M.企業CD "
		xWkSql = xWkSql & "         AND KAI.店舗CD = M.店舗CD "
		xWkSql = xWkSql & "         AND KAI.区分CD = M.売上区分CD "
		xWkSql = xWkSql & "     LEFT JOIN ( "
		xWkSql = xWkSql & "         SELECT"
		xWkSql = xWkSql & "             M.企業CD"
		xWkSql = xWkSql & "             , M.店舗CD"
		xWkSql = xWkSql & "             , M.売上区分CD"
		xWkSql = xWkSql & "             , M.売上区分"
		xWkSql = xWkSql & "             , M.支払項目名 "
		xWkSql = xWkSql & "         FROM"
		xWkSql = xWkSql & "             M_売上区分 M "
		xWkSql = xWkSql & "         WHERE"
		xWkSql = xWkSql & "             M.店舗CD = 0 "
		xWkSql = xWkSql & "         UNION "
		xWkSql = xWkSql & "         SELECT"
		xWkSql = xWkSql & "             M.企業CD"
		xWkSql = xWkSql & "             , M.店舗CD"
		xWkSql = xWkSql & "             , M.売上区分CD"
		xWkSql = xWkSql & "             , M.売上区分"
		xWkSql = xWkSql & "             , M.支払項目名 "
		xWkSql = xWkSql & "         FROM"
		xWkSql = xWkSql & "             M_売上区分2 M "
		xWkSql = xWkSql & "         WHERE"
		xWkSql = xWkSql & "             M.店舗CD = 0"
		xWkSql = xWkSql & "     ) M0 "
		xWkSql = xWkSql & "         ON KAI.企業CD = M0.企業CD "
		xWkSql = xWkSql & "         AND KAI.区分CD = M0.売上区分CD "
		xWkSql = xWkSql & "         AND NOT EXISTS( "
		xWkSql = xWkSql & "             SELECT"
		xWkSql = xWkSql & "                 M.企業CD"
		xWkSql = xWkSql & "                 , M.店舗CD"
		xWkSql = xWkSql & "                 , M.売上区分CD"
		xWkSql = xWkSql & "                 , M.売上区分"
		xWkSql = xWkSql & "                 , M.支払項目名 "
		xWkSql = xWkSql & "             FROM"
		xWkSql = xWkSql & "                 M_売上区分 M "
		xWkSql = xWkSql & "             WHERE"
		xWkSql = xWkSql & "                 M.企業CD = KAI.企業CD "
		xWkSql = xWkSql & "                 AND M.店舗CD = KAI.店舗CD "
		xWkSql = xWkSql & "             UNION "
		xWkSql = xWkSql & "             SELECT"
		xWkSql = xWkSql & "                 M.企業CD"
		xWkSql = xWkSql & "                 , M.店舗CD"
		xWkSql = xWkSql & "                 , M.売上区分CD"
		xWkSql = xWkSql & "                 , M.売上区分"
		xWkSql = xWkSql & "                 , M.支払項目名 "
		xWkSql = xWkSql & "             FROM"
		xWkSql = xWkSql & "                 M_売上区分2 M "
		xWkSql = xWkSql & "             WHERE"
		xWkSql = xWkSql & "                 M.企業CD = KAI.企業CD "
		xWkSql = xWkSql & "                 AND M.店舗CD = KAI.店舗CD"
		xWkSql = xWkSql & "         ) "
		
		xPOSShiharaiDataSql = xWkSql 
		
		'--- 表示対象のｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀがある場合
		if apintCreditDataFlg = 1 then
			
		'--- ■売上支払明細ﾃﾞｰﾀとの比較用ﾃﾞｰﾀ取得
			xWkSql = ""
			xWkSql = xWkSql & " SELECT"
			xWkSql = xWkSql & "		*"
			xWkSql = xWkSql & " FROM"
			xWkSql = xWkSql & "		("
			xWkSql = xWkSql & "		SELECT"
			xWkSql = xWkSql & "			WK_POS集計.企業CD"
			xWkSql = xWkSql & "			,WK_POS集計.店舗CD"
			xWkSql = xWkSql & "			,SUM(WK_POS集計.回数) - SUM(WK_Credit集計.件数) 差分回数"
			xWkSql = xWkSql & "			,SUM(WK_POS集計.金額) - SUM(WK_Credit集計.金額) 差分金額"
			xWkSql = xWkSql & "		FROM"
			xWkSql = xWkSql & "			("
			'--- ①POS(売上支払内訳明細:ｸﾚｼﾞｯﾄ)の集計ﾃﾞｰﾀ取得
			xWkSql = xWkSql & "				SELECT"
			xWkSql = xWkSql & "					KAI.企業CD"
			xWkSql = xWkSql & "					,KAI.店舗CD"
			xWkSql = xWkSql & "					,SUM(ISNULL(KAI.計回数,0)) 回数"
			xWkSql = xWkSql & "					,SUM(ISNULL(KIN.計金額,0)) 金額"
			xWkSql = xWkSql & "				FROM"
			xWkSql = xWkSql & "					( "

			xWkSql = xWkSql & xPOSShiharaiDataSql

			xWkSql = xWkSql & "				WHERE"
			xWkSql = xWkSql & "					ISNULL(M.売上区分, M0.売上区分) = 1"
			xWkSql = xWkSql & "				GROUP BY"
			xWkSql = xWkSql & "					KAI.企業CD"
			xWkSql = xWkSql & "					,KAI.店舗CD"
			xWkSql = xWkSql & "			) WK_POS集計"
			'--- ②ｸﾚｼﾞｯﾄ売上Fの集計ﾃﾞｰﾀ取得
			xWkSql = xWkSql & "			LEFT JOIN" 
			xWkSql = xWkSql & "				("
			xWkSql = xWkSql & "					SELECT"
			xWkSql = xWkSql & "						A3.企業CD"
			xWkSql = xWkSql & "						,A3.店舗CD"
			xWkSql = xWkSql & "						,SUM(ISNULL(件数,0) - ISNULL(ｷｬﾝｾﾙ件数,0)) 件数"
			xWkSql = xWkSql & "						,SUM(ISNULL(金額,0) - ISNULL(ｷｬﾝｾﾙ金額,0)) 金額"
			xWkSql = xWkSql & "					FROM"
			
			xWkSql = xWkSql & apstrCreditDataSql
			
			xWkSql = xWkSql & "					GROUP BY"
			xWkSql = xWkSql & "						A3.企業CD"
			xWkSql = xWkSql & "						,A3.店舗CD"
			xWkSql = xWkSql & "				) WK_Credit集計"
			xWkSql = xWkSql & "				ON WK_POS集計.企業CD = WK_Credit集計.企業CD "
			xWkSql = xWkSql & "				AND WK_POS集計.店舗CD = WK_Credit集計.店舗CD "

			xSubtractDataSsql = xWkSql

			'--- GROUP BY
			xWkSql = xWkSql & "		GROUP BY"
			xWkSql = xWkSql & "			WK_POS集計.企業CD"
			xWkSql = xWkSql & "			,WK_POS集計.店舗CD"
			xWkSql = xWkSql & "		) WK_差分"
			'--- WHERE
			xWkSql = xWkSql & " WHERE "
			xWkSql = xWkSql & "			0 <> WK_差分.差分回数"
			xWkSql = xWkSql & "		OR  0 <> WK_差分.差分金額"

			
			'SQL実行
			Select Case cfMkArraySearchData(xWkSql, xintTempCnt, xSubtractDat, False)
			Case SQL_NG
			    Call asOutputLogTxt("afGetCreditData", "crw.asp", xWkSql, "")
			    apintErrCd = P_CON_ERR_DATABASE_ERROR
			    Exit Function

			Case SQL_SUCCESS
				xSubtractFlg = 1
				
			Case Else
			'--- SQL_DATA_NONE, SQL_DATA_DEL
				xSubtractFlg = 0
			End Select
						
			
		'--- ■ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀ取得
			xSql = xSql & " SELECT"
			xSql = xSql & "     '" & apstrSysDate & "' 作成日時"
			xSql = xSql & "     , '" & CStr(Session("AspitId")) & "' AspitId"
			xSql = xSql & "     , WK_ｸﾚｼﾞｯﾄF.企業CD"
			xSql = xSql & "     , 0 企業CDL"
			xSql = xSql & "     , '' 企業名称L"
			xSql = xSql & "     , WK_ｸﾚｼﾞｯﾄF.店舗CD"
			xSql = xSql & "     , '' 店舗名称"
			xSql = xSql & "     , '' 企業名称R"
			xSql = xSql & "     , " & P_CON_NAIYOU_SIHARAI & " KEYCD"
			xSql = xSql & "     , '支払内訳' KEY名称"
			Select Case Cint(Request("hidJyoken"))
			Case 1,2	'年度,月度
				'年度、年月度指定の場合、対象日From～Toも表示する
				xSql = xSql & "     , '" & apstrReqHeader & "  '"
				xSql = xSql & "       + '" & Left (apstrLoopDateFrom, 4)    & "年'"
				xSql = xSql & "       + '" & Mid  (apstrLoopDateFrom, 6, 2) & "月'"
				xSql = xSql & "       + '" & Right(apstrLoopDateFrom, 2)    & "日 ～ '"
				xSql = xSql & "       + '" & Left (apstrLoopDateTo, 4)      & "年'"
				xSql = xSql & "       + '" & Mid  (apstrLoopDateTo, 6, 2)   & "月'"
				xSql = xSql & "       + '" & Right(apstrLoopDateTo, 2)      & "日'"
			Case 3		'日
				xSql = xSql & "     , CASE WK_ｸﾚｼﾞｯﾄF.店舗CD WHEN 99999 THEN '" & apstrReqHeader & "' ELSE"		
				xSql = xSql & "      '" & apstrReqHeader & "'"
				If apstrReqDateFrom = apstrReqDateTo Then
					xSql = xSql & "       + CASE ISNULL(天候,0)"
					xSql = xSql & "              WHEN 0 THEN '  天候：未入力'"
					xSql = xSql & "              WHEN 1 THEN '  天候：晴'"
					xSql = xSql & "              WHEN 2 THEN '  天候：曇'"
					xSql = xSql & "              WHEN 3 THEN '  天候：雨'"
					xSql = xSql & "              WHEN 4 THEN '  天候：雪'"
					xSql = xSql & "              ELSE '  天候：その他'"
					xSql = xSql & "          END "
				End If
				xSql = xSql & "       END "
			End Select
			xSql = xSql & "      対象期間"
			xSql = xSql & "     , WK_ｸﾚｼﾞｯﾄF.ｸﾚｼﾞｯﾄ会社CD コード"
			xSql = xSql & "     , 'クレジット' 区分名"
			xSql = xSql & "     , ISNULL(WK_ｸﾚｼﾞｯﾄF.ｸﾚｼﾞｯﾄ会社名称,'') 名称"
			xSql = xSql & "     , SUM(WK_ｸﾚｼﾞｯﾄF.件数) 件数"
			xSql = xSql & "     , SUM(WK_ｸﾚｼﾞｯﾄF.金額) 金額"
			xSql = xSql & " FROM"
			'--- ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀ
			xSql = xSql & "     ( "
			xSql = xSql & "			SELECT"
			xSql = xSql & "				A3.企業CD"
			xSql = xSql & "				,A3.店舗CD"
			xSql = xSql & "				,A3." & xDateColumn
			xSql = xSql & "				,A3.ｸﾚｼﾞｯﾄ会社CD"
			xSql = xSql & "				,A3.ｸﾚｼﾞｯﾄ会社名称"
			xSql = xSql & "				,ISNULL(A3.件数,0) - ISNULL(A3.ｷｬﾝｾﾙ件数,0) 件数"
			xSql = xSql & "				,ISNULL(A3.金額,0) - ISNULL(A3.ｷｬﾝｾﾙ金額,0) 金額"
			xSql = xSql & "			FROM"
			
			xSql = xSql & apstrCreditDataSql
			
			xSql = xSql & "     ) WK_ｸﾚｼﾞｯﾄF"
			'--- 日別売上ﾃﾞｰﾀ（天気）
			Select Case Cint(Request("hidJyoken"))
			Case 3		'日
				If apstrReqDateFrom = apstrReqDateTo Then
					xSql = xSql & "     LEFT JOIN A_日別売上F AA "
					xSql = xSql & "         ON WK_ｸﾚｼﾞｯﾄF.企業CD = AA.企業CD "
					xSql = xSql & "         AND WK_ｸﾚｼﾞｯﾄF.店舗CD = AA.店舗CD "
					xSql = xSql & "         AND WK_ｸﾚｼﾞｯﾄF.売上日 = AA.売上日 "
				End If
			End Select
			'--- GROUP BY
			xSql = xSql & " GROUP BY"
			xSql = xSql & "		WK_ｸﾚｼﾞｯﾄF.企業CD"
			xSql = xSql & "     , WK_ｸﾚｼﾞｯﾄF.店舗CD"
			xSql = xSql & "     , WK_ｸﾚｼﾞｯﾄF.ｸﾚｼﾞｯﾄ会社CD"
			xSql = xSql & "     , WK_ｸﾚｼﾞｯﾄF.ｸﾚｼﾞｯﾄ会社名称"
			Select Case Cint(Request("hidJyoken"))
			Case 3		'日
				If apstrReqDateFrom = apstrReqDateTo Then
					xSql = xSql & "		, AA.天候"
				End If
			End Select
			xSql = xSql & " ) WK_CREDIT_TABLE"
			'--- WHERE
			xSql = xSql & " WHERE "
			xSql = xSql & " 0 < WK_CREDIT_TABLE.件数"
			xSql = xSql & " OR 0 < WK_CREDIT_TABLE.金額"


			'--- ■差分があれば、+ 差分ﾃﾞｰﾀ
			if xSubtractFlg = 1 then
				'--- UNION
				xSql = xSql & " UNION "


				xSql = xSql & " SELECT"
				xSql = xSql & "     '" & apstrSysDate & "' 作成日時"
				xSql = xSql & "     , '" & CStr(Session("AspitId")) & "' AspitId"
				xSql = xSql & "     , WK_差分.企業CD"
				xSql = xSql & "     , 0 企業CDL"
				xSql = xSql & "     , '' 企業名称L"
				xSql = xSql & "     , WK_差分.店舗CD"
				xSql = xSql & "     , '' 店舗名称"
				xSql = xSql & "     , '' 企業名称R"
				xSql = xSql & "     , " & P_CON_NAIYOU_SIHARAI & " KEYCD"
				xSql = xSql & "     , '支払内訳' KEY名称"
				Select Case Cint(Request("hidJyoken"))
				Case 1,2	'年度,月度
					'年度、年月度指定の場合、対象日From～Toも表示する
					xSql = xSql & "     , '" & apstrReqHeader & "  '"
					xSql = xSql & "       + '" & Left (apstrLoopDateFrom, 4)    & "年'"
					xSql = xSql & "       + '" & Mid  (apstrLoopDateFrom, 6, 2) & "月'"
					xSql = xSql & "       + '" & Right(apstrLoopDateFrom, 2)    & "日 ～ '"
					xSql = xSql & "       + '" & Left (apstrLoopDateTo, 4)      & "年'"
					xSql = xSql & "       + '" & Mid  (apstrLoopDateTo, 6, 2)   & "月'"
					xSql = xSql & "       + '" & Right(apstrLoopDateTo, 2)      & "日'"
				Case 3		'日
					xSql = xSql & "     , CASE WK_差分.店舗CD WHEN 99999 THEN '" & apstrReqHeader & "' ELSE"		
					xSql = xSql & "      '" & apstrReqHeader & "'"
					If apstrReqDateFrom = apstrReqDateTo Then
						xSql = xSql & "       + CASE ISNULL(天候,0)"
						xSql = xSql & "              WHEN 0 THEN '  天候：未入力'"
						xSql = xSql & "              WHEN 1 THEN '  天候：晴'"
						xSql = xSql & "              WHEN 2 THEN '  天候：曇'"
						xSql = xSql & "              WHEN 3 THEN '  天候：雨'"
						xSql = xSql & "              WHEN 4 THEN '  天候：雪'"
						xSql = xSql & "              ELSE '  天候：その他'"
						xSql = xSql & "          END "
					End If
					xSql = xSql & "       END "
				End Select
				xSql = xSql & "      対象期間"
				xSql = xSql & "     , 999999999 コード"
				xSql = xSql & "     , 'クレジット' 区分名"
				xSql = xSql & "     , 'その他' 名称"
				xSql = xSql & "     , SUM(WK_差分.回数) 回数"
				xSql = xSql & "     , SUM(WK_差分.金額) 金額"
				xSql = xSql & " FROM"
				xSql = xSql & "     ( "
				xSql = xSql & "			SELECT"
				xSql = xSql & "				WK_POS集計_差分.企業CD"
				xSql = xSql & "				,WK_POS集計_差分.店舗CD"
				Select Case Cint(Request("hidJyoken")) 
				Case 3		'日
					If apstrReqDateFrom = apstrReqDateTo Then
						xSql = xSql & "		,WK_POS集計_差分." & xDateColumn
					end if
				End Select
				xSql = xSql & "				,((WK_POS集計_差分.回数) - (WK_ｸﾚｼﾞｯﾄ集計_差分.件数)) 回数"
				xSql = xSql & "				,((WK_POS集計_差分.金額) - (WK_ｸﾚｼﾞｯﾄ集計_差分.金額)) 金額"
				xSql = xSql & "			FROM"
				xSql = xSql & "				( "
				'--- POS集計ﾃﾞｰﾀ
				xSql = xSql & "					SELECT"
				xSql = xSql & "						KAI.企業CD"
				xSql = xSql & "						,KAI.店舗CD"
				Select Case Cint(Request("hidJyoken"))
				Case 3		'日
					If apstrReqDateFrom = apstrReqDateTo Then
						xSql = xSql & "				,KAI." & xDateColumn
					end if
				End Select
				xSql = xSql & "						,SUM(ISNULL(KAI.計回数,0)) 回数"
				xSql = xSql & "						,SUM(ISNULL(KIN.計金額,0)) 金額"
				xSql = xSql & "					FROM"
				xSql = xSql & "						( "

				xSql = xSql & xPOSShiharaiDataSql

				xSql = xSql & "					WHERE"
				xSql = xSql & "						ISNULL(M.売上区分, M0.売上区分) = 1"
				xSql = xSql & "					GROUP BY"
				xSql = xSql & "						KAI.企業CD"
				xSql = xSql & "						,KAI.店舗CD"
				Select Case Cint(Request("hidJyoken"))
				Case 3		'日
					If apstrReqDateFrom = apstrReqDateTo Then
						xSql = xSql & "				,KAI." & xDateColumn
					end if
				End Select
				xSql = xSql & "				) WK_POS集計_差分"
				'--- ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀ
				xSql = xSql & "				LEFT JOIN "
				xSql = xSql & "					( "
				xSql = xSql & "						SELECT"
				xSql = xSql & "							A3.企業CD"
				xSql = xSql & "							,A3.店舗CD"
				Select Case Cint(Request("hidJyoken"))
				Case 3		'日
					If apstrReqDateFrom = apstrReqDateTo Then
						xSql = xSql & "					,A3." & xDateColumn
					end if
				End Select
				xSql = xSql & "							,SUM(ISNULL(A3.件数,0) - ISNULL(A3.ｷｬﾝｾﾙ件数,0)) 件数"
				xSql = xSql & "							,SUM(ISNULL(A3.金額,0) - ISNULL(A3.ｷｬﾝｾﾙ金額,0)) 金額"
				xSql = xSql & "						FROM"
			
				xSql = xSql & apstrCreditDataSql
			
				xSql = xSql & "						GROUP BY"
				xSql = xSql & "							A3.企業CD"
				xSql = xSql & "							,A3.店舗CD"
				Select Case Cint(Request("hidJyoken"))
				Case 3		'日
					If apstrReqDateFrom = apstrReqDateTo Then
						xSql = xSql & "					,A3." & xDateColumn
					end if
				End Select
				xSql = xSql & "					) WK_ｸﾚｼﾞｯﾄ集計_差分"
				xSql = xSql & "					ON WK_POS集計_差分.企業CD = WK_ｸﾚｼﾞｯﾄ集計_差分.企業CD "
				xSql = xSql & "					AND WK_POS集計_差分.店舗CD = WK_ｸﾚｼﾞｯﾄ集計_差分.店舗CD "
				Select Case Cint(Request("hidJyoken"))
				Case 3		'日
					If apstrReqDateFrom = apstrReqDateTo Then
						xSql = xSql & "			AND WK_POS集計_差分." & xDateColumn & " = WK_ｸﾚｼﾞｯﾄ集計_差分." & xDateColumn
					end if
				End Select
				xSql = xSql & "		) WK_差分"
				'--- 日別売上ﾃﾞｰﾀ（天気）
				Select Case Cint(Request("hidJyoken"))
				Case 3		'日
					If apstrReqDateFrom = apstrReqDateTo Then
						xSql = xSql & "     LEFT JOIN A_日別売上F AA "
						xSql = xSql & "         ON WK_差分.企業CD = AA.企業CD "
						xSql = xSql & "         AND WK_差分.店舗CD = AA.店舗CD "
						xSql = xSql & "         AND WK_差分.売上日 = AA.売上日 "
					End If
				End Select
				xSql = xSql & " WHERE "
				xSql = xSql & "			0 < WK_差分.回数"
				xSql = xSql & "		OR  0 < WK_差分.金額"
				'--- GROUP BY
				xSql = xSql & "	GROUP BY"
				xSql = xSql & "		WK_差分.企業CD"
				xSql = xSql & "		,WK_差分.店舗CD"
				Select Case Cint(Request("hidJyoken"))
				Case 3		'日
					If apstrReqDateFrom = apstrReqDateTo Then
						xSql = xSql & "		, AA.天候"
					End If
				End Select

			end if
			
			'--- UNION
			xSql = xSql & " UNION "

			xSql = xSql & " SELECT"
			xSql = xSql & "		*"
			xSql = xSql & " FROM ("
		end if
		
		xSql = xSql & " SELECT"
        xSql = xSql & "     '" & apstrSysDate & "' 作成日時"
        xSql = xSql & "     , '" & CStr(Session("AspitId")) & "' AspitId"
		xSql = xSql & "     , KAI.企業CD"
		xSql = xSql & "     , 0 企業CDL"
		xSql = xSql & "     , '' 企業名称L"
		xSql = xSql & "     , KAI.店舗CD"
		xSql = xSql & "     , '' 店舗名称"
		xSql = xSql & "     , '' 企業名称R"
        xSql = xSql & "     , " & P_CON_NAIYOU_SIHARAI & " KEYCD"
		xSql = xSql & "     , '支払内訳' KEY名称"
		Select Case Cint(Request("hidJyoken"))
		Case 1,2	'年度,月度
			'年度、年月度指定の場合、対象日From～Toも表示する
			xSql = xSql & "     , '" & apstrReqHeader & "  '"
			xSql = xSql & "       + '" & Left (apstrLoopDateFrom, 4)    & "年'"
			xSql = xSql & "       + '" & Mid  (apstrLoopDateFrom, 6, 2) & "月'"
			xSql = xSql & "       + '" & Right(apstrLoopDateFrom, 2)    & "日 ～ '"
			xSql = xSql & "       + '" & Left (apstrLoopDateTo, 4)      & "年'"
			xSql = xSql & "       + '" & Mid  (apstrLoopDateTo, 6, 2)   & "月'"
			xSql = xSql & "       + '" & Right(apstrLoopDateTo, 2)      & "日'"
		Case 3		'日
			xSql = xSql & "     , CASE KAI.店舗CD WHEN 99999 THEN '" & apstrReqHeader & "' ELSE"		
			xSql = xSql & "      '" & apstrReqHeader & "'"
			If apstrReqDateFrom = apstrReqDateTo Then
				xSql = xSql & "       + CASE ISNULL(天候,0)"
				xSql = xSql & "              WHEN 0 THEN '  天候：未入力'"
				xSql = xSql & "              WHEN 1 THEN '  天候：晴'"
				xSql = xSql & "              WHEN 2 THEN '  天候：曇'"
				xSql = xSql & "              WHEN 3 THEN '  天候：雨'"
				xSql = xSql & "              WHEN 4 THEN '  天候：雪'"
				xSql = xSql & "              ELSE '  天候：その他'"
				xSql = xSql & "          END "
			End If
			xSql = xSql & "       END "
		End Select
		xSql = xSql & "      対象期間"
		xSql = xSql & "     , KAI.区分CD コード"
		xSql = xSql & "     , CASE ISNULL(M.売上区分, M0.売上区分) "
		xSql = xSql & "         WHEN 0 THEN '現金' "
		xSql = xSql & "         WHEN 1 THEN 'クレジット' "
		xSql = xSql & "         WHEN 2 THEN '金券' "
		xSql = xSql & "         WHEN 3 THEN 'ｸｰﾎﾟﾝ(釣銭有)' "
		xSql = xSql & "         WHEN 4 THEN 'ｸｰﾎﾟﾝ(釣銭無)' "
		xSql = xSql & "         WHEN 5 THEN '掛売' "
		xSql = xSql & "         WHEN 6 THEN 'その他' "
		xSql = xSql & "         ELSE 'その他' "
		xSql = xSql & "         END 区分名"
		xSql = xSql & "     , ISNULL(M.支払項目名, ISNULL(M0.支払項目名,'')) 名称"
		xSql = xSql & "     , SUM(KAI.計回数) 回数"
		xSql = xSql & "     , ISNULL(SUM(KIN.計金額),0) 金額"
		xSql = xSql & " FROM"
		xSql = xSql & "     ( "

		xSql = xSql & xPOSShiharaiDataSql

		Select Case Cint(Request("hidJyoken"))
		Case 3		'日
			If apstrReqDateFrom = apstrReqDateTo Then
				xSql = xSql & "     LEFT JOIN A_日別売上F AA "
				xSql = xSql & "         ON KAI.企業CD = AA.企業CD "
				xSql = xSql & "         AND KAI.店舗CD = AA.店舗CD "
				xSql = xSql & "         AND KAI.売上日 = AA.売上日 "
			End If
		End Select

		'--- ■表示対象のｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀがある場合
		if apintCreditDataFlg = 1 then

			xSql = xSql & "	WHERE"
			xSql = xSql & "		ISNULL(M.売上区分, ISNULL(M0.売上区分, 0)) <> 1"
				
		end if

		xSql = xSql & "         GROUP BY"
		xSql = xSql & "             KAI.企業CD"
		xSql = xSql & "             , KAI.店舗CD"
		xSql = xSql & "             , KAI.区分CD"
		xSql = xSql & "             , M.売上区分"
		xSql = xSql & "             , M0.売上区分"
		xSql = xSql & "             , M.支払項目名"
		xSql = xSql & "             , M0.支払項目名"
		Select Case Cint(Request("hidJyoken"))
		Case 3		'日
			If apstrReqDateFrom = apstrReqDateTo Then
				xSql = xSql & "             , AA.天候"
			End If
		End Select

		xSql = xSql & " ) WK_TABLE"
		xSql = xSql & " WHERE "
		xSql = xSql & "			0 < WK_TABLE.回数"
		xSql = xSql & "		OR 0 < WK_TABLE.金額"
		
	End Select
'--- ▲ (Rev 12.1.26)
	
	'SQL実行
	If Not(cfExecSql(xSql)) Then
        Call asOutputLogTxt("afInsertWorkData","crw.asp",xSql,"")
		apintErrCd = P_CON_ERR_DATABASE_ERROR
		Exit Function
	End If

	'正常終了
	afInsertWorkData = True
End Function

'************************************************************************
'*  関数名　　: afGetJissekiDataSubQuery
'*  機能概要　: 指定テーブルのサブクエリを返却する
'*  引数　　　: 無し
'*  戻り値　　: サブクエリ
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'************************************************************************
Function afGetJissekiDataSubQuery(ByVal vTableName,ByVal vAlias)
	Dim xSubQuery
	
	xSubQuery = cfGetJissekiDataSubQuery(vTableName, apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrSelKigyoCd, apstrTenpoData, "", False)

	if xSubQuery = vTableName or xSubQuery = "" then
		afGetJissekiDataSubQuery = vTableName & " " & vAlias
	else
		afGetJissekiDataSubQuery = left(xSubQuery,instrrev(xSubQuery,vTableName)-1) & vAlias
	end if

End Function

'************************************************************************
'*  関数名　　: afInsertWorkTotalData
'*  機能概要　: 総合計計算
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'*            : Rev 21.6.10   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
Function afInsertWorkTotalData()
	Dim xSql

on error resume next

	afInsertWorkTotalData = False

	xSql = ""
	xSql = xSql & " INSERT INTO SVA_値割引明細支払内訳"
	xSql = xSql & " SELECT"
	xSql = xSql & "     作成日時"
	xSql = xSql & "     , AspitId"
	xSql = xSql & "     ,99999999 企業CD"
	xSql = xSql & "     ,0 企業CDL"
	xSql = xSql & "     , '' 企業名称L"
	xSql = xSql & "     , 99999 店舗CD"
	xSql = xSql & "     , '' 店舗名称"
	xSql = xSql & "     , '' 企業名称R"
	xSql = xSql & "     , KEYCD"
	xSql = xSql & "     , KEY名称"
	Select Case Cint(Request("hidJyoken"))
	Case 1,2	'年、月
		xSql = xSql & "     , 対象期間"
	Case 3		'日
		If apstrReqDateFrom = apstrReqDateTo Then
			xSql = xSql & "     , CASE CHARINDEX('天候', 対象期間) WHEN 0 THEN 対象期間 ELSE LEFT (対象期間, CHARINDEX('天候', 対象期間) - 3) END 対象期間"
		else
			xSql = xSql & "     , 対象期間"
		End If
	End Select
	xSql = xSql & "     , コード"
	xSql = xSql & "     , 区分名"
	xSql = xSql & "     , 名称"
	xSql = xSql & "     , SUM(回数) 回数"
	xSql = xSql & "     , SUM(金額) 金額"
	xSql = xSql & " FROM"
	xSql = xSql & "     SVA_値割引明細支払内訳 "
	xSql = xSql & " WHERE"
	xSql = xSql & "     作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "     AND AspitId = '" & CStr(Session("AspitId")) & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "     作成日時"
	xSql = xSql & "     , AspitId"
	xSql = xSql & "     , KEYCD"
	xSql = xSql & "     , KEY名称"
	Select Case Cint(Request("hidJyoken"))
	Case 1,2	'年、月
		xSql = xSql & "     , 対象期間"
	Case 3		'日
		If apstrReqDateFrom = apstrReqDateTo Then
			xSql = xSql & "     , CASE CHARINDEX('天候', 対象期間) WHEN 0 THEN 対象期間 ELSE LEFT (対象期間, CHARINDEX('天候', 対象期間) - 3) END"
		else
			xSql = xSql & "     , 対象期間"
		End If
	End Select
	xSql = xSql & "     , コード"
	xSql = xSql & "     , 区分名"
	xSql = xSql & "     , 名称"

	objconn.execute xSql
	If err <> 0 Then
        Call asOutputLogTxt("afInsertWorkTotalData","crw.asp",xSql,"")
		Exit Function
	End If
	
	'正常終了
	afInsertWorkTotalData = True
End Function

'************************************************************************
'*  関数名　　: afUpdateWorkDataDisplayName
'*  機能概要　: ワークデータの表示企業/店舗名を更新
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'*            : Rev 21.6.10   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
Function afUpdateWorkDataDisplayName()
	Dim xSqlCommon
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM

On Error Resume Next
	
	afUpdateWorkDataDisplayName = False
	
	'帳票表示設定を取得
	If Not cfGetRptDispConf(aplngKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVA_値割引明細支払内訳", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
        Call asOutputLogTxt("afUpdateWorkDataDisplayName","crw.asp","","帳票表示設定取得エラー")
		apintErrCd = P_CON_ERR_DATABASE_ERROR
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVA_値割引明細支払内訳"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVA_値割引明細支払内訳"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND AspitId = '" & CStr(Session("AspitId")) & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
        Call asOutputLogTxt("afUpdateWorkDataDisplayName","crw.asp",xSql,"")
		apintErrCd = P_CON_ERR_DATABASE_ERROR
		Exit Function
	End If


	xSql = ""
	xSql = xSql & " UPDATE SVA_値割引明細支払内訳 "
	xSql = xSql & " SET"
	xSql = xSql & "     企業CDL = B.企業CDL"
	xSql = xSql & "     , 企業名称L = B.企業名称L "
	xSql = xSql & " FROM"
	xSql = xSql & "     ( "
	xSql = xSql & "         SELECT"
	xSql = xSql & "             企業CDL"
	xSql = xSql & "             , 企業名称L "
	xSql = xSql & "         FROM"
	xSql = xSql & "             SVA_値割引明細支払内訳 "
	xSql = xSql & "         WHERE"
	xSql = xSql & "             作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "             AND AspitId = '" & CStr(Session("AspitId")) & "'"
	xSql = xSql & "             AND 企業CD <> 99999999 "
	xSql = xSql & "             AND 店舗CD <> 99999"
	xSql = xSql & "     ) B "
	xSql = xSql & " WHERE"
	xSql = xSql & "     作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "     AND AspitId = '" & CStr(Session("AspitId")) & "'"
	xSql = xSql & "     AND 企業CD = 99999999 "
	xSql = xSql & "     AND 店舗CD = 99999"
	xSql = xSql & " "

	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
        Call asOutputLogTxt("afUpdateWorkDataDisplayName","crw.asp",xSql,"")
		apintErrCd = P_CON_ERR_DATABASE_ERROR
		Exit Function
	End If


	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function

'************************************************************************
'*  関数名　　: afGetWeekDay
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'************************************************************************
Function afGetWeekDay(apstrDate)
	Select Case WeekDay(apstrDate)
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
	Case 6
		afGetWeekDay = "(金)"
	Case 7
		afGetWeekDay = "(土)"
	End Select
End Function

'************************************************************************
'*  関数名　　: afOpenRpt
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'*            : Rev 21.6.10   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
Function afOpenRpt()
	Dim xSql
	Dim xobjSvf		'帳票エンジン

On Error Resume Next
	
	afOpenRpt = False
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , Right('0000000' + Convert(Varchar, 企業CD), 8) + Right('0000' + Convert(Varchar, 店舗CD), 5) AS 改ページキー"
	xSql = xSql & "  FROM SVA_値割引明細支払内訳"
	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_PDFALL,P_CON_PHASE_PDFSELECT
		xSql = xSql & " WHERE 作成日時 = '" & Request("CreateDate") & "'"
		xSql = xSql & "   AND AspitId = '" & CStr(Session("AspitId")) & "'"
		Select Case Cint(Request("processing"))
		Case P_CON_PHASE_PDFSELECT
			xSql = xSql & "   AND Right('0000' + Convert(Varchar, 店舗CD), 5) = '" & Right(Request("TenpoCD"),5) & "'"
		End Select
	Case Else
		xSql = xSql & " WHERE 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "   AND AspitId = '" & CStr(Session("AspitId")) & "'"
		Select Case Cint(Request("Shuturyoku"))
		Case P_CON_SHUTURYOKU_TENPO
			xSql = xSql & "   AND 店舗CD <> '99999'"
		Case P_CON_SHUTURYOKU_GOUKEI
			xSql = xSql & "   AND 店舗CD = '99999'"
		End Select
    End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , ISNULL(区分名, '')"
	xSql = xSql & "     , コード"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = P_CON_ERR_DATABASE_ERROR
            Call asOutputLogTxt("afOpenRpt","crw.asp",xSql,"")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = 1
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = P_CON_PROGRAM_ID & ".xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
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
			SubPdfWin = window.open('../tar830/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
		//-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
	
	afOpenRpt = True
End Function

'************************************************************************
'*  関数名　　: asErrorHTML
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: pErrCd :エラーの種類
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'************************************************************************
Sub asErrorHTML(pErrCd)
	Dim xMsg  'エラーメッセージ

	If CInt(pErrCd) <> P_CON_ERR_DATABASE_ERROR Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, apstrSysDate)
		End If
	End If
	
	'エラー分別
	Select Case pErrCd
		Case P_CON_ERR_NODATA
			xMsg = MSG_INF007
		Case P_CON_ERR_URIAGE
			xMsg = "売上基本マスタに必要なデータが存在しませんでした"
		Case P_CON_ERR_KIGYOU
			xMsg = "企業マスタより決算月・決算日を取得できませんでした"
		Case P_CON_ERR_TENPO
			xMsg = "店舗マスタに必要なデータが存在しませんでした"
		Case P_CON_ERR_TAISHOKIKAN
			xMsg = MSG_ERR018
		Case Else
			xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	End Select
%>
<br>
<body>
<table border="0" cellspacing="0" cellpadding="0" width="80%">
<tr align="center">
	<td nowrap align="center"><font color="red"><b><% = xMsg %></b></font></td>
</tr>
</table>
<input type="hidden" id="selTenpo_meisai" value="0">
</body>
</html>
<%
End Sub

'************************************************************************
'*  関数名　　: asCreateHtml_Jouken
'*  機能概要　: 検索条件HTML生成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'*            : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'************************************************************************
Sub asCreateHtml_Jouken()
Dim xTenpoDataTbl()
Dim xTenpoDataCnt
Dim xAllDataCount

	Select Case SESSION("PROCID")
    Case P_CON_PROGRAM_ID_SEE,P_CON_PROGRAM_ID_SOR,P_CON_PROGRAM_ID_SVR
		if not afGetAllDataCount(xAllDataCount) then
			exit sub
		end if

		if xAllDataCount = 0 then
			asErrorHTML(P_CON_ERR_NODATA)
			exit sub
		end if
	end select

	if not afGetTenpo(xTenpoDataTbl,xTenpoDataCnt) then
		exit sub
	end if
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
<div class="divKensakuFrame">
    <table>
        <tr>
            <td width="60px">対象日</td>
            <td>：&nbsp;&nbsp;</td>
            <td id="taishoubi" width="430px"></td>
            <td>出力内容&nbsp;&nbsp;：&nbsp;&nbsp;<%=afGetShuturyokuNaiyou()%></td>
        </tr>
<%
		Select Case SESSION("PROCID")
        Case P_CON_PROGRAM_ID_SEE,P_CON_PROGRAM_ID_SOR
%>
        <tr id="trZeeZorKigyoumei">
            <td>
<%
			Select Case SESSION("PROCID")
			Case P_CON_PROGRAM_ID_SEE
%>
				企業名（R）
<%
	        Case P_CON_PROGRAM_ID_SOR
%>
				企業名（E）
<%
		    End Select
%>
            </td>
            <td>：&nbsp;&nbsp;</td>
            <td id="kigyoumei"></td>
        </tr>
<%
        End Select

		select case Cstr(apintTenpoKbn)
		case CON_HONBU,CON_SV
%>
        <tr>
            <td>店舗名</td>
            <td>：&nbsp;&nbsp;</td>
            <td>
				<select id="selTenpo_meisai" class="sel_MeisaiTenpo">
					<%Call csMakeList(xTenpoDataTbl, 0, 1, Null, False, xTenpoDataCnt)%>
				</select>
			</td>
        </tr>
<%
		case else
%>
	    <input type="hidden" id="selTenpo_meisai" value="<%=xTenpoDataTbl(0,0)%>">
<%		
		end select
%>
    </table>
</div>

<!-- PDF出力ﾎﾞﾀﾝ表示 -->
	<br>
	<table>
		<tr>
<%
		Select Case Cstr(apintTenpoKbn)
        Case CON_TENPO
%>
		  <td>
			<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="PDF出力"/>
		  </td>
<%
        Case else
			If 1 < xTenpoDataCnt Then
%>
		  <td>
			<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnPDFAll" alt="全店舗PDF出力"/>
		  </td>
<%
			End If
%>
	      <td>
	        <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="選択店舗PDF出力"/>
	      </td>
<%
        End Select
%>
		</tr>
	</table>
<%
		Select Case SESSION("PROCID")
        Case P_CON_PROGRAM_ID_HONBU
%>
<!-- リンク表示 -->
	<table width="100%">
		<tr><td align="right">
<%			'対象期間が複数の場合は売上入力画面に遷移
			If apstrReqDateFrom <> apstrReqDateTo or apintReqJyoken <> 3 Then
				'「年度」指定で検索実行時は入力画面へのリンクは表示しない
				if apintReqJyoken <> 1 then
					If cfCheckUseFunction_t("taf100",True) Then
%>
						<a href="#" alt="売上入力へ" id="linkUriage" class="link">売上入力へ</a>
<%
					End If
				end if
			else
				If cfCheckUseFunction_t("taf840",True) Then
					select case Cint(Request("Naiyou"))
					case P_CON_NAIYOU_NEWARIBIKI
%>
						<a href="#" alt="値割引明細入力へ" id="linkNewaribiki" class="link">値割引明細入力へ</a>
<%
					case P_CON_NAIYOU_SIHARAI
%>
						<a href="#" alt="支払内訳入力へ" id="linkShiharai" class="link">支払内訳入力へ</a>
<%
					end select
				End If
			end if
%>
		</td></tr>
	</table>
<%
        End Select
%>
	<input type="hidden" id="hidTaishoubi" value="<%=apstrReqHeader%>">
	<input type="hidden" id="hidTaishoubi_KigyouTenpo" value="<%=Join(apTaishoubi_KigyouTenpo,",")%>">
	<input type="hidden" id="hidTaishoubi_Meisai" value="<%=Join(apTaishoubi_Meisai,",")%>">
<script type="text/javascript">
    //=================================================
    // 画面ロード時
    //=================================================
    $(function () {

		//画面遷移時
	 	if ($("#hidselTenpo_meisai").val() != undefined){
	 	    $("#selTenpo_meisai").val($("#hidselTenpo_meisai").val());
	 	}

		//ボタン表示制御
		asjControlButtondisplay();

		if ($("#selTenpo_meisai").is(':visible')){
			var sel = document.getElementById("selTenpo_meisai");
			if (sel.length==1){
				$("#btnPrevData").hide();
				$("#btnNextData").hide();
			}
		}else{
			$("#btnPrevData").hide();
			$("#btnNextData").hide();
		}

	 	//出力内容が総合計の時はジーザー企業名、全データ出力を表示しない
 		if ("<%= request("Shuturyoku") %>" == "<%= P_CON_SHUTURYOKU_GOUKEI %>"){
 			$("#trZeeZorKigyoumei").hide();
 			$("#btnPDFAll").hide();
 		}
	 	
		//明細ロード
		asjGetMeisai();
		
        //店舗名変更時
        $("#selTenpo_meisai").change(function () {
			asjControlButtondisplay();
			//選択した店舗データを取得
			asjGetMeisai();
        }).bind('keyup keydown', function() {
			$("#selTenpo_meisai").change();
		});

        //前のデータボタン押下時
        $("#btnPrevData").click(function () {
            $("#selTenpo_meisai").get(0).selectedIndex = $("#selTenpo_meisai").get(0).selectedIndex - 1
            $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
            $("#idSearchLayer").attr("alt","出力条件を表示します");
			asjControlButtondisplay();
			asjGetMeisai();
        });

        //次のデータボタン押下時
        $("#btnNextData").click(function () {
            $("#selTenpo_meisai").get(0).selectedIndex = $("#selTenpo_meisai").get(0).selectedIndex + 1
            $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
            $("#idSearchLayer").attr("alt","出力条件を表示します");
			asjControlButtondisplay();
			asjGetMeisai();
        });

        //全店舗PDF出力ボタン押下時
        $("#btnPDFAll").click(function () {
			//ボタン非表示
			asjDisplayProcessing(false,false,false);
			//Ajax処理
            $("#divMeisaiForPDF").load("../tar830/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFALL %>
				,CreateDate		: "<%= apstrSysDate %>"
				,hidPage		: csGetCookie('hidPage')
				,hidDate		: csGetCookie('hidDate')
				,hidTime		: csGetCookie('hidTime')
				}
			, function(text, status) {asjExecute_CallBack(text, status);
			})
        });

        //選択店舗PDF出力ボタン押下時
        $("#btnPDFSELECT").click(function () {
        
			//ボタン非表示
			asjDisplayProcessing(false,false,false);
			
			var jTenpoCD
			if ($("#selTenpo_meisai").is(':visible')){
				jTenpoCD = $("#selTenpo_meisai option:selected").val()
			}else{
				jTenpoCD = $("#selTenpo_meisai").val()
			}
			
			//Ajax処理
            $("#divMeisaiForPDF").load("../tar830/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFSELECT %>
				,TenpoCD		: jTenpoCD
				,CreateDate		: "<%= apstrSysDate %>"
				,hidPage		: csGetCookie('hidPage')
				,hidDate		: csGetCookie('hidDate')
				,hidTime		: csGetCookie('hidTime')
				}
			, function(text, status) {asjExecute_CallBack(text, status);
			})
        });

        //売上入力へ
        $("#linkUriage").click(function () {
			document.frmKensaku.action = "../taf100/default.asp";
			document.frmKensaku.submit();
		})

        //値割引明細入力へ
        $("#linkNewaribiki").click(function () {
			document.frmKensaku.action = "../taf840/default.asp";
			document.frmKensaku.submit();
		})

        //支払内訳入力へ
        $("#linkShiharai").click(function () {
			document.frmKensaku.action = "../taf840/default.asp";
			document.frmKensaku.submit();
		})
    })

//=================================================
// ボタン表示制御
//=================================================
function asjControlButtondisplay(){
	var sel = document.getElementById("selTenpo_meisai");
	switch ($("#selTenpo_meisai").get(0).selectedIndex){
	case 0:
		$("#btnPrevData").hide();
		$("#btnNextData").show();
		break;
	case sel.length-1:
		$("#btnPrevData").show();
		$("#btnNextData").hide();
		break;
	default:
		$("#btnPrevData").show();
		$("#btnNextData").show();
		break;
	}
}

//=================================================
// 明細ロード
//=================================================
function asjGetMeisai(){
	var jTenpoCD

	if ($("#selTenpo_meisai").is(':visible')){
		jTenpoCD = $("#selTenpo_meisai option:selected").val()
	}else{
		jTenpoCD = $("#selTenpo_meisai").val()
	}

	//総合計選択時はリンクは表示しない
	if ($("#selTenpo_meisai").val() == 9999999999999){
		$(".link").hide();
	}else{
		$(".link").show();
	}
	
	//検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
	asjSetCookieForPageMove(<%= P_CON_PHASE_CHANGEPAGE %>);
	
    //ボタン非表示
    asjDisplayProcessing(false,true,false);

	//Ajax処理
	$("#divMeisai_meisai").load("../tar830/crw.asp"
		, {
		processing		: <%= P_CON_PHASE_CHANGEPAGE %>
		,TenpoCD		: jTenpoCD
		,CreateDate		: "<%= apstrSysDate %>"
		,Naiyou			: "<%= Request("Naiyou") %>"
		,selKigyoList	: "<%= request("selKigyoList") %>"
		}
		, function(text, status) {
		    if (asjExecute_CallBack(text, status)){
		 		if (text.indexOf("<%= MSG_INF007 %>") == -1){
					//詳細分析ボタン表示
	 				$("#imgDetail").show();
		 		}
			}
	 		//ie6で画面遷移から戻ってきた時に店舗selectが残るので開いて閉じる
	 		$("#divKensaku").toggle();
	 		$("#divKensaku").toggle();
		}		
	)
}
</script>
<%
End Sub

'************************************************************************
'*  関数名　: afGetShuturyokuNaiyou
'*  機能概要: 出力内容取得
'*  引数　　: なし
'*  戻り値　: 出力内容
'*  備考　　:
'*  更新履歴: Rev.11.7.13 新規作成 by 田坂
'************************************************************************
Function afGetShuturyokuNaiyou()
	'出力内容
	select case Cint(Request("Naiyou"))
	case P_CON_NAIYOU_NEWARIBIKI
		afGetShuturyokuNaiyou = "値割引明細"
	case P_CON_NAIYOU_SIHARAI
		afGetShuturyokuNaiyou = "支払内訳"
	end select
End Function

'************************************************************************
'*  関数名　: afGetTenpo
'*  機能概要: 検索結果店舗取得
'*  引数　　: rTenpoDataTbl：結果が格納される配列
'*			: rTenpoDataCnt：検索結果レコード数 
'*  備考　　:
'*  更新履歴: Rev.11.7.13 新規作成 by 田坂
'*          : Rev 21.6.10   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
Function afGetTenpo(ByRef rTenpoDataTbl,ByRef rTenpoDataCnt)
	Dim xSql
	Dim xResult
	Dim xTblNm

	'店舗名称の取得ﾃｰﾌﾞﾙを設定
	Select Case SESSION("PROCID")
    Case P_CON_PROGRAM_ID_HONBU
		xTblNm = "MT_店舗選択表示"
	Case P_CON_PROGRAM_ID_SEE
		xTblNm = "MT_店舗選択表示_See"
	Case P_CON_PROGRAM_ID_SOR
		xTblNm = "MT_店舗選択表示_Sor"
	Case P_CON_PROGRAM_ID_SVR
		xTblNm = "MT_店舗選択表示_Svr"
	End Select

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     RIGHT ('0000000' + CONVERT(VARCHAR, W.企業CD), 8) + RIGHT ('0000' + CONVERT(VARCHAR, W.店舗CD), 5) 企業店舗CD"
	xSql = xSql & "     , CASE W.店舗CD "
	xSql = xSql & "         WHEN '99999' THEN '★総合計★' "
	xSql = xSql & "         ELSE M.表示名称 "
	xSql = xSql & "         END "
	xSql = xSql & "     , ISNULL(M.表示順, 999) "
	xSql = xSql & " FROM"
	xSql = xSql & "     ( "
	xSql = xSql & "             " & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0,apstrKiten, apstrSelKigyoCd, apstrTenpoData)
	xSql = xSql & "         UNION "
	xSql = xSql & "         SELECT"
	xSql = xSql & "             E.企業CD"
	xSql = xSql & "             , E.店舗CD"
	xSql = xSql & "         FROM"
	xSql = xSql & "             SVA_値割引明細支払内訳 E "
	xSql = xSql & "         WHERE"
	xSql = xSql & "             E.作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "             AND E.AspitId = '" & CStr(Session("AspitId")) & "'"
	xSql = xSql & "     ) W "
	xSql = xSql & "     LEFT JOIN " & xTblNm & " M"
	xSql = xSql & "         ON W.企業CD = M.表示企業CD "
	xSql = xSql & "         AND W.店舗CD = M.表示店舗CD "
	xSql = xSql & "         AND ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	
	Select Case SESSION("PROCID")
	Case P_CON_PROGRAM_ID_SVR
		xSql = xSql & "         AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrSvrUserId & "' "
	end select
	
	Select Case Cint(Request("Shuturyoku"))
	Case P_CON_SHUTURYOKU_GOUKEI
		xSql = xSql & " WHERE W.店舗CD = 99999 "
	end select
	
	'総合計出力対象の場合、ｾﾚｸﾄﾎﾞｯｸｽ選択肢に「総合計」追加
    Select Case CInt(Request("Shuturyoku"))
    Case P_CON_SHUTURYOKU_ALL
		xSql = xSql & " UNION ( SELECT '9999999999999','★総合計★','999') "
    End Select
	
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     ISNULL(M.表示順, 999)"

	'SQL実行
	xResult = cfMkArraySearchData(xSql,rTenpoDataCnt,rTenpoDataTbl,false)
	Select Case xResult
		Case SQL_NG
			Call asOutputLogTxt("afGetTenpo","crw.asp",xSql,"")
			asErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
		Case SQL_DATA_NONE
			asErrorHTML(P_CON_ERR_NODATA)
			Exit Function
	End Select
		
	afGetTenpo = True

End Function

'************************************************************************
'*  関数名　　: asCreateHtml_Meisai
'*  機能概要　: 明細HTML生成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'************************************************************************
Sub asCreateHtml_Meisai()
Dim xMeisaiDataTbl()
Dim xMeisaiDataCnt
Dim xIdx
Dim xKigyoumei
Dim xTempKubun
Dim xKubunkei_Kaisuu
Dim xKubunkei_Kingaku
Dim xGoukei_Kaisuu
Dim xGoukei_Kingaku
Dim xBackColorIdx
Dim xTaishoubi
Dim xAllDataCount	

	Select Case SESSION("PROCID")
    Case P_CON_PROGRAM_ID_SEE,P_CON_PROGRAM_ID_SOR
		if Request("TenpoCD") = 9999999999999 then
			xKigyoumei = afGetKigyouNM(request("selKigyoList"))
		else
			xKigyoumei = afGetKigyouNM(left(Request("TenpoCD"),8))
		end if
%>
		<script type="text/javascript">
				$("#kigyoumei").text('<%=xKigyoumei%>');
		</script>
<%
	End Select

	if not afGetMeisaiData(xMeisaiDataTbl,xMeisaiDataCnt) then
		exit sub
	end if
%>
			<script type="text/javascript">
				var tempArrayTaishoubi = new Array();
				var tempArrayTenpoKigyou = new Array();
				tempArrayTaishoubi = $("#hidTaishoubi_Meisai").val().split(",");
				tempArrayTenpoKigyou = $("#hidTaishoubi_KigyouTenpo").val().split(",");
				if (jQuery.inArray('<%=Request("TenpoCD")%>', tempArrayTenpoKigyou) != -1){
					$("#taishoubi").text(tempArrayTaishoubi[jQuery.inArray('<%=Request("TenpoCD")%>', tempArrayTenpoKigyou)]);
				}else{
					$("#taishoubi").text($("#hidTaishoubi").val());
				}
			</script>
<%
	if xMeisaiDataCnt = 0 then
		if not afGetAllDataCount(xAllDataCount) then
			exit sub
		end if
		if Request("TenpoCD") = 9999999999999 then
			if 0 < xAllDataCount then
%>
				<script type="text/javascript">
					$("#btnPDFAll").show();
					$("#btnPDFSELECT").hide();
//					$("#taishoubi").text($("#hidTaishoubi").val());
					$("#taishoubi").text("");
				</script>
<%
				asErrorHTML(P_CON_ERR_TAISHOKIKAN)
			else
%>
				<script type="text/javascript">
					$("#btnPDFAll").hide();
					$("#btnPDFSELECT").hide();
					$("#taishoubi").text($("#hidTaishoubi").val());
				</script>
<%
				asErrorHTML(P_CON_ERR_NODATA)
			end if
		else
			if 0 < xAllDataCount then
%>
				<script type="text/javascript">
					$("#btnPDFAll").show();
					$("#btnPDFSELECT").hide();
				</script>
<%
			else
%>
				<script type="text/javascript">
					$("#btnPDFAll").hide();
					$("#btnPDFSELECT").hide();
				</script>
<%
			end if
			asErrorHTML(P_CON_ERR_NODATA)
		end if
		Exit sub
	else
%>
		<script type="text/javascript">
			$("#btnPDFAll").show();
			$("#btnPDFSELECT").show();
		</script>
<%

		xTaishoubi=xMeisaiDataTbl(0,0)
		
	end if
%>
<!-- 明細 -->
	<table class="tbl_radius tbl_shadow tbl_center tableMeisai">
        <col width="60px">
        <col width="120px">
        <col width="200px">
        <col width="63px">
        <col width="105px">
        <thead>
	        <tr><td colspan="2">■<%=afGetShuturyokuNaiyou()%></td></tr>
	        <tr>
	            <td class="cell_header cell_center">コード</td>
	            <td class="cell_header cell_center">区分</td>
	            <td class="cell_header cell_center">名称</td>
	            <td class="cell_header cell_center">回数</td>
	            <td class="cell_header cell_center">金額</td>
            </tr>
        </thead>
        <tbody>
<%
			xTempKubun = xMeisaiDataTbl(2,0)
			xKubunkei_Kaisuu = 0
			xKubunkei_Kingaku = 0
			xBackColorIdx = 0
			for xIdx = 0 To xMeisaiDataCnt
				if afOutputKubunkei(xIdx , xMeisaiDataCnt , xTempKubun , xMeisaiDataTbl) then
%>
	        <tr>
	            <td class="cell_header cell_center" colspan="2">区分計</td>
	            <td class="sub_cell_field cell_center"></td>
	            <td class="sub_cell_field cell_right"><%=afFormatNumber(xKubunkei_Kaisuu)%></td>
	            <td class="sub_cell_field cell_right"><%=afFormatNumber(xKubunkei_Kingaku)%></td>
            </tr>
<%
					if xIdx = xMeisaiDataCnt then
						exit for
					else
						xTempKubun = xMeisaiDataTbl(2,xIdx)
						xKubunkei_Kaisuu = 0
						xKubunkei_Kingaku = 0
					end if 
					xBackColorIdx = 0
				end if
%>
	        <tr>
	            <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=cfIIf(xMeisaiDataTbl(1,xIdx)="999999999","－",xMeisaiDataTbl(1,xIdx))%></td>
	            <td class="BackColor<%=xBackColorIdx mod 2%> cell_center"><%=xMeisaiDataTbl(2,xIdx)%></td>
	            <td class="BackColor<%=xBackColorIdx mod 2%> cell_center"><%=xMeisaiDataTbl(3,xIdx)%></td>
	            <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(4,xIdx))%></td>
	            <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(5,xIdx))%></td>
            </tr>
<%
				xBackColorIdx = xBackColorIdx + 1
				xKubunkei_Kaisuu = xKubunkei_Kaisuu + Clng(xMeisaiDataTbl(4,xIdx))
				xKubunkei_Kingaku = xKubunkei_Kingaku + Clng(xMeisaiDataTbl(5,xIdx))
				xGoukei_Kaisuu = xGoukei_Kaisuu + Clng(xMeisaiDataTbl(4,xIdx))
				xGoukei_Kingaku = xGoukei_Kingaku + Clng(xMeisaiDataTbl(5,xIdx))
			next
%>
        </tbody>
        <tfoot>
	        <tr>
	            <td class="cell_header cell_center" colspan="2">合計</td>
	            <td class="sub_cell_field cell_center"></td>
	            <td class="sub_cell_field cell_right"><%=afFormatNumber(xGoukei_Kaisuu)%></td>
	            <td class="sub_cell_field cell_right"><%=afFormatNumber(xGoukei_Kingaku)%></td>
            </tr>
        </tfoot>
    </table>
<script type="text/javascript">
    //=================================================
    // 画面ロード時
    //=================================================
    $(function () {

        //明細に交互に色を付ける
        $('.BackColor0').addClass("cell_field_odd");
        $('.BackColor1').addClass("cell_field_even");

		$("#taishoubi").text('<%=xTaishoubi%>');
    })
</script>
<%
End Sub

'************************************************************************
'*  関数名　: afOutputKubunkei
'*  機能概要: 区分計出力判断
'*  引数　　: vIdx：
'*			: vMeisaiDataCnt：
'*			: vTempKubun：
'*			: vMeisaiDataTbl：
'*  戻り値　: True:区分計出力する、False:区分計出力しない
'*  備考　　:
'*  更新履歴: Rev.11.7.13 新規作成 by 田坂
'************************************************************************
Function afOutputKubunkei(ByVal vIdx,ByVal vMeisaiDataCnt,ByVal vTempKubun ,ByVal vMeisaiDataTbl)
	if vIdx = vMeisaiDataCnt then
		afOutputKubunkei = true
		exit function
	end if
	
	if vTempKubun <> vMeisaiDataTbl(2,vIdx) then
		afOutputKubunkei = true
		exit function
	end if
	
	afOutputKubunkei = false
	
End Function

'************************************************************************
'*  関数名　: afGetMeisaiData
'*  機能概要: 明細表示用データ取得
'*  引数　　: rMeisaiDataTbl：結果が格納される配列
'*			: rMeisaiDataCnt：検索結果レコード数 
'*  戻り値　: True:成功、False:失敗
'*  備考　　:
'*  更新履歴: Rev.11.7.13 新規作成 by 田坂
'*          : Rev 21.6.10   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
Function afGetMeisaiData(ByRef rMeisaiDataTbl,ByRef rMeisaiDataCnt)
	Dim xSql
	Dim xResult

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "      A.対象期間"
	xSql = xSql & "     , A.コード"
	xSql = xSql & "     , ISNULL(A.区分名,'') 区分名"
	xSql = xSql & "     , A.名称"
	xSql = xSql & "     , A.回数"
	xSql = xSql & "     , A.金額 "
	xSql = xSql & " FROM"
	xSql = xSql & "     SVA_値割引明細支払内訳 A "
	xSql = xSql & " WHERE"
	xSql = xSql & "     A.作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "     AND A.AspitId = '" & CStr(Session("AspitId")) & "'"
	xSql = xSql & "     AND RIGHT ('0000000' + CONVERT(VARCHAR, A.企業CD), 8) + RIGHT ('0000' + CONVERT(VARCHAR, A.店舗CD), 5) = '" & Request("TenpoCD") & "'"
	xSql = xSql & "     AND A.KEYCD = " & Request("Naiyou")
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     区分名"
	xSql = xSql & "     , A.コード"

	'SQL実行
	xResult = cfMkArraySearchData(xSql,rMeisaiDataCnt,rMeisaiDataTbl,false)
	Select Case xResult
		Case SQL_NG
			Call asOutputLogTxt("afGetMeisaiData","crw.asp",xSql,"")
			asErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
	End Select
	
	afGetMeisaiData = True

End Function

'************************************************************************
'*  関数名		: afGetKigyouNM
'*  機能概要	: 企業略称を取得
'*  引数		: vKigyouCD：企業CD
'*  戻り値		: 企業名称
'*  備考		:
'*  更新履歴	: Rev.11.7.13 新規作成 by 田坂
'************************************************************************
Function afGetKigyouNM(ByVal vKigyouCD)
	Dim xSql
	Dim xResult
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     企業略称 "
	xSql = xSql & " FROM"
	xSql = xSql & "     M_企業 "
	xSql = xSql & " WHERE"
	xSql = xSql & "     企業CD = " & vKigyouCD

	'SQL実行
	xResult = ""
	Select Case cfGetSearchData(xSql,xResult,false)
		Case SQL_NG
			Call asOutputLogTxt("afGetKigyouNM","crw.asp",xSql,"")
			Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
	End Select

	afGetKigyouNM = xResult
	
End Function

'************************************************************************
'*  関数名		: afFormatNumber
'*  機能概要	: 数値をカンマ区切りにする
'*  引数		: vNumber：数値
'*  戻り値		: カンマ区切りの数値
'*  備考		:
'*  更新履歴	: Rev.11.7.13 新規作成 by 田坂
'************************************************************************
Function afFormatNumber(vNumber)
	if IsNull(vNumber) then
		afFormatNumber = vNumber
		exit function
	end if

	afFormatNumber = FormatNumber(ccur(vNumber),0,-1,0,-1)
End Function

'************************************************************************
'*  関数名		: afGetHyoujijun
'*  機能概要	: 表示順を取得
'*  引数		: 無し
'*  戻り値		: 企業名称
'*  備考		:
'*  更新履歴	: Rev.11.7.13 新規作成 by 田坂
'************************************************************************
Function afGetHyoujijun()
	Dim xSql
	Dim xResult
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     表示順 "
	xSql = xSql & " FROM"
	xSql = xSql & "     MT_店舗選択表示 "
	xSql = xSql & " WHERE"
	xSql = xSql & "     ﾛｸﾞｵﾝ企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND 表示店舗CD = " & Session("wk_BrcCD")

	'SQL実行
	xResult = ""
	Select Case cfGetSearchData(xSql,xResult,true)
		Case SQL_NG
			Call asOutputLogTxt("afGetHyoujijun","crw.asp",xSql,"")
			Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
	End Select

	afGetHyoujijun = xResult
	
End Function

'************************************************************************
'*  関数名　: afGetAllDataCount
'*  機能概要: データ数取得
'*  引数　　: rMeisaiDataCnt：検索結果レコード数 
'*  備考　　:
'*  更新履歴: Rev.11.8.20 新規作成 by 田坂
'*          : Rev 21.6.10   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
Function afGetAllDataCount(ByRef rMeisaiDataCnt)
	Dim xSql
	Dim xResult
	Dim xMeisaiDataCnt
	Dim xMeisaiDataTbl()

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     COUNT('X') "
	xSql = xSql & " FROM"
	xSql = xSql & "     SVA_値割引明細支払内訳 S "
	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_SEARCH
		xSql = xSql & "     WHERE S.作成日時 = '" & apstrSysDate & "'"
    Case Else
		xSql = xSql & "     WHERE S.作成日時 = '" & Request("CreateDate") & "'"
	End Select
	xSql = xSql & "   AND S.AspitId = '" & CStr(Session("AspitId")) & "'"

	'SQL実行
	xResult = cfMkArraySearchData(xSql,xMeisaiDataCnt,xMeisaiDataTbl,false)
	Select Case xResult
		Case SQL_NG
			Call asOutputLogTxt("afGetAllDataCount","crw.asp",xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			asErrorHTML()
			Exit Function
	End Select
	
	rMeisaiDataCnt = xMeisaiDataTbl(0,0)
	
	afGetAllDataCount = True

End Function

'************************************************************************
'*	関数名			: Function afDelNewaribikiMeisaiData
'*	機能概要		: SVA_値割引明細支払内訳データ削除
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev.21.6.9 新規作成 by 倉元
'************************************************************************
Function  afDelWork_NewaribikiMeisai()
    Dim xSql
    Dim xCnt
	Dim xParameterList
    Dim xResult

	afDelWork_NewaribikiMeisai = False
	
    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "FROM SVA_値割引明細支払内訳 "
	xSql = xSql & "WHERE 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "  AND AspitId = ?"
	Call xParameterList.AddVarchar(CStr(Session("AspitId")), 60)      'AspitId, varchar(60)

	'SQL実行
    xResult = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afDelWork_NewaribikiMeisai(crw.asp)", SESSION("PROCID"), False)
	Select Case xResult
		Case SQL_NG
			Call asOutputLogTxt("afGetAllDataCount","crw.asp",xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			asErrorHTML()
			Exit Function
	End Select
	
	afDelWork_NewaribikiMeisai = True

End Function

%>
