<%@ Language=VBScript %>
<%option explicit%>
<%Response.Buffer = TRUE%> 
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名: crw.asp
'*  機能概要　: レポートのプレビュー画面を作成
'*  備考　　　:
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
'*            : Rev 14.10.21 includeファイルの変更  by 末永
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	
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
	'企業・業態ループ処理用変数
	Dim aparrKigyoGyotaiTbl()	'表示企業/業態情報配列
	Dim apintKigyoGyotaiCnt		'表示企業/業態配列件数
	Dim apstrLoopKigyoCd		'企業CD
	Dim apstrLoopGyotaiCd		'業態CD
	Dim apstrLoopTenpoCdCSV		'店舗CD(カンマ区切り)
	Dim apintLoopKessanD		'決算日
	Dim apintLoopKessanM		'決算月
	Dim apintLoopFlgGetudo		'月度ﾌﾗｸﾞ
	Dim apintLoopFlgNendo		'年度ﾌﾗｸﾞ
	Dim apstrLoopKigyoNm		'検索対象企業名称
	Dim aparrLoopOutSort(47,0)	'時間表示順位
	Dim apintLoopBunseki		'分析時間単位
	Dim apintLoopOutTimeKbn		'出力時間区分
	Dim apstrLoopDateFrom		'明細対象期間FROM(日付)
	Dim apstrLoopDateTo			'明細対象期間TO(日付)
	Dim apintLoopFlgRuikei		'累計表示ﾌﾗｸﾞ(年度、月度をまたぐ場合は非表示 0:非表示,0以外:表示)
	Dim apstrLoopRuikeiDateFrom	'累計対象期間FROM
	Dim apstrLoopRuikeiDateTo	'累計対象期間TO
	
	
	
	Dim apWkJikanTai()			'時間帯マスタ(比較用)
	
	

	Dim apintFcKbn              'FC区分
	Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	Dim apstrKiten              '基点日
	Dim apstrSelKigyoCd			'選択企業コード
	Dim apstrTenpoData			'店舗選択
	Dim apintTenpoKbn			'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	
	
	'主処理
	Call asMain

'************************************************************************
'*	関数名	  : asMain 
'*	機能概要  : メイン
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.29 新規作成 by 田坂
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
	
	'引継企業CD
	If apintFcKbn = 1 Then
		'FCｼﾞｰ機能
		apFcOwnerKigyoCd = Session("wk_ComCD")		'FCｵｰﾅｰ企業
	End If
	
	apstrSvrUserId   = Session("LogonId")			'ﾛｸﾞｲﾝﾕｰｻﾞｰID

    apintTenpoKbn	 = Session("Wk_ComType")
	
	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_CHANGEPAGE
	    '----------------------------------------------
	    '　明細HTML生成
	    '----------------------------------------------
        Call asCreateHtml_Meisai
        exit sub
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

	Select Case Cint(Request("Shuturyoku"))
    Case P_CON_SHUTURYOKU_GOUKEI,P_CON_SHUTURYOKU_ALL
		if Cstr(apintTenpoKbn) <> CON_TENPO then
			apblnFlgSummary = true
		end if
	end select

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
		apstrReqToY = apstrReqFromY
		apstrReqToM = apstrReqFromM
		apstrReqToD = apstrReqFromD
	End Select

	'From-Toが同じ場合、明細表示はひとつにする
	If apstrReqDateFrom = apstrReqDateTo Then
		apstrReqHeader = Left(apstrReqHeader,Instr(apstrReqHeader,"～")-1)
		Select Case apintReqJyoken
		Case 3 '年月日指定時は曜日を追加
			apstrReqHeader = apstrReqHeader & afGetWeekDay(apstrReqDateFrom)
		end select
	end if
	
	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	If Not(cfConnectDatabase) Then
        Call asOutputLogTxt("asMain","crw.asp","","DB接続ｴﾗｰ")
		Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Exit Sub
	End If
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If

	'----------------------------------------------
	'　売上基本マスタの存在チェック
	'----------------------------------------------
	If Not afCheckUriageKihonMaster() Then
		Call asErrorHTML(apintErrCd)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'----------------------------------------------
	'　実績データの存在チェック
	'----------------------------------------------
	If Not afGetMeisai() Then
		Call asErrorHTML(apintErrCd)
		Call cfCloseDatabase
		Exit Sub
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
	'　企業・業態毎ループでワーク登録処理実行
	'----------------------------------------------
	Dim xPrevBunseki		'前処理の分析時間単位
	Dim xPrevOutPut			'前処理の出力時間単位
	Dim xPrevOutSort(47,0)	'前処理の出力順(0～47)
	Dim xstrPrevDateFrom	'前処理の対象日付FROM
	Dim xstrPrevDateTo		'前処理の対象日付TO
	'▽▽▽▽▽ 企業/業態分ループ - ここから ▽▽▽▽▽
	For xIdx = 0 To UBound(aparrKigyoGyotaiTbl, 2)
		
		'前処理のデータを格納
		If xIdx <> 0 Then
			xPrevBunseki = apintLoopBunseki
			xPrevOutPut  = apintLoopOutTimeKbn
			For xCol = 0 To 47
				xPrevOutSort(xCol, 0) = aparrLoopOutSort(xCol, 0)
			Next
			xstrPrevDateFrom = apstrLoopDateFrom
			xstrPrevDateTo   = apstrLoopDateTo
		End If
		
		'処理用変数に値を格納
		apstrLoopKigyoCd    = aparrKigyoGyotaiTbl(0, xIdx)
		apstrLoopGyotaiCd   = aparrKigyoGyotaiTbl(1, xIdx)
		apstrLoopTenpoCdCSV = aparrKigyoGyotaiTbl(2, xIdx)
		apintLoopKessanD    = CInt(aparrKigyoGyotaiTbl(3, xIdx))
		apintLoopKessanM    = CInt(aparrKigyoGyotaiTbl(4, xIdx))
		apintLoopFlgGetudo  = CInt(aparrKigyoGyotaiTbl(5, xIdx))
		apintLoopFlgNendo   = CInt(aparrKigyoGyotaiTbl(6, xIdx))
		apstrLoopKigyoNm    = aparrKigyoGyotaiTbl(7, xIdx)
		
		For xCol = 0 To 47
			aparrLoopOutSort(xCol, 0) = aparrKigyoGyotaiTbl((xCol + 8), xIdx)
		Next
		apintLoopBunseki    = CInt(aparrKigyoGyotaiTbl(56,xIdx))
		apintLoopOutTimeKbn = CInt(aparrKigyoGyotaiTbl(57,xIdx))
		
		'初回時と企業CDブレイク時、日付を取得(apstrLoopDateFrom、apstrLoopDateTo)
		If xIdx = 0 Then
			If Not afGetHiduke() Then
				Exit Sub
			End If
		Else
			If Cstr(aparrKigyoGyotaiTbl(0, (xIdx - 1))) <> Cstr(apstrLoopKigyoCd) Then
				If Not afGetHiduke() Then
					Exit Sub
				End If
			End If
		End If
		
		'合計表示判断
		If (apblnFlgSummary = True) And (xIdx <> 0) Then
			'出力順が異なる場合、合計は出力しない
			For xCol = 0 To 47
				If CInt(aparrLoopOutSort(xCol, 0)) <> CInt(xPrevOutSort(xCol, 0)) Then
					apblnFlgSummary = False
					Exit For
				End If
			Next
			'分析時間単位・出力時間単位が異なる場合、合計は出力しない
			If (CInt(xPrevBunseki) <> apintLoopBunseki) Or (CInt(xPrevOutPut) <> apintLoopOutTimeKbn) Then
				apblnFlgSummary = False
			End If
			'対象期間が異なる場合、合計は出力しない
			If (xstrPrevDateFrom <> apstrLoopDateFrom) Or (xstrPrevDateTo <> apstrLoopDateTo) Then
				apblnFlgSummary = False
			End If
		End If
			
		'WKデータ作成
		If Not asWkCreate() Then
			Call asErrorHTML(apintErrCd)
			Call cfCloseDatabase
			Exit Sub
		End If
			
	Next
	'△△△△△ 企業/業態分ループ - ここまで △△△△△
	
	'----------------------------------------------
	'　合計データをワークに登録
	'----------------------------------------------
	If apblnFlgSummary Then
		If Not afTotalSQL() Then
			Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Call cfCloseDatabase
			Exit Sub
		End If
	else
		Select Case CInt(Request("Shuturyoku"))
		Case P_CON_SHUTURYOKU_GOUKEI
			Call asErrorHTML(P_CON_ERR_TOTAL)
			Call cfCloseDatabase
			exit sub
		End Select
	End If
	
	'----------------------------------------------
	'　ワークデータを帳票ワークテーブルに移動
	'----------------------------------------------
	If Not afInsertSvaWk() Then
		Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'----------------------------------------------
	'　累計のみのレコードを削除
	'----------------------------------------------
	If Not afDeleteSvaWk() Then
		Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Call cfCloseDatabase
		Exit Sub
	End If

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
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
'************************************************************************
Function afGetDispKigyoInfo()
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xarrTempTbl()
	Dim xintTempCnt
	
On Error Resume Next
	
	afGetDispKigyoInfo = False
	
	'表示対象企業取得(業態単位)
	xSql = ""
	xSql = xSql & "SELECT M_企業.企業CD"
	xSql = xSql & "     , M_店舗.業態CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.決算月"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.企業略称"
	For xIdx = 0 To 47
		xSql = xSql & "     , IsNull(M_売上業態基本.出力順" & CStr(xIdx) & ", M_売上基本.出力順" & CStr(xIdx) & ") AS 出力順" & CStr(xIdx)
	Next
	xSql = xSql & "     , IsNull(M_売上業態基本.分析時間単位, M_売上基本.分析時間単位) AS 分析時間単位"
	xSql = xSql & "     , IsNull(M_売上業態基本.出力時間区分, M_売上基本.出力時間区分) AS 出力時間区分"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_売上業態基本"
	xSql = xSql & "    ON M_店舗.企業CD = M_売上業態基本.企業CD"
	xSql = xSql & "   AND M_店舗.業態CD = M_売上業態基本.業態CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_売上基本"
	xSql = xSql & "    ON M_店舗.企業CD = M_売上基本.企業CD"

	'店舗絞込み
	xSql = xSql & " INNER JOIN ("
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, "", apstrSelKigyoCd, apstrTenpoData)
	xSql = xSql & " ) WK_選択店舗 "
	xSql = xSql & " ON "
	xSql = xSql & "     M_店舗.企業CD = WK_選択店舗.企業CD "
	xSql = xSql & " AND M_店舗.店舗CD = WK_選択店舗.店舗CD "

	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業.企業CD"
	xSql = xSql & "     , M_店舗.業態CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
		Case SQL_NG
            Call asOutputLogTxt("afGetDispKigyoInfo","crw.asp",xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 0
			Exit Function
	End Select
	
	'取得データを企業、業態別に分類しながら配列にセット
	apintKigyoGyotaiCnt = 0
	For xIdx = 0 To (xintTempCnt - 1)
		If xIdx = 0 Then
			'初回時、データセット
			Redim aparrKigyoGyotaiTbl(57, 0)
			For xJdx = 0 To 57
				aparrKigyoGyotaiTbl(xJdx, 0) = xarrTempTbl(xJdx, 0)
			Next
			apintKigyoGyotaiCnt = 1
		Else
			'２回目以降、企業/業態ブレイクを監視
			If (Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx)))) _
					Or (Trim(CStr(xarrTempTbl(1, xIdx - 1))) <> Trim(CStr(xarrTempTbl(1, xIdx)))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoGyotaiTbl(57, apintKigyoGyotaiCnt)
				For xJdx = 0 To 57
					aparrKigyoGyotaiTbl(xJdx, apintKigyoGyotaiCnt) = xarrTempTbl(xJdx, xIdx)
				Next
				apintKigyoGyotaiCnt = apintKigyoGyotaiCnt + 1
			Else
				'同一企業かつ業態の場合、店舗CDを追加
				aparrKigyoGyotaiTbl(2, (apintKigyoGyotaiCnt - 1)) = aparrKigyoGyotaiTbl(2, (apintKigyoGyotaiCnt - 1)) & "," & xarrTempTbl(2, xIdx)
			End If
		End If
	Next
	
	'正常終了
	afGetDispKigyoInfo = True
End Function

'************************************************************************
'*  関数名　　: afGetMeisai() 
'*  機能概要　: 明細存在チェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
'************************************************************************
Function afGetMeisai
	Dim xIdx
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xarrJissekiTblNm()
	Dim xarrItemNm()
	Dim xDataNoneTableCount
	
On Error Resume Next
	
	'チェック対象のテーブルを設定
	Select Case apintReqJyoken
		Case 1	'年度指定の場合
			Redim xarrJissekiTblNm(1)
			Redim xarrItemNm(1)
			xarrJissekiTblNm(0) = "A_月別時間売上F"
			xarrItemNm(0) = "売上年度"
			xarrJissekiTblNm(1) = "A_月別ﾒﾆｭｰF"
			xarrItemNm(1) = "売上年度"
			
		Case 2	'月度指定の場合
			Redim xarrJissekiTblNm(1)
			Redim xarrItemNm(1)
			xarrJissekiTblNm(0) = "A_月別時間売上F"
			xarrItemNm(0) = "売上年月"
			xarrJissekiTblNm(1) = "A_月別ﾒﾆｭｰF"
			xarrItemNm(1) = "売上年月"
			
		Case 3	'日指定の場合
			Redim xarrJissekiTblNm(1)
			Redim xarrItemNm(1)
			xarrJissekiTblNm(0) = "A_日別時間売上F"
			xarrItemNm(0) = "売上日"
			xarrJissekiTblNm(1) = "A_日別ﾒﾆｭｰF"
			xarrItemNm(1) = "売上日"
			If apstrReqDateFrom = apstrReqDateTo Then
				Redim Preserve xarrJissekiTblNm(2)
				Redim Preserve xarrItemNm(2)
				xarrJissekiTblNm(2) = "A_日別売上F"
				xarrItemNm(2) = "売上日"
			End If
		
	End Select
	
	
	'存在チェック
	xDataNoneTableCount = 0
	For xIdx = 0 To Ubound(xarrJissekiTblNm)
		xSql = ""
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "        M_企業.企業CD"
		xSql = xSql & "  FROM M_企業"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_店舗"
		xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
        xSql = xSql & " INNER JOIN"
        xSql = xSql & "       " & cfGetJissekiDataSubQuery(xarrJissekiTblNm(xIDx), apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
        xSql = xSql & "    ON M_店舗.企業CD = " & xarrJissekiTblNm(xIDx) & ".企業CD"
        xSql = xSql & "   AND M_店舗.店舗CD = " & xarrJissekiTblNm(xIDx) & ".店舗CD"

		'店舗絞込み
		xSql = xSql & " INNER JOIN ("
		xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, "", apstrSelKigyoCd, apstrTenpoData)
		xSql = xSql & " ) WK_選択店舗 "
		xSql = xSql & " ON "
		xSql = xSql & "     M_店舗.企業CD = WK_選択店舗.企業CD "
		xSql = xSql & " AND M_店舗.店舗CD = WK_選択店舗.店舗CD "

        xSql = xSql & " WHERE " & xarrItemNm(xIDx) & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"

		'SQL実行
		Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
			Case SQL_NG
                Call asOutputLogTxt("afGetMeisai","crw.asp",xSql,"")
				apintErrCd = P_CON_ERR_DATABASE_ERROR
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
				select case xIdx
				case 0,1
					xDataNoneTableCount = xDataNoneTableCount + 1
				end select
'				apintErrCd = 0
'				Exit Function
		End Select
		
		'時間別、メニュー別どちらかがあれば出力可
		if xDataNoneTableCount = 2 Then
			apintErrCd = 0
			Exit Function
		End if
	Next
	
	'正常終了
	afGetMeisai = True

End Function

'************************************************************************
'*  関数名　　: afGetHiduke
'*  機能概要　: 対象日付・累積日付を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
'************************************************************************
Function afGetHiduke()
	Dim xKessanM		'決算月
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
			'累計表示無し
			apintLoopFlgRuikei = 0
			'累計対象日FROM、TO
			apstrLoopRuikeiDateFrom = apstrReqDateFrom
			apstrLoopRuikeiDateTo = apstrReqDateTo
			
		Case 2	'年月度指定
			Call csGetGetudoDate(apstrReqDateFrom, apintLoopKessanD, apintLoopFlgGetudo, xDateF_F, xDateF_T)
			Call csGetGetudoDate(apstrReqDateTo, apintLoopKessanD, apintLoopFlgGetudo, xDateT_F, xDateT_T)
			xKessanM = Right("00" + CStr((apintLoopKessanM Mod 12) + 1), 2)
			
			'累計表示チェック
			If (cfGetNendo(apstrReqDateFrom, apintLoopKessanM, apintLoopFlgNendo) = cfGetNendo(apstrReqDateTo, apintLoopKessanM, apintLoopFlgNendo)) Then
				'明細対象期間FROMとTOが同年度の場合、累計表示有り
				apintLoopFlgRuikei = 1
			Else
				'明細対象期間FROMとTOが別年度の場合、累計表示無し
				apintLoopFlgRuikei = 0
			End If

			'累計対象日FROM、TO
			If (xKessanM <= apstrReqFromM) Or (xKessanM = "12") Then
				apstrLoopRuikeiDateFrom = apstrReqFromY & "/" & xKessanM
			Else
				apstrLoopRuikeiDateFrom = apstrReqFromY - 1 & "/" & xKessanM
			End If
			apstrLoopRuikeiDateTo = apstrReqToY & "/" & apstrReqToM
					      
		Case 3	'年月日指定
			xDateF_F = apstrReqDateFrom
			xDateT_T = apstrReqDateTo
			
			'累計表示チェック
			If (cfChangeNengetudo(apstrReqDateFrom, apintLoopKessanM, apintLoopKessanD, apintLoopFlgNendo, apintLoopFlgGetudo) _
					= cfChangeNengetudo(apstrReqDateTo, apintLoopKessanM, apintLoopKessanD, apintLoopFlgNendo, apintLoopFlgGetudo)) then
				'明細対象期間FROMとToが同年月度の場合、累計表示あり
				apintLoopFlgRuikei = 1
			Else
				'明細対象期間FROMとToが別年月度の場合、累計表示なし
				apintLoopFlgRuikei = 0
			End If
			
			'累計対象日FROM、TO
			If (apintLoopKessanD = P_CON_ERR_DATABASE_ERROR) Then
				apstrLoopRuikeiDateFrom = left(apstrReqDateFrom,8) & "01"
			Else
				If (Right(apstrReqDateFrom, 2) > Right("00" & CStr(apintLoopKessanD), 2)) Then
					apstrLoopRuikeiDateFrom = Left(apstrReqDateFrom, 8) & Right("00" & CStr(apintLoopKessanD), 2)
					apstrLoopRuikeiDateFrom = Left(apstrReqDateFrom, 8) & Right("00" & DatePart("d", DateAdd("d", 1, apstrLoopRuikeiDateFrom)), 2)
				Else
					apstrLoopRuikeiDateFrom = Left(apstrReqDateFrom, 8) & Right("00" & CStr(apintLoopKessanD), 2)
					apstrLoopRuikeiDateFrom = Left(apstrReqDateFrom, 8) & Right("00" & DatePart("d", DateAdd("d", 1, apstrLoopRuikeiDateFrom)), 2)
					apstrLoopRuikeiDateFrom = DatePart("yyyy", DateAdd("m", -1, apstrLoopRuikeiDateFrom)) & "/" & Right("00" & DatePart("m", DateAdd("m", -1, apstrLoopRuikeiDateFrom)), 2) & "/" & Right(apstrLoopRuikeiDateFrom, 2)
				End If
			End If
			apstrLoopRuikeiDateTo = apstrReqToY & "/" & apstrReqToM & "/" & apstrReqToD
			
	End Select
	
	'取得日付をセット
	apstrLoopDateFrom = xDateF_F
	apstrLoopDateTo = xDateT_T
	
	'正常終了
	afGetHiduke = True
End Function

'************************************************************************
'*  関数名　　: asWkCreate
'*  機能概要　: SQL文作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
'************************************************************************
Function asWkCreate()
	Dim xIdx
	Dim xRow
	Dim xSql
	Dim xDataCnt
	Dim xstrTblNmJikan		'時間別売上ﾃｰﾌﾞﾙ名
	Dim xstrTblNmMenu		'ﾒﾆｭｰ別売上ﾃｰﾌﾞﾙ名
	Dim xstrFieldNm			'検索日付ﾌｨｰﾙﾄﾞ
	Dim xarrJikanJskTbl()	'時間別売上データ
	Dim xarrJikantaiTbl()	'時間帯データ
	Dim	xstrJikanSort		'時間出力順
	Dim xstrJikanNm			'時間名称
	Dim xstrJikantaiSort	'時間帯出力順
	Dim xstrJikantaiNm		'時間帯名称
	
On Error Resume Next
	
	asWkCreate = False

	'◆ 使用するファイル名・フィールド名・対象日付・累計日付を取得 ◆
	Select Case apintReqJyoken
		Case 1	'年指定の場合
			xstrTblNmJikan  = "A_月別時間売上F"
			xstrTblNmMenu   = "A_月別ﾒﾆｭｰF"
			xstrFieldNm     = "売上年度"
		Case 2	'月指定の場合
			xstrTblNmJikan  = "A_月別時間売上F"
			xstrTblNmMenu   = "A_月別ﾒﾆｭｰF"
			xstrFieldNm	 = "売上年月"
		Case 3	'日指定の場合
			xstrTblNmJikan  = "A_日別時間売上F"
			xstrTblNmMenu   = "A_日別ﾒﾆｭｰF"
			xstrFieldNm     = "売上日"
	End Select
	
'時間別売上集計　☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆

    xSql = ""
	xSql = xSql & "SELECT TBL_時間.店舗CD"
	If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "     , IsNull(TBL_天候.天候, 0) AS 天候"
 	Else
		xSql = xSql & "     , 0 AS 天候"
	End If
	'日計を抽出
	xSql = xSql & "     , TBL_時間.時間"
	xSql = xSql & "     , TBL_時間.分"
	If apintLoopOutTimeKbn = 1 Then
		xSql = xSql & "     , TBL_時間.O客数"
		xSql = xSql & "     , TBL_時間.O金額"
		xSql = xSql & "     , TBL_時間.O累計客数"
		xSql = xSql & "     , TBL_時間.O累計金額"
	Else
		xSql = xSql & "     , TBL_時間.S客数"
		xSql = xSql & "     , TBL_時間.S金額"
		xSql = xSql & "     , TBL_時間.S累計客数"
		xSql = xSql & "     , TBL_時間.S累計金額"
	End If
	xSql = xSql & "  FROM (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 時間"
	xSql = xSql & "             , 分"
	xSql = xSql & "             , SUM(O客数) AS O客数"
	xSql = xSql & "             , SUM(O金額) AS O金額"
	xSql = xSql & "             , SUM(S客数) AS S客数"
	xSql = xSql & "             , SUM(S金額) AS S金額"
	xSql = xSql & "             , SUM(O累計客数) AS O累計客数"
	xSql = xSql & "             , SUM(O累計金額) AS O累計金額"
	xSql = xSql & "             , SUM(S累計客数) AS S累計客数"
	xSql = xSql & "             , SUM(S累計金額) AS S累計金額"
	xSql = xSql & "             , SUM(ﾌﾗｸﾞ) AS ﾌﾗｸﾞ"
	xSql = xSql & "        FROM (SELECT 企業CD"
	xSql = xSql & "                   , 店舗CD"
	xSql = xSql & "                   , 時間"
	If apintLoopBunseki = 0 Then
		xSql = xSql & "                   , '00' AS 分"
	Else
		xSql = xSql & "                   , CASE WHEN 分 < 30 THEN '00' ELSE '30' END AS 分"
	End If
	xSql = xSql & "                   , O客数"
	xSql = xSql & "                   , O金額"
	xSql = xSql & "                   , S客数"
	xSql = xSql & "                   , S金額"
	xSql = xSql & "                   , 0 AS O累計客数"
	xSql = xSql & "                   , 0 AS O累計金額"
	xSql = xSql & "                   , 0 AS S累計客数"
	xSql = xSql & "                   , 0 AS S累計金額"
	xSql = xSql & "                   , 1 AS ﾌﾗｸﾞ"
	xSql = xSql & "                FROM " & cfGetJissekiDataSubQuery(xstrTblNmJikan, apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
	xSql = xSql & "               WHERE " & xstrFieldNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "                 AND 企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "                 AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	If apintLoopFlgRuikei = 1 Then
		'累計表示有り
		xSql = xSql & "               UNION ALL"
		xSql = xSql & "              SELECT 企業CD"
		xSql = xSql & "                   , 店舗CD"
		xSql = xSql & "                   , 時間"
		If apintLoopBunseki = 0 Then			
			xSql = xSql & "                   , '00' AS 分"
		Else
			xSql = xSql & "                   , CASE WHEN 分 < 30 THEN '00' ELSE '30' END AS 分"
		End If
		xSql = xSql & "                   , 0 AS O客数"
		xSql = xSql & "                   , 0 AS O金額"
		xSql = xSql & "                   , 0 AS S客数"
		xSql = xSql & "                   , 0 AS S金額"
		xSql = xSql & "                   , SUM(O客数) AS O累計客数"
		xSql = xSql & "                   , SUM(O金額) AS O累計金額"
		xSql = xSql & "                   , SUM(S客数) AS S累計客数"
		xSql = xSql & "                   , SUM(S金額) AS S累計金額"
		xSql = xSql & "                   , 1 AS ﾌﾗｸﾞ"
		xSql = xSql & "                FROM " & cfGetJissekiDataSubQuery(xstrTblNmJikan, apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
		xSql = xSql & "               WHERE " & xstrFieldNm & " BETWEEN '" & apstrLoopRuikeiDateFrom & "' AND '" & apstrLoopRuikeiDateTo & "'"
		xSql = xSql & "                 AND 企業CD =   " & apstrLoopKigyoCd
		xSql = xSql & "                 AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
		xSql = xSql & "               GROUP BY"
		xSql = xSql & "                     企業CD"
		xSql = xSql & "                   , 店舗CD"
		xSql = xSql & "                   , 時間"
		xSql = xSql & "                   , 分"
	End If
	xSql = xSql & "             ) WKTBL"
'	xSql = xSql & "       WHERE"
'	If apintLoopOutTimeKbn = 1 Then
'		xSql = xSql & "          O客数 + O金額 > 0"
'	Else
'		xSql = xSql & "          S客数 + S金額 > 0"
'	End If
	xSql = xSql & "       GROUP BY"
	xSql = xSql & "             企業CD"
	xSql = xSql & "           , 店舗CD"
	xSql = xSql & "           , 時間"
	xSql = xSql & "           , 分"
	xSql = xSql & "       ) TBL_時間"		
    If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT A_日別売上F.企業CD"
		xSql = xSql & "             , A_日別売上F.店舗CD"
		xSql = xSql & "             , A_日別売上F.天候"
		xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_日別売上F", apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
		xSql = xSql & "         WHERE 売上日 BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
		xSql = xSql & "           AND A_日別売上F.企業CD =   " & apstrLoopKigyoCd
		xSql = xSql & "           AND A_日別売上F.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
		xSql = xSql & "       ) TBL_天候"
		xSql = xSql & "    ON TBL_時間.企業CD = TBL_天候.企業CD"
		xSql = xSql & "   AND TBL_時間.店舗CD = TBL_天候.店舗CD"
	End If
	xSql = xSql & " WHERE ﾌﾗｸﾞ > 0" 
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       TBL_時間.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xDataCnt, xarrJikanJskTbl, False)
		Case SQL_NG
            Call asOutputLogTxt("asWkCreate","crw.asp",xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
'		Case SQL_DATA_NONE
'			asWkCreate=True
'			Exit Function
		Case SQL_SUCCESS
'	End Select
	
		'業態別時間帯取得
		xSql = ""
		xSql = xSql & "SELECT M_時間帯業態.出力順"
		xSql = xSql & "     , M_時間帯業態.開始時間"
		xSql = xSql & "     , M_時間帯業態.開始分"
		xSql = xSql & "     , M_時間帯業態.終了時間"
		xSql = xSql & "     , M_時間帯業態.終了分"
		xSql = xSql & "     , M_時間帯業態.時間帯名称 "
		xSql = xSql & "  FROM M_売上業態基本"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_時間帯業態"
		xSql = xSql & "    ON M_売上業態基本.企業CD = M_時間帯業態.企業CD"
		xSql = xSql & "   AND M_売上業態基本.業態CD = M_時間帯業態.業態CD"
		xSql = xSql & " WHERE M_売上業態基本.企業CD = " & apstrLoopKigyoCd
		xSql = xSql & "   AND M_売上業態基本.業態CD = " & apstrLoopGyotaiCd
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       出力順"
		'SQL実行	
		Select Case cfMkArraySearchData(xSql, xDataCnt, xarrJikantaiTbl, False)
			Case SQL_NG
	            Call asOutputLogTxt("asWkCreate","crw.asp",xSql,"")
				apintErrCd = P_CON_ERR_DATABASE_ERROR
				Exit Function
				
			Case SQL_DATA_NONE
				'企業別時間帯取得
				xSql = ""
				xSql = xSql & "SELECT 出力順"
				xSql = xSql & "     , 開始時間"
				xSql = xSql & "     , 開始分"
				xSql = xSql & "     , 終了時間"
				xSql = xSql & "     , 終了分"
				xSql = xSql & "     , 時間帯名称"
				xSql = xSql & "  FROM M_時間帯"
				xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
				xSql = xSql & " ORDER BY"
				xSql = xSql & "       出力順"
				'SQL実行
				Select Case cfMkArraySearchData(xSql, xDataCnt, xarrJikantaiTbl, False)
					Case SQL_NG
	                    Call asOutputLogTxt("asWkCreate","crw.asp",xSql,"")
						apintErrCd = P_CON_ERR_DATABASE_ERROR
						Exit Function
				End Select	
				
			Case SQL_SUCCESS
				If IsNull(xarrJikantaiTbl(0,0)) Then
					Erase xarrJikantaiTbl
					xDataCnt=0
				End If
		End Select
		
		'時間帯マスタをチェックして合計出力フラグを設定
		If apblnFlgSummary Then
			If cfArrayCount(xarrJikantaiTbl, 2) > 0 Then
				'時間帯マスタが存在する場合
				If  cfArrayCount(apWkJikanTai, 2) > 0 Then
					'比較用ワークデータが存在する場合
					If (cfArrayCount(xarrJikantaiTbl, 2) = cfArrayCount(apWkJikanTai, 2)) Then
						For xRow = 0 To UBound(xarrJikantaiTbl, 2)
							'比較処理
							For xIdx = 0 To 5
								If CStr(apWkJikanTai(xIdx, xRow)) <> CStr(xarrJikantaiTbl(xIdx, xRow)) Then
									apblnFlgSummary = False
									Exit For
								End If
							Next
							If Not apblnFlgSummary Then
								Exit For
							End If
						Next
					Else
						apblnFlgSummary = False
					End If
				End If
				
				If apblnFlgSummary Then
					'比較用のワークにデータを保持
					Erase apWkJikanTai
					Redim Preserve apWkJikanTai(5, UBound(xarrJikantaiTbl, 2))
					For xRow = 0 To UBound(xarrJikantaiTbl, 2)
						For xIdx = 0 To 5
							apWkJikanTai(xIdx, xRow) = xarrJikantaiTbl(xIdx, xRow)
						Next
					Next
				End If
			Else
				'時間帯マスタが存在しない場合
	'			apblnFlgSummary = False
			End If
		End If
		
		'実績データ別処理
		For xRow = 0 To UBound(xarrJikanJskTbl, 2)
			
			'時間出力順、名称を設定
			xstrJikanSort = aparrLoopOutSort(((CInt(xarrJikanJskTbl(2, xRow)) * 2) + Int(CInt(xarrJikanJskTbl(3, xRow)) / 30)), 0)
			xstrJikanNm   = xarrJikanJskTbl(2, xRow) & "時" & Right("00" & xarrJikanJskTbl(3, xRow), 2) & "分台"
			If CInt(xstrJikanSort) <> 0 Then
				'時間
				xstrJikantaiSort = "0"
				xstrJikantaiNm = ""
				For xIdx = 0 To (xDataCnt - 1)
					If Right("00" & xarrJikantaiTbl(1,xIdx),2) > Right("00" & xarrJikantaiTbl(3,xIdx),2) Then
						'開始時 > 終了時(日またぎ)の場合
						If (Right("00" & xarrJikantaiTbl(1,xIdx),2) & Right("00" & xarrJikantaiTbl(2,xIdx),2)) <= (Right("00" & xarrJikanJskTbl(2,xRow),2) & Right("00" & xarrJikanJskTbl(3, xRow),2)) _
								Or (Right("00" & xarrJikantaiTbl(3,xIdx),2) & Right("00" & xarrJikantaiTbl(4,xIdx),2)) > (Right("00" & xarrJikanJskTbl(2,xRow),2) & Right("00" & xarrJikanJskTbl(3, xRow), 2)) Then
							'開始時分 <= 実績時分 または 終了時分 > 実績時分 の場合
							xstrJikantaiNm = xarrJikantaiTbl(1, xIdx) & ":" & RIGHT("00" & xarrJikantaiTbl(2, xIdx), 2) & "～" & xarrJikantaiTbl(3, xIdx) & ":" & RIGHT("00" & xarrJikantaiTbl(4, xIdx), 2)
							xstrJikantaiSort   = xarrJikantaiTbl(0, xIdx)
							
						End If
					Else
						'開始時 <= 終了時の場合
						If (RIGHT("00" & xarrJikantaiTbl(1,xIdx),2) & RIGHT("00" & xarrJikantaiTbl(2,xIdx),2)) <= (RIGHT("00" & xarrJikanJskTbl(2,xRow),2) & RIGHT("00" & xarrJikanJskTbl(3,xRow),2)) _
								And (RIGHT("00" & xarrJikantaiTbl(3,xIdx),2) & RIGHT("00" & xarrJikantaiTbl(4,xIdx),2)) > (RIGHT("00" & xarrJikanJskTbl(2,xRow),2) & RIGHT("00" & xarrJikanJskTbl(3,xRow), 2)) Then
							'開始時分 <= 実績時分 かつ 終了時分 > 実績時分 の場合
							xstrJikantaiNm = xarrJikantaiTbl(1, xIdx) & ":" & RIGHT("00" & xarrJikantaiTbl(2, xIdx), 2) & "～" & xarrJikantaiTbl(3, xIdx) & ":" & RIGHT("00" & xarrJikantaiTbl(4, xIdx), 2)
							xstrJikantaiSort   = xarrJikantaiTbl(0, xIdx)
							
						End If
					End If
				Next
				
				'WKに挿入
				xSql = ""
				xSql = xSql & "INSERT INTO WA_FC時間別売上"
				xSql = xSql & "     ( SESSIONID"
				xSql = xSql & "     , 作成日時"
				xSql = xSql & "     , FCKEY"
				xSql = xSql & "     , 企業CD"
				xSql = xSql & "     , 店舗CD"
				xSql = xSql & "     , 天候"
				xSql = xSql & "     , 時間出力順"
				xSql = xSql & "     , 時間名称"
				xSql = xSql & "     , 時間帯出力順"
				xSql = xSql & "     , 時間帯名称"
				xSql = xSql & "     , 客数"
				xSql = xSql & "     , 売上"
				xSql = xSql & "     , 累計客数"
				xSql = xSql & "     , 累計売上"
				xSql = xSql & "     , 累計表示区分"
				xSql = xSql & "     , 対象期間F"
				xSql = xSql & "     , 対象期間T"
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       '" & Session.SessionID & "'"
				xSql = xSql & "     , '" & apstrSysDate & "'"
				xSql = xSql & "     , '" & Right("00000000" & apstrLoopKigyoCd, 9) & Right("00000" & xarrJikanJskTbl(0, xRow), 5) & "'"
				xSql = xSql & "     ,  " & apstrLoopKigyoCd
				xSql = xSql & "     ,  " & xarrJikanJskTbl(0, xRow)
				xSql = xSql & "     ,  " & xarrJikanJskTbl(1, xRow)
				xSql = xSql & "     ,  " & xstrJikanSort
				xSql = xSql & "     , '" & xstrJikanNm & "'"
				xSql = xSql & "     ,  " & xstrJikantaiSort
				xSql = xSql & "     , '" & xstrJikantaiNm & "'"
				xSql = xSql & "     ,  " & xarrJikanJskTbl(4, xRow)
				xSql = xSql & "     ,  " & xarrJikanJskTbl(5, xRow)
				xSql = xSql & "     ,  " & xarrJikanJskTbl(6, xRow)
				xSql = xSql & "     ,  " & xarrJikanJskTbl(7, xRow)
				xSql = xSql & "     ,  " & CStr(apintLoopFlgRuikei)
				xSql = xSql & "     , '" & apstrLoopDateFrom & "'"
				xSql = xSql & "     , '" & apstrLoopDateTo & "'"
				xSql = xSql & ")"
				'SQL実行
				If Not(cfExecSql(xSql)) Then
	                Call asOutputLogTxt("asWkCreate","crw.asp",xSql,"")
					apintErrCd = P_CON_ERR_DATABASE_ERROR
					Exit Function
				End If
			End If
		Next
	End Select

'メニュー部門別売上集計　☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xSql = ""
	xSql = xSql & "INSERT INTO WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , FCKEY"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , 金額"
	xSql = xSql & "     , 合計金額"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & SESSION.SESSIONID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , Right('00000000' + Convert(Varchar, WK_ﾒﾆｭｰ.企業CD), 9) + Right('00000' + Convert(Varchar, WK_ﾒﾆｭｰ.店舗CD), 5)"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.企業CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.店舗CD"
	If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "     , IsNull(TBL_天候.天候, 0) AS 天候"
 	Else
		xSql = xSql & "     , 0 AS 天候"
	End If
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
'	xSql = xSql & "     , SUM(売価金額) 売価金額"
	xSql = xSql & "     , SUM(売価金額)"
	xSql = xSql & "     , SUM(累計売価)"
	xSql = xSql & "     , " & CStr(apintLoopFlgRuikei)
	xSql = xSql & "     , '" & apstrLoopDateFrom & "'"
	xSql = xSql & "     , '" & apstrLoopDateTo & "'"
	xSql = xSql & " FROM (SELECT " & xstrTblNmMenu & ".企業CD"
	xSql = xSql & "            , " & xstrTblNmMenu & ".店舗CD"
	xSql = xSql & "            , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "            , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "            , ﾒﾆｭｰ部門CD"
	xSql = xSql & "            , ﾒﾆｭｰ部門名称"
	xSql = xSql & "            , SUM(売価金額) 売価金額"
	xSql = xSql & "            , 0 累計売価"
	xSql = xSql & "         FROM " & cfGetJissekiDataSubQuery(xstrTblNmMenu, apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
	xSql = xSql & "        WHERE " & xstrFieldNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "          AND " & xstrTblNmMenu & ".企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "          AND " & xstrTblNmMenu & ".店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "        GROUP BY"
	xSql = xSql & "              " & xstrTblNmMenu & ".企業CD"
	xSql = xSql & "            , " & xstrTblNmMenu & ".店舗CD"
	xSql = xSql & "            , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "            , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "            , ﾒﾆｭｰ部門CD"
	xSql = xSql & "            , ﾒﾆｭｰ部門名称" 
	If apintLoopFlgRuikei = 1 Then
		'累計表示有り
		xSql = xSql & "        UNION "
		xSql = xSql & "        SELECT " & xstrTblNmMenu & ".企業CD"
		xSql = xSql & "             , " & xstrTblNmMenu & ".店舗CD"
		xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
		xSql = xSql & "             , ﾒﾆｭｰ部門CD"
		xSql = xSql & "             , ﾒﾆｭｰ部門名称"
		xSql = xSql & "             , 0 売価金額"
		xSql = xSql & "             , SUM(売価金額) 累計売価"
		xSql = xSql & "          FROM " & xstrTblNmMenu 
		xSql = xSql & "         WHERE " & xstrFieldNm & " BETWEEN '" & apstrLoopRuikeiDateFrom & "' AND '" & apstrLoopRuikeiDateTo & "'"
		xSql = xSql & "           AND " & xstrTblNmMenu & ".企業CD =   " & apstrLoopKigyoCd
		xSql = xSql & "           AND " & xstrTblNmMenu & ".店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               " & xstrTblNmMenu & ".企業CD"
		xSql = xSql & "             , " & xstrTblNmMenu & ".店舗CD"
		xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
		xSql = xSql & "             , ﾒﾆｭｰ部門CD"
		xSql = xSql & "             , ﾒﾆｭｰ部門名称" 
	End If
	xSql = xSql & "       ) WK_ﾒﾆｭｰ"
	If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT DISTINCT "
		xSql = xSql & "               A_日別売上F.企業CD"
		xSql = xSql & "             , A_日別売上F.店舗CD"
		xSql = xSql & "             , A_日別売上F.天候"
		xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_日別売上F", apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
		xSql = xSql & "         WHERE 売上日 BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
		xSql = xSql & "           AND A_日別売上F.企業CD =   " & apstrLoopKigyoCd
		xSql = xSql & "           AND A_日別売上F.店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
		xSql = xSql & "       ) TBL_天候"
		xSql = xSql & "    ON WK_ﾒﾆｭｰ.企業CD = TBL_天候.企業CD"
		xSql = xSql & "   AND WK_ﾒﾆｭｰ.店舗CD = TBL_天候.店舗CD"
	End If
'	xSql = xSql & "       WHERE"
'	xSql = xSql & "          売価金額 > 0"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       WK_ﾒﾆｭｰ.企業CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ.店舗CD"
	If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "     , 天候"
	End If
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
        Call asOutputLogTxt("asWkCreate","crw.asp",xSql,"")
		apintErrCd = P_CON_ERR_DATABASE_ERROR
		Exit Function
	End If
	
	'正常終了
	asWkCreate = True
End Function

'************************************************************************
'*  関数名　　: afTotalSQL
'*  機能概要　: 総合計計算
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
'************************************************************************
Function afTotalSQL()
	Dim xSql

On Error Resume Next
	
	afTotalSQL = False

	'時間別の総合計
	xSql = ""
	xSql = xSql & "INSERT INTO WA_FC時間別売上"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , FCKEY"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業名称"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間帯出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , 時間帯名称"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	xSql = xSql & "     , 客数"
	xSql = xSql & "     , 売上"
	xSql = xSql & "     , 累計客数"
	xSql = xSql & "     , 累計売上 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , '99999999999999'"
	xSql = xSql & "     , 99999999"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , 99999"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間帯出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , 時間帯名称"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	xSql = xSql & "     , SUM(客数)"
	xSql = xSql & "     , SUM(売上)"
	xSql = xSql & "     , SUM(累計客数)"
	xSql = xSql & "     , SUM(累計売上)"
	xSql = xSql & "  FROM WA_FC時間別売上"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間帯出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , 時間帯名称"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
        Call asOutputLogTxt("afTotalSQL","crw.asp",xSql,"")
		Exit Function
	End If

	'ﾒﾆｭｰ部門別の総合計
	xSql = ""
	xSql = xSql & "INSERT INTO WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , FCKEY"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業名称"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	xSql = xSql & "     , 金額"
	xSql = xSql & "     , 合計金額 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , '99999999999999'"
	xSql = xSql & "     , 99999999"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , 99999"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	xSql = xSql & "     , SUM(金額)"
	xSql = xSql & "     , SUM(合計金額)"
	xSql = xSql & "  FROM WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象期間F"
	xSql = xSql & "     , 対象期間T"
	objconn.execute xSql
	If err <> 0 Then
        Call asOutputLogTxt("afTotalSQL","crw.asp",xSql,"")
		Exit Function
	End If
	
	'正常終了
	afTotalSQL = True
End Function

'************************************************************************
'*  関数名　　: afInsertSvaWk
'*  機能概要　: 帳票ワークデータ作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
'************************************************************************
Function afInsertSvaWk()
	Dim xSqlCommon
	Dim xSql
	
On Error Resume Next
	
	afInsertSvaWk = False
	
	'出力対象データのキー情報を持つサブクエリ
	xSqlCommon = ""
	xSqlCommon = xSqlCommon & "SELECT DISTINCT"
	xSqlCommon = xSqlCommon & "       WA_FCﾒﾆｭｰ部門売上.SESSIONID"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.作成日時"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.企業CD"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.店舗CD"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.累計表示区分"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.天候"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.対象期間F"
	xSqlCommon = xSqlCommon & "     , WA_FCﾒﾆｭｰ部門売上.対象期間T"
	xSqlCommon = xSqlCommon & "  FROM WA_FCﾒﾆｭｰ部門売上"
	xSqlCommon = xSqlCommon & " WHERE WA_FCﾒﾆｭｰ部門売上.SESSIONID = '" & Session.SessionID & "'"
	xSqlCommon = xSqlCommon & "   AND WA_FCﾒﾆｭｰ部門売上.作成日時  = '" & apstrSysDate & "'"
	xSqlCommon = xSqlCommon & " UNION "
	xSqlCommon = xSqlCommon & "SELECT DISTINCT"
	xSqlCommon = xSqlCommon & "       WA_FC時間別売上.SESSIONID"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.作成日時"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.企業CD"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.店舗CD"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.累計表示区分"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.天候"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.対象期間F"
	xSqlCommon = xSqlCommon & "     , WA_FC時間別売上.対象期間T"
	xSqlCommon = xSqlCommon & "  FROM WA_FC時間別売上"
	xSqlCommon = xSqlCommon & " WHERE WA_FC時間別売上.SESSIONID = '" & Session.SessionID & "'"
	xSqlCommon = xSqlCommon & "   AND WA_FC時間別売上.作成日時  = '" & apstrSysDate & "'"
	
	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ/時間帯別のデータ
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_営業報告"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , 段落番号"
	xSql = xSql & "     , 行番号"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ別金額"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ別累計"
	xSql = xSql & "     , 時間帯出力順"
	xSql = xSql & "     , 時間帯名称"
	xSql = xSql & "     , 時間帯客数"
	xSql = xSql & "     , 時間帯売上"
	xSql = xSql & "     , 時間帯客単価"
	xSql = xSql & "     , 時間帯客数累計"
	xSql = xSql & "     , 時間帯売上累計"
	xSql = xSql & "     , 時間帯客単価累計"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門別金額"
	xSql = xSql & "     , ﾒﾆｭｰ部門別累計"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , 時間客数"
	xSql = xSql & "     , 時間売上"
	xSql = xSql & "     , 時間客単価"
	xSql = xSql & "     , 時間客数累計"
	xSql = xSql & "     , 時間売上累計"
	xSql = xSql & "     , 時間客単価累計"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象日 ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "' AS SESSIONID"
	xSql = xSql & "     , '" & apstrSysDate & "' AS 作成日時"
	xSql = xSql & "     , WK_TBL.企業CD"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , WK_TBL.天候"
	xSql = xSql & "     , 1"
	xSql = xSql & "     , WK_TBL.行番号"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰｸﾞﾙｰﾌﾟ別金額"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰｸﾞﾙｰﾌﾟ別累計"
	xSql = xSql & "     , WK_TBL.時間帯出力順"
	xSql = xSql & "     , WK_TBL.時間帯名称"
	xSql = xSql & "     , WK_TBL.時間帯客数"
	xSql = xSql & "     , WK_TBL.時間帯売上"
	xSql = xSql & "     , CASE WHEN (WK_TBL.時間帯出力順 <> 999)"
	xSql = xSql & "            THEN CASE WHEN WK_TBL.時間帯客数 <> 0"
	xSql = xSql & "                      THEN WK_TBL.時間帯売上 / WK_TBL.時間帯客数"
	xSql = xSql & "                      ELSE 0"
	xSql = xSql & "                  END"
	xSql = xSql & "            ELSE NULL"
	xSql = xSql & "        END AS 時間帯客単価"
	xSql = xSql & "     , WK_TBL.時間帯客数累計"
	xSql = xSql & "     , WK_TBL.時間帯売上累計"
	xSql = xSql & "     , CASE WHEN (WK_TBL.累計表示区分 = 1) AND (WK_TBL.時間帯出力順 <> 999)"
	xSql = xSql & "            THEN CASE WHEN WK_TBL.時間帯客数累計 <> 0"
	xSql = xSql & "                      THEN WK_TBL.時間帯売上累計 / WK_TBL.時間帯客数累計"
	xSql = xSql & "                      ELSE 0"
	xSql = xSql & "                  END"
	xSql = xSql & "            ELSE NULL"
	xSql = xSql & "        END AS 時間帯客単価累計"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , WK_TBL.累計表示区分"
	If apintReqJyoken = 3 Then
		'年月日指定の場合、対象日FromとToが同じ場合天候を表示する
		xSql = xSql & "     , CASE 店舗CD WHEN 99999 THEN '" & apstrReqHeader & "' ELSE"
		xSql = xSql & "      '" & apstrReqHeader & "'"
		If apstrReqDateFrom = apstrReqDateTo Then
			xSql = xSql & "       + CASE WK_TBL.天候"
			xSql = xSql & "              WHEN 0 THEN '  天候：未入力'"
			xSql = xSql & "              WHEN 1 THEN '  天候：晴'"
			xSql = xSql & "              WHEN 2 THEN '  天候：曇'"
			xSql = xSql & "              WHEN 3 THEN '  天候：雨'"
			xSql = xSql & "              WHEN 4 THEN '  天候：雪'"
			xSql = xSql & "              ELSE '  天候：その他'"
			xSql = xSql & "          END "
		End If
		xSql = xSql & "       END "
	Else
		'年度、年月度指定の場合、対象日From～Toも表示する
		xSql = xSql & "     , '" & apstrReqHeader & "　'"
		xSql = xSql & "       + SubString(対象期間F, 1, 4) + '年'"
		xSql = xSql & "       + SubString(対象期間F, 6, 2) + '月'"
		xSql = xSql & "       + SubString(対象期間F, 9, 2) + '日 ～ '"
		xSql = xSql & "       + SubString(対象期間T, 1, 4) + '年'"
		xSql = xSql & "       + SubString(対象期間T, 6, 2) + '月'"
		xSql = xSql & "       + SubString(対象期間T, 9, 2) + '日'"
	End If
	xSql = xSql & "  FROM ("
	'             ▽▽▽▽ WK_TBL - ここから ▽▽▽▽
	xSql = xSql & "SELECT IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD      , WK_時間帯.企業CD      ) AS 企業CD"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.店舗CD      , WK_時間帯.店舗CD      ) AS 店舗CD"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.天候        , WK_時間帯.天候        ) AS 天候"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.行番号      , WK_時間帯.行番号      ) AS 行番号"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.累計表示区分, WK_時間帯.累計表示区分) AS 累計表示区分"
	xSql = xSql & "     , WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.金額 AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ別金額"
	xSql = xSql & "     , WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.累計金額 AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ別累計"
	xSql = xSql & "     , WK_時間帯.時間帯出力順"
	xSql = xSql & "     , WK_時間帯.時間帯名称"
	xSql = xSql & "     , WK_時間帯.売上 AS 時間帯売上"
	xSql = xSql & "     , WK_時間帯.客数 AS 時間帯客数"
	xSql = xSql & "     , WK_時間帯.累計売上 AS 時間帯売上累計"
	xSql = xSql & "     , WK_時間帯.累計客数 AS 時間帯客数累計"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.対象期間F   , WK_時間帯.対象期間F   ) AS 対象期間F"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.対象期間T   , WK_時間帯.対象期間T   ) AS 対象期間T"
	xSql = xSql & "  FROM ("
	'                      ↓ WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ - ﾒﾆｭｰｸﾞﾙｰﾌﾟCD順に行番号を付与したデータ ↓
	xSql = xSql & "        SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ROW_NUMBER() OVER (PARTITION BY 企業CD, 店舗CD ORDER BY ﾒﾆｭｰｸﾞﾙｰﾌﾟCD) AS 行番号"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "             , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "             , 累計表示区分"
	xSql = xSql & "             , 天候"
	xSql = xSql & "             , 金額"
	xSql = xSql & "             , 累計金額"
	xSql = xSql & "             , 対象期間F"
	xSql = xSql & "             , 対象期間T"
	xSql = xSql & "          FROM ("
	'                              ↓ ﾒﾆｭｰｸﾞﾙｰﾌﾟ別の明細 ↓
	xSql = xSql & "                SELECT WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "                     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , SUM(金額) AS 金額"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN SUM(合計金額)"
	xSql = xSql & "                            ELSE NULL"
	xSql = xSql & "                        END AS 累計金額"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FCﾒﾆｭｰ部門売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FCﾒﾆｭｰ部門売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FCﾒﾆｭｰ部門売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FCﾒﾆｭｰ部門売上.店舗CD"
	xSql = xSql & "                 WHERE WK_KEY.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "                   AND WK_KEY.作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "                     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                HAVING (   SUM(金額) <> 0"
	xSql = xSql & "                        OR CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                                THEN SUM(合計金額)"
	xSql = xSql & "                                ELSE 0"
	xSql = xSql & "                            END <> 0"
	xSql = xSql & "                       )"
	'                              ↓ ﾒﾆｭｰｸﾞﾙｰﾌﾟの合計 ↓
	xSql = xSql & "                 UNION "
	xSql = xSql & "                SELECT WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 99999"
	xSql = xSql & "                     , '合　計'"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , IsNull(SUM(金額), 0) AS 金額"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN IsNull(SUM(合計金額), 0)"
	xSql = xSql & "                            ELSE 0"
	xSql = xSql & "                        END AS 累計金額"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FCﾒﾆｭｰ部門売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FCﾒﾆｭｰ部門売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FCﾒﾆｭｰ部門売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FCﾒﾆｭｰ部門売上.店舗CD"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "               ) WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "       ) WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ"
	xSql = xSql & "  FULL JOIN"
	xSql = xSql & "       ("
	'                      ↓ WK_時間帯 - 時間帯出力順に行番号を付与したデータ ↓
	xSql = xSql & "        SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ROW_NUMBER() OVER (PARTITION BY 企業CD, 店舗CD ORDER BY 時間帯出力順) AS 行番号"
	xSql = xSql & "             , 時間帯出力順"
	xSql = xSql & "             , 時間帯名称"
	xSql = xSql & "             , 累計表示区分"
	xSql = xSql & "             , 天候"
	xSql = xSql & "             , 売上"
	xSql = xSql & "             , 客数"
	xSql = xSql & "             , 累計売上"
	xSql = xSql & "             , 累計客数"
	xSql = xSql & "             , 対象期間F"
	xSql = xSql & "             , 対象期間T"
	xSql = xSql & "          FROM ("
	'                              ↓ 時間帯別の明細 ↓
	xSql = xSql & "                SELECT WK_KEY.企業CD"'
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 時間帯出力順"
	xSql = xSql & "                     , 時間帯名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , SUM(売上) AS 売上"
	xSql = xSql & "                     , SUM(客数) AS 客数"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN SUM(累計売上)"
	xSql = xSql & "                            ELSE NULL"
	xSql = xSql & "                        END AS 累計売上"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN SUM(累計客数)"
	xSql = xSql & "                            ELSE NULL"
	xSql = xSql & "                        END AS 累計客数"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FC時間別売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FC時間別売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FC時間別売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FC時間別売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FC時間別売上.店舗CD"
	xSql = xSql & "                 WHERE WK_KEY.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "                   AND WK_KEY.作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "                   AND 時間帯出力順 <> 0"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 時間帯出力順"
	xSql = xSql & "                     , 時間帯名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	'                              ↓ 時間帯別の合計 ↓
	xSql = xSql & "                 UNION "
	xSql = xSql & "                SELECT WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 999"
	xSql = xSql & "                     , '合　計'"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , IsNull(SUM(売上), 0) AS 売上"
	xSql = xSql & "                     , IsNull(SUM(客数), 0) AS 客数"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN IsNull(SUM(累計売上), 0)"
	xSql = xSql & "                            ELSE 0"
	xSql = xSql & "                        END AS 累計売上"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN IsNull(SUM(累計客数), 0)"
	xSql = xSql & "                            ELSE 0"
	xSql = xSql & "                        END AS 累計客数"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FC時間別売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FC時間別売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FC時間別売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FC時間別売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FC時間別売上.店舗CD"
	xSql = xSql & "                 WHERE 時間帯出力順 <> 0"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "               ) WA_FC時間別売上"
	xSql = xSql & "       ) WK_時間帯"
	xSql = xSql & "    ON WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = WK_時間帯.企業CD"
	xSql = xSql & "   AND WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.店舗CD = WK_時間帯.店舗CD"
	xSql = xSql & "   AND WK_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.行番号 = WK_時間帯.行番号"
	xSql = xSql & "       ) WK_TBL"
	'             △△△△ WK_TBL - ここまで △△△△
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
        Call asOutputLogTxt("afInsertSvaWk","crw.asp",xSql,"")
		Exit Function
	End If

	'ﾒﾆｭｰ部門/時間別のデータ
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_営業報告"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , 段落番号"
	xSql = xSql & "     , 行番号"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ別金額"
	xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟ別累計"
	xSql = xSql & "     , 時間帯出力順"
	xSql = xSql & "     , 時間帯名称"
	xSql = xSql & "     , 時間帯客数"
	xSql = xSql & "     , 時間帯売上"
	xSql = xSql & "     , 時間帯客単価"
	xSql = xSql & "     , 時間帯客数累計"
	xSql = xSql & "     , 時間帯売上累計"
	xSql = xSql & "     , 時間帯客単価累計"
	xSql = xSql & "     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , ﾒﾆｭｰ部門別金額"
	xSql = xSql & "     , ﾒﾆｭｰ部門別累計"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , 時間客数"
	xSql = xSql & "     , 時間売上"
	xSql = xSql & "     , 時間客単価"
	xSql = xSql & "     , 時間客数累計"
	xSql = xSql & "     , 時間売上累計"
	xSql = xSql & "     , 時間客単価累計"
	xSql = xSql & "     , 累計表示区分"
	xSql = xSql & "     , 対象日 ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "' AS SESSIONID"
	xSql = xSql & "     , '" & apstrSysDate & "' AS 作成日時"
	xSql = xSql & "     , WK_TBL.企業CD"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , WK_TBL.天候"
	xSql = xSql & "     , 2"
	xSql = xSql & "     , WK_TBL.行番号"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰ部門別金額"
	xSql = xSql & "     , WK_TBL.ﾒﾆｭｰ部門別累計"
	xSql = xSql & "     , WK_TBL.時間出力順"
	xSql = xSql & "     , WK_TBL.時間名称"
	xSql = xSql & "     , WK_TBL.時間客数"
	xSql = xSql & "     , WK_TBL.時間売上"
	xSql = xSql & "     , CASE WHEN (WK_TBL.時間出力順 <> 999)"
	xSql = xSql & "            THEN CASE WHEN WK_TBL.時間客数 <> 0"
	xSql = xSql & "                      THEN WK_TBL.時間売上 / WK_TBL.時間客数"
	xSql = xSql & "                      ELSE 0"
	xSql = xSql & "                  END "
	xSql = xSql & "            ELSE NULL"
	xSql = xSql & "        END AS 時間客単価"
	xSql = xSql & "     , WK_TBL.時間客数累計"
	xSql = xSql & "     , WK_TBL.時間売上累計"
	xSql = xSql & "     , CASE WHEN (WK_TBL.累計表示区分 = 1) AND (WK_TBL.時間出力順 <> 999)"
	xSql = xSql & "            THEN CASE WHEN WK_TBL.時間客数累計 <> 0"
	xSql = xSql & "                      THEN WK_TBL.時間売上累計 / WK_TBL.時間客数累計"
	xSql = xSql & "                      ELSE 0"
	xSql = xSql & "                  END "
	xSql = xSql & "            ELSE NULL"
	xSql = xSql & "        END AS 時間客単価累計"
	xSql = xSql & "     , WK_TBL.累計表示区分"
	If apintReqJyoken = 3 Then
		'年月日指定の場合、対象日FromとToが同じ場合天候を表示する
		xSql = xSql & "     , CASE 店舗CD WHEN 99999 THEN '" & apstrReqHeader & "' ELSE"
		xSql = xSql & "      '" & apstrReqHeader & "'"
		If apstrReqDateFrom = apstrReqDateTo Then
			xSql = xSql & "       + CASE WK_TBL.天候"
			xSql = xSql & "              WHEN 0 THEN '  天候：未入力'"
			xSql = xSql & "              WHEN 1 THEN '  天候：晴'"
			xSql = xSql & "              WHEN 2 THEN '  天候：曇'"
			xSql = xSql & "              WHEN 3 THEN '  天候：雨'"
			xSql = xSql & "              WHEN 4 THEN '  天候：雪'"
			xSql = xSql & "              ELSE '  天候：その他'"
			xSql = xSql & "          END "
		End If
		xSql = xSql & "       END "
	Else
		'年度、年月度指定の場合、対象日From～Toも表示する
		xSql = xSql & "     , '" & apstrReqHeader & "　'"
		xSql = xSql & "       + SubString(対象期間F, 1, 4) + '年'"
		xSql = xSql & "       + SubString(対象期間F, 6, 2) + '月'"
		xSql = xSql & "       + SubString(対象期間F, 9, 2) + '日 ～ '"
		xSql = xSql & "       + SubString(対象期間T, 1, 4) + '年'"
		xSql = xSql & "       + SubString(対象期間T, 6, 2) + '月'"
		xSql = xSql & "       + SubString(対象期間T, 9, 2) + '日'"
	End If
	xSql = xSql & "  FROM ("
	'             ▽▽▽▽ WK_TBL - ここから ▽▽▽▽
	xSql = xSql & "SELECT IsNull(WK_ﾒﾆｭｰ部門.企業CD      , WK_時間.企業CD      ) AS 企業CD"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰ部門.店舗CD      , WK_時間.店舗CD      ) AS 店舗CD"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰ部門.天候        , WK_時間.天候        ) AS 天候"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰ部門.行番号      , WK_時間.行番号      ) AS 行番号"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰ部門.累計表示区分, WK_時間.累計表示区分) AS 累計表示区分"
	xSql = xSql & "     , WK_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , WK_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , WK_ﾒﾆｭｰ部門.金額 AS ﾒﾆｭｰ部門別金額"
	xSql = xSql & "     , WK_ﾒﾆｭｰ部門.累計金額 AS ﾒﾆｭｰ部門別累計"
	xSql = xSql & "     , WK_時間.時間出力順"
	xSql = xSql & "     , WK_時間.時間名称"
	xSql = xSql & "     , WK_時間.売上 AS 時間売上"
	xSql = xSql & "     , WK_時間.客数 AS 時間客数"
	xSql = xSql & "     , WK_時間.累計売上 AS 時間売上累計"
	xSql = xSql & "     , WK_時間.累計客数 AS 時間客数累計"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰ部門.対象期間F   , WK_時間.対象期間F   ) AS 対象期間F"
	xSql = xSql & "     , IsNull(WK_ﾒﾆｭｰ部門.対象期間T   , WK_時間.対象期間T   ) AS 対象期間T"
	xSql = xSql & "  FROM ("
	'                      ↓ WK_ﾒﾆｭｰ部門 - ﾒﾆｭｰ部門CD順に行番号を付与したデータ ↓
	xSql = xSql & "        SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ROW_NUMBER() OVER (PARTITION BY 企業CD, 店舗CD ORDER BY ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD) AS 行番号"
	xSql = xSql & "             , ﾒﾆｭｰ部門CD"
	xSql = xSql & "             , ﾒﾆｭｰ部門名称"
	xSql = xSql & "             , 天候"
	xSql = xSql & "             , 累計表示区分"
	xSql = xSql & "             , 金額"
	xSql = xSql & "             , 累計金額"
	xSql = xSql & "             , 対象期間F"
	xSql = xSql & "             , 対象期間T"
	xSql = xSql & "          FROM ("
	'                              ↓ ﾒﾆｭｰ部門別の明細 ↓
	xSql = xSql & "                SELECT WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "                     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "                     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , SUM(金額) AS 金額"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN SUM(合計金額)"
	xSql = xSql & "                            ELSE NULL"
	xSql = xSql & "                        END AS 累計金額"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FCﾒﾆｭｰ部門売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FCﾒﾆｭｰ部門売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FCﾒﾆｭｰ部門売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FCﾒﾆｭｰ部門売上.店舗CD"
	xSql = xSql & "                 WHERE WK_KEY.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "                   AND WK_KEY.作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "                     , ﾒﾆｭｰ部門CD"
	xSql = xSql & "                     , ﾒﾆｭｰ部門名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                HAVING (   SUM(金額) <> 0"
	xSql = xSql & "                        OR CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                                THEN SUM(合計金額)"
	xSql = xSql & "                                ELSE 0"
	xSql = xSql & "                            END <> 0"
	xSql = xSql & "                       )"
	'                              ↓ ﾒﾆｭｰ部門の合計 ↓
	xSql = xSql & "                 UNION "
	xSql = xSql & "                SELECT WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 99999"
	xSql = xSql & "                     , 99999"
	xSql = xSql & "                     , '合　計'"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , IsNull(SUM(金額), 0) AS 金額"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN IsNull(SUM(合計金額), 0)"
	xSql = xSql & "                            ELSE 0"
	xSql = xSql & "                        END AS 累計金額"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FCﾒﾆｭｰ部門売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FCﾒﾆｭｰ部門売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FCﾒﾆｭｰ部門売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FCﾒﾆｭｰ部門売上.店舗CD"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "               ) WA_FCﾒﾆｭｰ部門売上"
	xSql = xSql & "       ) WK_ﾒﾆｭｰ部門"
	xSql = xSql & "  FULL JOIN"
	xSql = xSql & "       ("
	'                      ↓ WK_時間 - 時間出力順に行番号を付与したデータ ↓
	xSql = xSql & "        SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , ROW_NUMBER() OVER (PARTITION BY 企業CD, 店舗CD ORDER BY 時間出力順) AS 行番号"
	xSql = xSql & "             , 時間出力順"
	xSql = xSql & "             , 時間名称"
	xSql = xSql & "             , 累計表示区分"
	xSql = xSql & "             , 天候"
	xSql = xSql & "             , 売上"
	xSql = xSql & "             , 客数"
	xSql = xSql & "             , 累計売上"
	xSql = xSql & "             , 累計客数"
	xSql = xSql & "             , 対象期間F"
	xSql = xSql & "             , 対象期間T"
	xSql = xSql & "          FROM ("
	'                              ↓ 時間別の明細 ↓
	xSql = xSql & "                SELECT WK_KEY.企業CD"'
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 時間出力順"
	xSql = xSql & "                     , 時間名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , SUM(売上) AS 売上"
	xSql = xSql & "                     , SUM(客数) AS 客数"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN SUM(累計売上)"
	xSql = xSql & "                            ELSE NULL"
	xSql = xSql & "                        END AS 累計売上"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN SUM(累計客数)"
	xSql = xSql & "                            ELSE NULL"
	xSql = xSql & "                        END AS 累計客数"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FC時間別売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FC時間別売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FC時間別売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FC時間別売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FC時間別売上.店舗CD"
	xSql = xSql & "                 WHERE WK_KEY.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "                   AND WK_KEY.作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "                   AND 時間出力順 <> 0"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 時間出力順"
	xSql = xSql & "                     , 時間名称"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	'                              ↓ 時間別の合計 ↓
	xSql = xSql & "                 UNION "
	xSql = xSql & "                SELECT WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , 999"
	xSql = xSql & "                     , '合　計'"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , IsNull(SUM(売上), 0) AS 売上"
	xSql = xSql & "                     , IsNull(SUM(客数), 0) AS 客数"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN IsNull(SUM(累計売上), 0)"
	xSql = xSql & "                            ELSE 0"
	xSql = xSql & "                        END AS 累計売上"
	xSql = xSql & "                     , CASE WHEN WK_KEY.累計表示区分 = 1"
	xSql = xSql & "                            THEN IsNull(SUM(累計客数), 0)"
	xSql = xSql & "                            ELSE 0"
	xSql = xSql & "                        END AS 累計客数"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "                  FROM (" & xSqlCommon & ") WK_KEY"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       WA_FC時間別売上"
	xSql = xSql & "                    ON WK_KEY.SESSIONID = WA_FC時間別売上.SESSIONID"
	xSql = xSql & "                   AND WK_KEY.作成日時  = WA_FC時間別売上.作成日時"
	xSql = xSql & "                   AND WK_KEY.企業CD    = WA_FC時間別売上.企業CD"
	xSql = xSql & "                   AND WK_KEY.店舗CD    = WA_FC時間別売上.店舗CD"
	xSql = xSql & "                 WHERE 時間出力順 <> 0"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       WK_KEY.企業CD"
	xSql = xSql & "                     , WK_KEY.店舗CD"
	xSql = xSql & "                     , WK_KEY.累計表示区分"
	xSql = xSql & "                     , WK_KEY.天候"
	xSql = xSql & "                     , WK_KEY.対象期間F"
	xSql = xSql & "                     , WK_KEY.対象期間T"
	xSql = xSql & "               ) WA_FC時間別売上"
	xSql = xSql & "       ) WK_時間"
	xSql = xSql & "    ON WK_ﾒﾆｭｰ部門.企業CD = WK_時間.企業CD"
	xSql = xSql & "   AND WK_ﾒﾆｭｰ部門.店舗CD = WK_時間.店舗CD"
	xSql = xSql & "   AND WK_ﾒﾆｭｰ部門.行番号 = WK_時間.行番号"
	xSql = xSql & "       ) WK_TBL"
	'             △△△△ WK_TBL - ここまで △△△△
	objconn.execute xSql
	If err <> 0 Then
        Call asOutputLogTxt("afInsertSvaWk","crw.asp",xSql,"")
		Exit Function
	End If
	
	
	'正常終了
	afInsertSvaWk = True
End Function

'************************************************************************
'*  関数名　　: afDeleteSvaWk
'*  機能概要　: 累計のみのレコードを削除
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev11.9.3 新規作成 by 田坂
'************************************************************************
Function afDeleteSvaWk()
	Dim xSql
	
	afDeleteSvaWk = False

    xSql = ""
    xSql = xSql & " DELETE"
    xSql = xSql & " FROM"
    xSql = xSql & "     SVA_営業報告 "
    xSql = xSql & " WHERE"
    xSql = xSql & "     SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & "     AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & "     AND 企業CD + 店舗CD IN ( "
    xSql = xSql & "         SELECT"
    xSql = xSql & "             B.企業CD + B.店舗CD "
    xSql = xSql & "         FROM"
    xSql = xSql & "             SVA_営業報告 B "
    xSql = xSql & "         WHERE"
    xSql = xSql & "             B.SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & "             AND B.作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & "         GROUP BY"
    xSql = xSql & "             B.企業CD"
    xSql = xSql & "             , B.店舗CD "
    xSql = xSql & "         HAVING"
    xSql = xSql & "            0 = ISNULL(SUM(B.ﾒﾆｭｰｸﾞﾙｰﾌﾟ別金額), 0)"
    xSql = xSql & "              + ISNULL(SUM(B.時間帯客数), 0)"
    xSql = xSql & "              + ISNULL(SUM(B.時間帯売上), 0)"
    xSql = xSql & "              + ISNULL(SUM(B.ﾒﾆｭｰ部門別金額), 0) "
    xSql = xSql & "              + ISNULL(SUM(B.時間客数), 0)"
    xSql = xSql & "              + ISNULL(SUM(B.時間売上), 0)"
    xSql = xSql & "     ) "
	
	objconn.execute xSql
	If err <> 0 Then
        Call asOutputLogTxt("afDeleteSvaWk","crw.asp",xSql,"")
		Exit Function
	End If
	
	'正常終了
	afDeleteSvaWk = True
End Function

'************************************************************************
'*  関数名　　: afUpdateWorkDataDisplayName
'*  機能概要　: ワークデータの表示企業/店舗名を更新
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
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
	If Not cfGetRptDispConf(aplngKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVA_営業報告", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
        Call asOutputLogTxt("afUpdateWorkDataDisplayName","crw.asp","","帳票表示設定取得エラー")
		apintErrCd = P_CON_ERR_DATABASE_ERROR
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVA_営業報告"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVA_営業報告"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
        Call asOutputLogTxt("afUpdateWorkDataDisplayName","crw.asp",xSql,"")
		apintErrCd = P_CON_ERR_DATABASE_ERROR
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & " UPDATE SVA_営業報告 "
	xSql = xSql & " SET"
	xSql = xSql & "     企業CDL = B.企業CDL"
	xSql = xSql & "     , 企業名称L = B.企業名称L "
	xSql = xSql & " FROM"
	xSql = xSql & "     ( "
	xSql = xSql & "         SELECT"
	xSql = xSql & "             企業CDL"
	xSql = xSql & "             , 企業名称L "
	xSql = xSql & "         FROM"
	xSql = xSql & "             SVA_営業報告 "
	xSql = xSql & "         WHERE"
	xSql = xSql & "             SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "             AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "             AND 企業CD <> 99999999 "
	xSql = xSql & "             AND 店舗CD <> 99999"
	xSql = xSql & "     ) B "
	xSql = xSql & " WHERE"
	xSql = xSql & "     SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "     AND 作成日時 = '" & apstrSysDate & "'"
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
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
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
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
'************************************************************************
Function afOpenRpt()
	Dim xSql
	Dim xobjSvf		'帳票エンジン

On Error Resume Next
	
	afOpenRpt = False
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , Right('00000000' + Convert(Varchar, 企業CD), 9) + Right('0000' + Convert(Varchar, 店舗CD), 5) AS 改ページキー"
	xSql = xSql & "  FROM SVA_営業報告"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_PDFALL,P_CON_PHASE_PDFSELECT
		xSql = xSql & "   AND 作成日時 = '" & Request("CreateDate") & "'"
		Select Case Cint(Request("processing"))
		Case P_CON_PHASE_PDFSELECT
			xSql = xSql & "   AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
		End Select
	Case Else
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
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
	xSql = xSql & "     , 段落番号"
	xSql = xSql & "     , 行番号"
	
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
			SubPdfWin = window.open('../tar020/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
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
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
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
			xMsg = Replace(MSG_INF006, "{0}", "売上基本マスタ")
		Case P_CON_ERR_KIGYOU
			xMsg = "企業マスタより決算月・決算日を取得できませんでした"
		Case P_CON_ERR_TENPO
			xMsg = "店舗マスタに必要なデータが存在しませんでした"
		Case P_CON_ERR_TOTAL	
			xMsg = "売上基本マスタに相違があるため表示できません。<br>同一条件(基本マスタ)で絞り込んでください"
		Case Else
			xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	End Select
%>
<br>
<body>
<table border="0" cellspacing="0" cellpadding="0" align="center" width="100%">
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
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
'************************************************************************
Sub asCreateHtml_Jouken()
Dim xTenpoDataTbl()
Dim xTenpoDataCnt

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
            <td id="taishoubi"></td>
        </tr>
<%
		Select Case SESSION("PROCID")
        Case P_CON_PROGRAM_ID_SEE,P_CON_PROGRAM_ID_SOR
%>
        <tr id="trZeeZorKigyoumei">
            <td width="60px">
<%
			Select Case SESSION("PROCID")
			Case P_CON_PROGRAM_ID_SEE
%>
				企業名(R)
<%
	        Case P_CON_PROGRAM_ID_SOR
%>
				企業名(E)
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
            <td width="60px">店舗名</td>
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
	<input type="hidden" id="hidTaishoubi" value="<%=apstrReqHeader%>">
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
			asjControlButtondisplay();
			asjGetMeisai();
        });

        //次のデータボタン押下時
        $("#btnNextData").click(function () {
			$("#selTenpo_meisai").get(0).selectedIndex = $("#selTenpo_meisai").get(0).selectedIndex + 1
			asjControlButtondisplay();
			asjGetMeisai();
        });

        //全店舗PDF出力ボタン押下時
        $("#btnPDFAll").click(function () {
			//ボタン非表示
			asjDisplayProcessing(false,false,false);
			//Ajax処理
            $("#divMeisaiForPDF").load("../tar020/crw.asp"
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
            $("#divMeisaiForPDF").load("../tar020/crw.asp"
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
	
	//検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
	asjSetCookieForPageMove(<%= P_CON_PHASE_CHANGEPAGE %>);
	
    //ボタン非表示
    asjDisplayProcessing(false,true,false);

	//Ajax処理
	$("#divMeisai_meisai").load("../tar020/crw.asp"
		, {
		processing		: <%= P_CON_PHASE_CHANGEPAGE %>
		,TenpoCD		: jTenpoCD
		,CreateDate		: "<%= apstrSysDate %>"
		,selKigyoList	: "<%= request("selKigyoList") %>"
		}
	, function(text, status) {
	    if (asjExecute_CallBack(text, status)){
			if (text.indexOf("<%= MSG_INF007 %>") == -1){
				//詳細分析ボタン表示
	 			$("#imgDetail").show();
	 			//ie6で店舗selectが残るので開いて閉じる
	 			$("#divKensaku").toggle();
	 			$("#divKensaku").toggle();
	 		}
		}
	})
}
</script>
<%
	'操作監視履歴(検索終了)
	If (PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If

End Sub

'************************************************************************
'*  関数名　: afGetTenpo
'*  機能概要: 検索結果店舗取得
'*  引数　　: rTenpoDataTbl：結果が格納される配列
'*			: rTenpoDataCnt：検索結果レコード数 
'*  備考　　:
'*  更新履歴: Rev11.6.29 新規作成 by 田坂
'************************************************************************
Function afGetTenpo(ByRef rTenpoDataTbl,ByRef rTenpoDataCnt)
	Dim xSql
	Dim xResult

    xSql = ""
    xSql = xSql & " SELECT DISTINCT"
    xSql = xSql & "     RIGHT ('0000000' + CONVERT(VARCHAR, E.企業CD), 8) + RIGHT ('0000' + CONVERT(VARCHAR, E.店舗CD), 5) "
    xSql = xSql & "     , CASE E.店舗CD "
    xSql = xSql & "         WHEN 99999 THEN '★総合計★' "
    xSql = xSql & "         ELSE E.店舗名称 "
    xSql = xSql & "         END"
    xSql = xSql & "     , CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END "
    xSql = xSql & "     , E.店舗CD"
    xSql = xSql & " FROM"
    xSql = xSql & "     SVA_営業報告 E "
    xSql = xSql & " WHERE"
    xSql = xSql & "     E.SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & "     AND E.作成日時 = '" & apstrSysDate & "'"
    Select Case CInt(Request("Shuturyoku"))
	Case P_CON_SHUTURYOKU_TENPO
		xSql = xSql & "     AND E.店舗CD <> '99999'"
    Case P_CON_SHUTURYOKU_GOUKEI
		xSql = xSql & "     AND E.店舗CD = 99999 "
    End Select

	'総合計出力対象の場合、ｾﾚｸﾄﾎﾞｯｸｽ選択肢に「総合計」追加
    Select Case CInt(Request("Shuturyoku"))
    Case P_CON_SHUTURYOKU_ALL
		xSql = xSql & " UNION ( SELECT '9999999999999','★総合計★',99999999,99999) "
    End Select
    xSql = xSql & " ORDER BY"
    xSql = xSql & "     CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END"
    xSql = xSql & "     , E.店舗CD"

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
'*  更新履歴　: Rev11.6.29 新規作成 by 田坂
'************************************************************************
Sub asCreateHtml_Meisai()
Dim xMeisaiDataTbl()
Dim xMeisaiDataCnt
Dim xIdx
Dim xKigyoumei
Dim xBackColorIdx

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
<!-- 明細 -->
	<br>
	<table class="tbl_radius tbl_shadow tbl_center tableMeisai">
        <col width="105px">
        <col width="63px">
        <col width="84px">
        <col width="63px">
        <col width="63px">
        <col width="84px">
        <col width="63px">
        <thead>
	        <tr><td>■時間帯別</td></tr>
	        <tr>
	            <td class="cell_header cell_center" rowspan="2">時間帯</td>
	            <td class="cell_header cell_center" colspan="3">金額</td>
	            <td class="cell_header cell_center" colspan="3">累計</td>
            </tr>
	        <tr>
	            <td class="cell_header cell_center">客数</td>
	            <td class="cell_header cell_center">売上</td>
	            <td class="cell_header cell_center">客単価</td>
	            <td class="cell_header cell_center">客数</td>
	            <td class="cell_header cell_center">売上</td>
	            <td class="cell_header cell_center">客単価</td>
	        </tr>
        </thead>
        <tbody>
<%
            xBackColorIdx = 0
			for xIdx = 0 To ubound(xMeisaiDataTbl,2)
				if xMeisaiDataTbl(0,xIdx) = "1" and len(xMeisaiDataTbl(8,xIdx)) then
					if xMeisaiDataTbl(7,xIdx) = "合　計" then
%>
						</tbody>
						<tfoot>
						    <tr>
						        <td class="cell_header cell_center">合計</td>
						        <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(8,xIdx))%></td>
						        <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(9,xIdx))%></td>
						        <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(10,xIdx))%></td>
						        <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(11,xIdx))%></td>
						        <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(12,xIdx))%></td>
						        <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(13,xIdx))%></td>
						    </tr>
						</tfoot>
<%
					else
%>
						<tr>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_center"><%=xMeisaiDataTbl(7,xIdx)%></td>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(8,xIdx))%></td>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(9,xIdx))%></td>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(10,xIdx))%></td>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(11,xIdx))%></td>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(12,xIdx))%></td>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(13,xIdx))%></td>
						</tr>
<%
                        xBackColorIdx = xBackColorIdx + 1
					end if
				end if
			next
%>
    </table>
	<br>
	<table class="tbl_radius tbl_shadow tbl_center tableMeisai">
        <col width="105px">
        <col width="63px">
        <col width="84px">
        <col width="63px">
        <col width="63px">
        <col width="84px">
        <col width="63px">
        <thead>
	        <tr><td>■時間別</td></tr>
	        <tr>
	            <td class="cell_header cell_center" rowspan="2">時間帯</td>
	            <td class="cell_header cell_center" colspan="3">金額</td>
	            <td class="cell_header cell_center" colspan="3">累計</td>
            </tr>
	        <tr>
	            <td class="cell_header cell_center">客数</td>
	            <td class="cell_header cell_center">売上</td>
	            <td class="cell_header cell_center">客単価</td>
	            <td class="cell_header cell_center">客数</td>
	            <td class="cell_header cell_center">売上</td>
	            <td class="cell_header cell_center">客単価</td>
	        </tr>
        </thead>
        <tbody>
<%
			xBackColorIdx = 0
			for xIdx = 0 To ubound(xMeisaiDataTbl,2)
				if xMeisaiDataTbl(0,xIdx) = "2" and len(xMeisaiDataTbl(20,xIdx)) then
					if xMeisaiDataTbl(19,xIdx) = "合　計" then
%>
						</tbody>
						<tfoot>
						    <tr>
						        <td class="cell_header cell_center">合計</td>
						        <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(20,xIdx))%></td>
						        <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(21,xIdx))%></td>
						        <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(22,xIdx))%></td>
						        <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(23,xIdx))%></td>
						        <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(24,xIdx))%></td>
						        <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(25,xIdx))%></td>
						    </tr>
						</tfoot>
<%
					else
%>
						<tr>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_center"><%=xMeisaiDataTbl(19,xIdx)%></td>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(20,xIdx))%></td>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(21,xIdx))%></td>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(22,xIdx))%></td>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(23,xIdx))%></td>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(24,xIdx))%></td>
						    <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(25,xIdx))%></td>
						</tr>
<%
						xBackColorIdx = xBackColorIdx + 1
					end if
				end if
			next
%>
    </table>
	<br>
	<table class="tbl_radius tbl_shadow tbl_center tableMeisai">
        <col width="105px">
        <col width="147px">
        <col width="147px">
        <thead>
	        <tr><td colspan="2">■メニューグループ別</td></tr>
	        <tr>
	            <td class="cell_header cell_center">グループ名</td>
	            <td class="cell_header cell_center">金額</td>
	            <td class="cell_header cell_center">累計</td>
            </tr>
        </thead>
        <tbody>
<%
			xBackColorIdx = 0
			for xIdx = 0 To ubound(xMeisaiDataTbl,2)
				if xMeisaiDataTbl(0,xIdx) = "1" and len(xMeisaiDataTbl(4,xIdx)) then
					if xMeisaiDataTbl(3,xIdx) = "合　計" then
%>
        </tbody>
        <tfoot>
	        <tr>
	            <td class="cell_header cell_center">合計</td>
	            <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(4,xIdx))%></td>
	            <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(5,xIdx))%></td>
	        </tr>
        </tfoot>
<%
					else
%>
	        <tr>
	            <td class="BackColor<%=xBackColorIdx mod 2%> cell_center"><%=xMeisaiDataTbl(3,xIdx)%></td>
	            <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(4,xIdx))%></td>
	            <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(5,xIdx))%></td>
	        </tr>
<%
                        xBackColorIdx = xBackColorIdx + 1
					end if
				end if
			next
%>
        
    </table>
	<br>
	<table class="tbl_radius tbl_shadow tbl_center tableMeisai">
        <col width="105px">
        <col width="147px">
        <col width="147px">
        <thead>
	        <tr><td colspan="2">■メニュー部門別</td></tr>
	        <tr>
	            <td class="cell_header cell_center">部門</td>
	            <td class="cell_header cell_center">金額</td>
	            <td class="cell_header cell_center">累計</td>
            </tr>
        </thead>
        <tbody>
<%
			xBackColorIdx = 0
			for xIdx = 0 To ubound(xMeisaiDataTbl,2)
				if xMeisaiDataTbl(0,xIdx) = "2" and len(xMeisaiDataTbl(16,xIdx)) then
					if xMeisaiDataTbl(15,xIdx) = "合　計" then
%>
        </tbody>
        <tfoot>
	        <tr>
	            <td class="cell_header cell_center">合計</td>
	            <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(16,xIdx))%></td>
	            <td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl(17,xIdx))%></td>
	        </tr>
        </tfoot>
<%
					else
%>
	        <tr>
	            <td class="BackColor<%=xBackColorIdx mod 2%> cell_center"><%=xMeisaiDataTbl(15,xIdx)%></td>
	            <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(16,xIdx))%></td>
	            <td class="BackColor<%=xBackColorIdx mod 2%> cell_right"><%=afFormatNumber(xMeisaiDataTbl(17,xIdx))%></td>
	        </tr>
<%
                        xBackColorIdx = xBackColorIdx + 1
					end if
				end if
			next
%>
    </table>
<script type="text/javascript">
    //=================================================
    // 画面ロード時
    //=================================================
    $(function () {

        //明細に交互に色を付ける
        $('.BackColor0').addClass("cell_field_odd");
        $('.BackColor1').addClass("cell_field_even");
        
        $("#taishoubi").text('<%=xMeisaiDataTbl(27,0)%>');
    })
</script>
<%
End Sub

'************************************************************************
'*  関数名　: afGetMeisaiData
'*  機能概要: 明細表示用データ取得
'*  引数　　: rMeisaiDataTbl：結果が格納される配列
'*			: rMeisaiDataCnt：検索結果レコード数 
'*  備考　　:
'*  更新履歴: Rev11.6.29 新規作成 by 田坂
'************************************************************************
Function afGetMeisaiData(ByRef rMeisaiDataTbl,ByRef rMeisaiDataCnt)
	Dim xSql
	Dim xResult

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     E.段落番号"
	xSql = xSql & "     , E.行番号"
	xSql = xSql & "     , E.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , E.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , E.ﾒﾆｭｰｸﾞﾙｰﾌﾟ別金額"
	xSql = xSql & "     , E.ﾒﾆｭｰｸﾞﾙｰﾌﾟ別累計"
	xSql = xSql & "     , E.時間帯出力順"
	xSql = xSql & "     , E.時間帯名称"
	xSql = xSql & "     , E.時間帯客数"
	xSql = xSql & "     , E.時間帯売上"
	xSql = xSql & "     , E.時間帯客単価"
	xSql = xSql & "     , E.時間帯客数累計"
	xSql = xSql & "     , E.時間帯売上累計"
	xSql = xSql & "     , E.時間帯客単価累計"
	xSql = xSql & "     , E.ﾒﾆｭｰ部門CD"
	xSql = xSql & "     , E.ﾒﾆｭｰ部門名称"
	xSql = xSql & "     , E.ﾒﾆｭｰ部門別金額"
	xSql = xSql & "     , E.ﾒﾆｭｰ部門別累計"
	xSql = xSql & "     , E.時間出力順"
	xSql = xSql & "     , E.時間名称"
	xSql = xSql & "     , E.時間客数"
	xSql = xSql & "     , E.時間売上"
	xSql = xSql & "     , E.時間客単価"
	xSql = xSql & "     , E.時間客数累計"
	xSql = xSql & "     , E.時間売上累計"
	xSql = xSql & "     , E.時間客単価累計 "
	xSql = xSql & "     , E.店舗CD "
	xSql = xSql & "     , E.対象日 "
	xSql = xSql & "     , E.企業CD "
	xSql = xSql & " FROM"
	xSql = xSql & "     SVA_営業報告 E "
	xSql = xSql & " WHERE"
	xSql = xSql & "     E.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "     AND E.作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "     AND RIGHT ('0000000' + CONVERT(VARCHAR, E.企業CD), 8) + RIGHT ('0000' + CONVERT(VARCHAR, E.店舗CD), 5) = '" & Request("TenpoCD") & "'"

	'SQL実行
	xResult = cfMkArraySearchData(xSql,rMeisaiDataCnt,rMeisaiDataTbl,true)
	Select Case xResult
		Case SQL_NG
			Call asOutputLogTxt("afGetMeisaiData","crw.asp",xSql,"")
			asErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
		Case SQL_DATA_NONE
			if Request("TenpoCD") = 9999999999999 then
%>
			<script type="text/javascript">
					$("#btnPDFSELECT").hide();
//					$("#taishoubi").text($("#hidTaishoubi").val());
					$("#taishoubi").text("");
			</script>
<%
				asErrorHTML(P_CON_ERR_TOTAL)
			else
				asErrorHTML(P_CON_ERR_NODATA)
			end if
			Exit Function
	End Select
%>
	<script type="text/javascript">
			$("#btnPDFSELECT").show();
	</script>
<%
	afGetMeisaiData = True

End Function

'************************************************************************
'*  関数名		: afGetKigyouNM
'*  機能概要	: 企業略称を取得
'*  引数		: vKigyouCD：企業CD
'*  戻り値		: 企業名称
'*  備考		:
'*  更新履歴	: Rev11.6.29 新規作成 by 田坂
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
	Select Case cfGetSearchData(xSql,xResult,true)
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
'*  更新履歴	: Rev11.6.30 新規作成 by 田坂
'************************************************************************
Function afFormatNumber(ByVal vNumber)
	if IsNull(vNumber) then
		afFormatNumber = vNumber
		exit function
	end if

	afFormatNumber = FormatNumber(ccur(vNumber),0,0,0,-1)
End Function

'************************************************************************
'*  関数名　　: afCheckUriageKihonMaster() 
'*  機能概要　: 売上基本マスタの存在チェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev11.9.5 新規作成 by 田坂
'************************************************************************
Function afCheckUriageKihonMaster
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()

	xSql = ""
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & "     'X' "
	xSql = xSql & " FROM"
	xSql = xSql & "     M_売上基本 M "
	xSql = xSql & " WHERE"
	xSql = xSql & "     M.企業CD IN ( "
	xSql = xSql & "         SELECT DISTINCT"
	xSql = xSql & "             MT.表示企業CD "
	xSql = xSql & "         FROM"
	Select Case Session("PROCID")
	Case P_CON_PROGRAM_ID_HONBU
		xSql = xSql & "             MT_店舗選択表示 MT"
	Case P_CON_PROGRAM_ID_SEE
		xSql = xSql & "             MT_店舗選択表示_See MT"
	Case P_CON_PROGRAM_ID_SOR
		xSql = xSql & "             MT_店舗選択表示_Sor MT"
	Case P_CON_PROGRAM_ID_SVR
		xSql = xSql & "             MT_店舗選択表示_Svr MT"
	End Select
	xSql = xSql & "         WHERE"
	xSql = xSql & "             MT.ﾛｸﾞｵﾝ企業CD = " & Session("wk_ComCD")
	xSql = xSql & "     )"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)	
		Case SQL_NG
            Call asOutputLogTxt("afCheckUriageKihonMaster","crw.asp",xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_URIAGE
			Exit Function
	End Select
	
	'正常終了
	afCheckUriageKihonMaster = True

End Function
%>
