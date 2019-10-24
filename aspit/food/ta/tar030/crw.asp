<%@ Language=VBScript %>
<%option explicit%>
<%Response.Buffer = TRUE%> 
<%
Response.Charset = "Shift_JIS"
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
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
'************************************************************************
'*  ファイル名: crw.asp
'*  機能概要　: レポートのプレビュー画面を作成
'*  備考　　　:
'*  更新履歴　: Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'*            : Rev 14.10.21 includeファイルの変更  by 末永
'*	          : Rev 15.6.5 平均客数算出方法変更 by 田中
'************************************************************************
	'■ 変数宣言
	Dim apintErrCd				'エラーコード
	Dim apstrSysDate			'ｼｽﾃﾑ日付
	Dim aplngKigyoCd			'ﾛｸﾞｵﾝ企業CD
	Dim apblnFlgSummary			'総合計表示フラグ(店舗絞込み時は非表示)
	Dim apblnFlgUriKihonDiff	'売上基本マスタの相違フラグ(True:相違あり False:相違なし)
	Dim apintPrevFlg			'出力フラグ(0:グラフ(金額/数量) 1:プレビュー 2:グラフ(構成比))
	'前画面入力値
	Dim apintReqJikan			'表示時間(1:来店時間 2:精算時間)
	Dim apintReqJyoken			'引継検索条件(1:年度 2:月度 3:日)
	Dim apintReqSort			'出力順(1:客数順 2:金額順 3:時間順)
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
	Dim apblnReqTenpoNoselect	'店舗選択無しﾌﾗｸﾞ
' Add -S- Rev 13.2.27
	Dim apintReqToraCorpFlg		'虎Corpのフラグ(0:OFF/1:ON)
	Dim apintReqOutputType		'出力種類(0:時間別売上一覧 1:IN/OUT別時間別売上一覧)
' Add -E- Rev 13.2.27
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
	Dim apstrLoopKigyoNm		'企業名称
	Dim aparrLoopOutSort(47)	'時間表示順位
	Dim apintLoopBunseki		'分析時間単位
	Dim apstrLoopDateFrom		'明細対象期間FROM(日付)
	Dim apstrLoopDateTo			'明細対象期間TO(日付)

	'時間帯マスタ(比較用)
	Dim apWkJikanTai()


	Dim apintFcKbn              'FC区分
	Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	Dim apstrKiten              '基点日
	Dim apstrSelKigyoCd			'選択企業コード
	Dim apstrTenpoData			'店舗選択
	Dim apintTenpoKbn			'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)

	Dim apTaishoubi_KigyouTenpo()	'明細部の対象日表示用
	Dim apTaishoubi_Meisai()			'明細部の対象日表示用
	
	'主処理
	Call asMain

'************************************************************************
'*	関数名	  : asMain 
'*	機能概要  : メイン処理
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'************************************************************************
Sub asMain()
	Dim xIdx
	Dim xCol

On Error Resume Next
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
' Add -S- Rev 13.2.27
	If Request("hidProcId") <> "" Then
		SESSION("PROCID") = Request("hidProcId")
	End If
' Add -E- Rev 13.2.27
	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	aplngKigyoCd = Session("wk_ComCD")
	apstrSysDate = cfSetDatetime()
	apblnFlgSummary      = False
	apblnFlgUriKihonDiff = False

' Upd -S- Rev 13.2.27
'	apintFcKbn       = Right(Trim(CStr(SESSION("PROCID"))), 1)
	If Right(Trim(CStr(SESSION("PROCID"))), 1) = "5" Or Right(Trim(CStr(SESSION("PROCID"))), 1) = "8" Then
		apintFcKbn       = CStr(CInt(Right(Trim(CStr(SESSION("PROCID"))), 1)) - 5)
	Else
		apintFcKbn       = Right(Trim(CStr(SESSION("PROCID"))), 1)
	End If
' Upd -E- Rev 13.2.27
	apstrSvrUserId   = Session("LogonId")			'ﾛｸﾞｲﾝﾕｰｻﾞｰID
    apintTenpoKbn	 = Session("Wk_ComType")

	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------
	apintReqJikan  = CInt(Request("hidJikan"))		'表示時間(1:来店時間 2:清算時間)
	apintReqSort   = CInt(Request("hidSort"))		'出力順(1:客数順 2:金額順 3:時間順)
' Add -S- Rev 13.2.27
	apintReqToraCorpFlg	= CInt(Request("ToraCorpFlg"))	'虎Corpのフラグ(0:OFF/1:ON)
	apintReqOutputType	= CInt(Request("OutputType"))	'出力種類(0:時間別売上一覧 1:IN/OUT別時間別売上一覧)
' Add -E- Rev 13.2.27

	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_PDFALL,P_CON_PHASE_PDFSELECT
' Upd -S- Rev 13.2.27
'	    If Not afOpenRpt Then
	    If Not afOpenRpt(apintReqOutputType) Then
' Upd -E- Rev 13.2.27
		    Call asErrorHTML()
'		    Call cfCloseDatabase
		    Exit Sub
	    End If
        exit sub
    End Select
	
	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------
	apintPrevFlg   = CInt(Request("hidPrevFlg"))	'出力フラグ(0:グラフ(金額/数量) 1:プレビュー 2:グラフ(構成比))
'	apintReqJikan  = CInt(Request("hidJikan"))		'表示時間(1:来店時間 2:清算時間)
	apintReqJyoken = CInt(Request("hidJyoken"))		'引継検索条件(1:年度 2:月度 3:日)
'	apintReqSort   = CInt(Request("hidSort"))		'出力順(1:客数順 2:金額順 3:時間順)
	apstrReqFromY  = Request("TaisyoFrom_Year")		'対象年FROM
	apstrReqFromM  = Request("TaisyoFrom_Month")	'対象月FROM
	apstrReqFromD  = Request("TaisyoFrom_Day")		'対象日FROM
	apstrReqToY    = Request("TaisyoTo_Year")		'対象年TO
	apstrReqToM    = Request("TaisyoTo_Month")		'対象月TO
	apstrReqToD    = Request("TaisyoTo_Day")		'対象日TO
'	apstrReqSelKigyo    = Replace(CStr(Request("selKigyoList")), " ", "")	'選択企業CD
	apstrReqSelTenpoCSV = Replace(CStr(Request("selTenpoList")), " ", "")	'選択店舗CD

	If apstrReqSelTenpoCSV = "0" Then
		apblnReqTenpoNoselect = True
	Else
		apblnReqTenpoNoselect = False
	End If

	'店舗が複数の場合、合計表示ﾌﾗｸﾞを立てる
	if Cstr(apintTenpoKbn) <> CON_TENPO then
'		if (InStr(apstrReqSelTenpoCSV, ",") <> 0) or apstrReqSelTenpoCSV = "0" then
			apblnFlgSummary = true
'		end if
	end if

	apstrKiten       = Request("kitenbi")           '基点日
	
	
	select case Session("PROCID") 
' Upd -S- Rev 13.2.27
'	case P_CON_PROGRAM_ID_SVR
	case P_CON_PROGRAM_ID_SVR, P_CON_PROGRAM_ID_SVR_TORA
' Upd -E- Rev 13.2.27
		apstrSelKigyoCd	 = "0"
		apstrReqSelKigyo = "0"
	case else
		apstrSelKigyoCd	 = Request("selKigyoList")		'引継選択企業CD
		apstrReqSelKigyo = Replace(CStr(Request("selKigyoList")), " ", "")	'選択企業CD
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
	end if
	
	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_CHANGEPAGE
	    '----------------------------------------------
	    '　明細HTML生成
	    '----------------------------------------------
' Add -S- Rev 13.2.27
		'出力種類(0:時間別売上一覧)の場合
		If apintReqOutputType = P_CON_OTYPE_NORMAL Then
' Add -E- Rev 13.2.27
			Call asCreateHtml_Meisai
' Add -S- Rev 13.2.27
		'出力種類(1:IN/OUT別時間別売上一覧)の場合
		Else
			Call asCreateHtml_Meisai_InOut
		End If
' Add -E- Rev 13.2.27
        exit sub
    End Select
	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	If Not cfConnectDatabase() Then
		Call asOutputLogTxt("asMain","crw.asp","","DB接続ｴﾗｰ")
		apintErrCd = 99
		Call asErrorHTML()
		Exit Sub
	End If
	'操作監視履歴(検索開始)
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	'----------------------------------------------
	'　売上基本マスタの存在チェック
	'----------------------------------------------
	If Not afCheckUriageKihonMaster() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'----------------------------------------------
	'　表示対象企業データ取得
	'----------------------------------------------
	If Not afGetDispKigyoInfo() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	
	'----------------------------------------------
	'　企業・業態毎ループでワーク登録処理実行
	'----------------------------------------------
	Dim xPrevBunseki		'前処理の分析時間単位
	Dim xPrevOutSort(47,0)	'前処理の出力順(0～47)
	Dim xstrPrevDateFrom	'前処理の対象日付FROM
	Dim xstrPrevDateTo		'前処理の対象日付TO
	
	Dim xIdx_MeisaiTenpo
	Dim xTempTenpoCode
	xIdx_MeisaiTenpo = 0
	'▽▽▽▽▽ 企業/業態分ループ - ここから ▽▽▽▽▽
	For xIdx = 0 To UBound(aparrKigyoGyotaiTbl, 2)
		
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
		apstrLoopKigyoCd    = Trim(CStr(aparrKigyoGyotaiTbl(0, xIdx)))
		apstrLoopGyotaiCd   = Trim(CStr(aparrKigyoGyotaiTbl(1, xIdx)))
		apstrLoopTenpoCdCSV = Trim(CStr(aparrKigyoGyotaiTbl(2, xIdx)))
		apintLoopKessanD    = CInt(Trim(CStr(aparrKigyoGyotaiTbl(3, xIdx))))
		apintLoopKessanM    = CInt(Trim(CStr(aparrKigyoGyotaiTbl(4, xIdx))))
		apintLoopFlgGetudo  = CInt(Trim(CStr(aparrKigyoGyotaiTbl(5, xIdx))))
		apintLoopFlgNendo   = CInt(Trim(CStr(aparrKigyoGyotaiTbl(6, xIdx))))
		apstrLoopKigyoNm    = Trim(CStr(aparrKigyoGyotaiTbl(7, xIdx)))
		For xCol = 0 To 47
			aparrLoopOutSort(xCol) = aparrKigyoGyotaiTbl(xCol + 8, xIdx)
		next
		apintLoopBunseki    = CInt(Trim(CStr(aparrKigyoGyotaiTbl(56, xIdx))))
		
		
		'初回時と企業CDブレイク時、日付を取得(apstrLoopDateFrom、apstrLoopDateTo)
		If xIdx = 0 Then
			Call asGetHiduke()
		Else
			If aparrKigyoGyotaiTbl(0, (xIdx - 1)) <> apstrLoopKigyoCd Then
				Call asGetHiduke()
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
					apTaishoubi_Meisai(xIdx_MeisaiTenpo) = Trim(apstrReqHeader) & "　" & Left(apstrLoopDateFrom, 4) & "年" & Mid(apstrLoopDateFrom, 6, 2) & "月" & Right(apstrLoopDateFrom,2) & "日 ～ " & Left(apstrLoopDateTo, 4) & "年" & Mid(apstrLoopDateTo, 6, 2) & "月" & Right(apstrLoopDateTo,2) & "日"
					xIdx_MeisaiTenpo = xIdx_MeisaiTenpo + 1
				Next
			End Select
		End Select
			
		'合計出力、売上基本マスタ相違判断
		If (xIdx <> 0) And ((apblnFlgUriKihonDiff = False) Or (apblnFlgSummary = True)) Then
			'出力順が異なるかチェック
			For xCol = 0 To 47
				If CInt(aparrLoopOutSort(xCol)) <> CInt(xPrevOutSort(xCol, 0)) Then
					apblnFlgSummary      = False
					apblnFlgUriKihonDiff = True
					Exit For
				End If
			Next
			'分析時間単位が異なるかチェック
			If CInt(xPrevBunseki) <> apintLoopBunseki Then
				apblnFlgSummary      = False
				apblnFlgUriKihonDiff = True
			End If
			'対象期間が異なるかチェック
			If (xstrPrevDateFrom <> apstrLoopDateFrom) Or (xstrPrevDateTo <> apstrLoopDateTo) Then
				apblnFlgSummary      = False
				apblnFlgUriKihonDiff = True
			End If
		End If
		
		'WKデータ作成
		If apintPrevFlg = 1 or apintPrevFlg = P_CON_PHASE_SEARCH Then
			'レポート
' Add -S- Rev 13.2.27
			'出力内容が「総合計」の場合
			If Request("Shuturyoku") = P_CON_SHUTURYOKU_GOUKEI Then
				If apblnFlgUriKihonDiff Then
					'基本マスタ関連に相違あり
					apintErrCd = 2
					Call asErrorHTML()
					Call cfCloseDatabase
					Exit Sub
				End If
			End If

			'出力種類(0:時間別売上一覧)の場合
			If apintReqOutputType = P_CON_OTYPE_NORMAL Then
' Add -E- Rev 13.2.27
				If Not afInsertWorkDataReport() Then	
					Call asErrorHTML()
					Call cfCloseDatabase
					Exit Sub
				End If
' Add -S- Rev 13.2.27
			'出力種類(1:IN/OUT別時間別売上一覧)の場合
			Else
				If Not afInsertWorkDataReport_InOut() Then	
					Call asErrorHTML()
					Call cfCloseDatabase
					Exit Sub
				End If
			End If
' Add -E- Rev 13.2.27
		Else
			'グラフ
			
			If apblnFlgUriKihonDiff Then
				'基本マスタ関連に相違あり
				apintErrCd = 2
				Call asErrorHTML()
				Call cfCloseDatabase
				Exit Sub
			End If
			
			If xIdx = UBound(aparrKigyoGyotaiTbl, 2) Then
				'最終ループ時、ワークデータ登録処理実行
' Add -S- Rev 13.2.27
				'出力種類(0:時間別売上一覧)の場合
				If apintReqOutputType = P_CON_OTYPE_NORMAL Then
					If Not afInsertWorkDataGrafh() Then
						Call asErrorHTML()
						Call cfCloseDatabase
						Exit Sub
					End If
' Add -S- Rev 13.2.27
				'出力種類(1:IN/OUT別時間別売上一覧)の場合
				Else
					If Not afInsertWorkDataGrafh_InOut() Then
						Call asErrorHTML()
						Call cfCloseDatabase
						Exit Sub
					End If
				End If
' Add -E- Rev 13.2.27
			End If
			
		End If
	
	Next
	'△△△△△ 企業/業態分ループ - ここまで △△△△△
	
	
	'----------------------------------------------
	'　表示企業名称の設定(レポート出力時のみ)
	'----------------------------------------------
	If apintPrevFlg = 1 or apintPrevFlg = P_CON_PHASE_SEARCH Then
' Upd -S- Rev 13.2.27
'		If Not afUpdateWorkDataDisplayName() Then
		If Not afUpdateWorkDataDisplayName(apintReqOutputType) Then
' Upd -E- Rev 13.2.27
			Call asErrorHTML()
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
		
	'----------------------------------------------
	'　合計レコードの登録(レポート出力時のみ)
	'----------------------------------------------
	Select Case Cint(Request("Shuturyoku"))
    Case P_CON_SHUTURYOKU_GOUKEI,P_CON_SHUTURYOKU_ALL
		If apblnFlgSummary And (apintPrevFlg = 1 or apintPrevFlg = P_CON_PHASE_SEARCH) Then
' Add -S- Rev 13.2.27
			'出力種類(0:時間別売上一覧)の場合
			If apintReqOutputType = P_CON_OTYPE_NORMAL Then
' Add -E- Rev 13.2.27
				If Not afInsertWorkDataTotal() Then
					Call asErrorHTML()
					Call cfCloseDatabase
					Exit Sub
				End If
' Add -S- Rev 13.2.27
			'出力種類(1:IN/OUT別時間別売上一覧)の場合
			Else
				If Not afInsertWorkDataTotal_InOut() Then
					Call asErrorHTML()
					Call cfCloseDatabase
					Exit Sub
				End If
			End If
' Add -E- Rev 13.2.27
		End If
' Add -S- Rev 13.2.27
		If CStr(apintTenpoKbn) <> CON_TENPO Then
' Add -E- Rev 13.2.27
			Select Case CInt(Request("Shuturyoku"))
			Case P_CON_SHUTURYOKU_GOUKEI
				If not apblnFlgSummary then
					apintErrCd = 2
					Call asErrorHTML()
					Call cfCloseDatabase
					exit sub
				end if
			End Select
' Add -S- Rev 13.2.27
		End If
' Add -E- Rev 13.2.27

	end select
	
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
' Upd -S- Rev 13.2.27
'	    If Not afOpenRpt Then
	    If Not afOpenRpt(apintReqOutputType) Then
' Upd -E- Rev 13.2.27
		    Call asErrorHTML()
		    Call cfCloseDatabase
		    Exit Sub
	    End If
    Case P_CON_PHASE_GRAPH,P_CON_PHASE_GRAPH_KOUSEIHI
        'グラフ表示処理
' Upd -S- Rev 13.2.27
'        If Not afOpenGrf() Then
        If Not afOpenGrf(apintReqOutputType) Then
' Upd -E- Rev 13.2.27
            Call asErrorHTML
            Call cfCloseDatabase
            Exit Sub
        End If
    End Select
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub

'************************************************************************
'*	関数名	  : afGetDispKigyoInfo 
'*	機能概要  : 表示対象企業情報配列の取得
'*	引数	  : 無し
'*	戻り値	  : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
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
			apintErrCd = 99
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
				aparrKigyoGyotaiTbl(xJdx, 0) = Trim(CStr(xarrTempTbl(xJdx, 0)))
			Next
			apintKigyoGyotaiCnt = 1
		Else
			'２回目以降、企業/業態ブレイクを監視
			If (Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx)))) _
					Or (Trim(CStr(xarrTempTbl(1, xIdx - 1))) <> Trim(CStr(xarrTempTbl(1, xIdx)))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoGyotaiTbl(57, apintKigyoGyotaiCnt)
				For xJdx = 0 To 57
					aparrKigyoGyotaiTbl(xJdx, apintKigyoGyotaiCnt) = Trim(CStr(xarrTempTbl(xJdx, xIdx)))
				Next
				apintKigyoGyotaiCnt = apintKigyoGyotaiCnt + 1
			Else
				'同一企業かつ業態の場合、店舗CDを追加
				aparrKigyoGyotaiTbl(2, (apintKigyoGyotaiCnt - 1)) = aparrKigyoGyotaiTbl(2, (apintKigyoGyotaiCnt - 1)) & "," & Trim(CStr(xarrTempTbl(2, xIdx)))
			End If
		End If
	Next
	
	'正常終了
	afGetDispKigyoInfo = True
End Function

'************************************************************************
'*	関数名	  : asGetHiduke 
'*	機能概要  : 対象日付・累積日付を取得
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
'************************************************************************
Sub asGetHiduke()
	Dim xDateF_F		'明細対象期間FROM(日付)
	Dim xDateF_T		'明細対象期間FROM_To(日付)
	Dim xDateT_F		'明細対象期間TO_From(日付)
	Dim xDateT_T		'明細対象期間TO(日付)

On Error Resume Next
	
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
	
	'取得年月日をセット
	apstrLoopDateFrom = xDateF_F
	apstrLoopDateTo   = xDateT_T
	
End Sub

'************************************************************************
'*	関数名	  : afInsertWorkDataReport 
'*	機能概要  : SQL文作成
'*	引数	  : 無し
'*	戻り値	  : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
'*	          : Rev 15.6.5 平均客数算出方法変更 by 田中
'************************************************************************
Function afInsertWorkDataReport()
	Dim xIdx
	Dim xRow
	Dim xSql
	Dim xarrTempTbl()
	Dim xintTempCnt
	Dim xarrJissekiTbl()
	Dim xarrJikantaiTbl()
	Dim xintDataCnt
	Dim	xintJikanSort		'時間出力順
	Dim xintJikantaiSort	'時間帯出力順
	Dim xstrJikantaiNm		'時間帯名称
	Dim xstrJissekiTblNm	'時間別売上ﾃｰﾌﾞﾙ名
	Dim xstrKeihiTblNm		'時間別人件費ﾃｰﾌﾞﾙ名
	Dim xstrDateItemNm		'検索日付ﾌｨｰﾙﾄﾞ

On Error Resume Next
	
	afInsertWorkDataReport = False
	
	'使用するファイル名・フィールド名・対象日付・累計日付を取得
	Select Case apintReqJyoken
		Case 1	'年指定の場合
			xstrJissekiTblNm = "A_月別時間売上F"
			xstrKeihiTblNm   = "B_月別時間別人件費"
			xstrDateItemNm   = "売上年度"
		Case 2	'月指定の場合
			xstrJissekiTblNm = "A_月別時間売上F"
			xstrKeihiTblNm   = "B_月別時間別人件費"
			xstrDateItemNm   = "売上年月"
		Case 3	'日指定の場合
			xstrJissekiTblNm = "A_日別時間売上F"
			xstrKeihiTblNm   = "B_日別時間別人件費"
			xstrDateItemNm   = "売上日"
	End Select
	
    '実績データ取得
    xSql = ""
	xSql = xSql & "SELECT TBL_時間.企業CD"
	xSql = xSql & "     , '" & apstrLoopKigyoNm & "'" 
	xSql = xSql & "     , TBL_時間.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
    If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "     , TBL_天候.天候"
 	Else
		xSql = xSql & "     , 0 AS 天候"
	End If
	'日計を抽出
	xSql = xSql & "     , TBL_時間.時間"
	xSql = xSql & "     , TBL_時間.分"
	If apintReqJikan = 1 Then
		xSql = xSql & "     , TBL_時間.O組数"
		xSql = xSql & "     , TBL_時間.O客数"
		xSql = xSql & "     , TBL_時間.O金額"
	Else
		xSql = xSql & "     , TBL_時間.S組数"
		xSql = xSql & "     , TBL_時間.S客数"
		xSql = xSql & "     , TBL_時間.S金額"
	End If
	xSql = xSql & "     , Round(IsNull(人件費, 0) + 0.49, 0)"
	xSql = xSql & "     , 日数"
	xSql = xSql & "  FROM (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 時間"
	xSql = xSql & "             , 分"
	xSql = xSql & "             , SUM(O組数) AS O組数"
	xSql = xSql & "             , SUM(O客数) AS O客数"
	xSql = xSql & "             , SUM(O金額) AS O金額"
	xSql = xSql & "             , SUM(S組数) AS S組数"
	xSql = xSql & "             , SUM(S客数) AS S客数"
	xSql = xSql & "             , SUM(S金額) AS S金額"
	xSql = xSql & "         FROM (SELECT " & xstrJissekiTblNm & ".企業CD"
	xSql = xSql & "                    , " & xstrJissekiTblNm & ".店舗CD"
	If apintLoopBunseki = 0 Then			
		xSql = xSql & "                    , 時間"
		xSql = xSql & "                    , '00' AS 分"
	Else
		xSql = xSql & "                    , 時間"
		xSql = xSql & "                    , CASE WHEN 分<30 THEN '00' ELSE '30' END 分"
	End If
	xSql = xSql & "                    , O組数"
	xSql = xSql & "                    , O客数"
	xSql = xSql & "                    , O金額"
	xSql = xSql & "                    , S組数"
	xSql = xSql & "                    , S客数"
	xSql = xSql & "                    , S金額"
	xSql = xSql & "                 FROM " & cfGetJissekiDataSubQuery(xstrJissekiTblNm, apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
	xSql = xSql & "                WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "                  AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "                  AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "              ) WKTBL"
	xSql = xSql & "        GROUP BY"
	xSql = xSql & "              企業CD"
	xSql = xSql & "            , 店舗CD"
	xSql = xSql & "            , 時間"
	xSql = xSql & "            , 分"
	xSql = xSql & "       ) TBL_時間"		
    If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "      (SELECT A_日別売上F.企業CD"
		xSql = xSql & "            , A_日別売上F.店舗CD"
		xSql = xSql & "            , A_日別売上F.天候"
		xSql = xSql & "         FROM A_日別売上F" 
		xSql = xSql & "        WHERE 企業CD = " & apstrLoopKigyoCd
		xSql = xSql & "          AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
		xSql = xSql & "          AND 売上日 BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
		xSql = xSql & "      ) TBL_天候"
		xSql = xSql & "   ON TBL_時間.企業CD = TBL_天候.企業CD"
		xSql = xSql & "  AND TBL_時間.店舗CD = TBL_天候.店舗CD"
	end if
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 時間"
	xSql = xSql & "             , 分"
	xSql = xSql & "             , SUM(人件費) AS 人件費"
	xSql = xSql & "          FROM (SELECT " & xstrKeihiTblNm & ".企業CD"
	xSql = xSql & "                     , " & xstrKeihiTblNm & ".店舗CD"
	xSql = xSql & "                     , 人件費"
	If apintLoopBunseki = 0 Then			
		xSql = xSql & "                     , 時間"
		xSql = xSql & "                     , '00' AS 分"
	Else
		xSql = xSql & "                     , 時間"
		xSql = xSql & "                     , CASE WHEN 分<30 THEN '00' ELSE '30' END 分"
	End If
	xSql = xSql & "                  FROM " & xstrKeihiTblNm 
	xSql = xSql & "                 WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "                   AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "                   AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "               ) WKTBL"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 時間"
	xSql = xSql & "             , 分"
	xSql = xSql & "       ) TBL_人件費"
	xSql = xSql & "    ON TBL_時間.企業CD = TBL_人件費.企業CD"	
	xSql = xSql & "   AND TBL_時間.店舗CD = TBL_人件費.店舗CD"	
	xSql = xSql & "   AND TBL_時間.時間   = TBL_人件費.時間"	
	xSql = xSql & "   AND TBL_時間.分     = TBL_人件費.分"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , COUNT(売上日) 日数 "
	xSql = xSql & "          FROM (SELECT A_日別時間売上F.企業CD"
	xSql = xSql & "                     , A_日別時間売上F.店舗CD"
	xSql = xSql & "                     , 売上日"
	xSql = xSql & "                  FROM " & cfGetJissekiDataSubQuery("A_日別時間売上F", apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
	xSql = xSql & "                 WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "                   AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	If apintReqJyoken <> 3 Then
        '日数取得TBLをA_月別時間売上FからA_日別時間売上Fに変更
		xSql = xSql & "                   AND 売上日 BETWEEN '" & apstrLoopDateFrom & "' AND '" & apstrLoopDateTo & "'"
	Else
		xSql = xSql & "                   AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	End If
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       A_日別時間売上F.企業CD"
	xSql = xSql & "                     , A_日別時間売上F.店舗CD"
	xSql = xSql & "                     , 売上日"
	xSql = xSql & "               ) WK_日数"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "       ) TBL_日数"
	xSql = xSql & "    ON TBL_時間.企業CD = TBL_日数.企業CD"	
	xSql = xSql & "   AND TBL_時間.店舗CD = TBL_日数.店舗CD"	
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON TBL_時間.企業CD = M_店舗.企業CD"	
	xSql = xSql & "   AND TBL_時間.店舗CD = M_店舗.店舗CD"	
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       TBL_時間.企業CD"
	xSql = xSql & "     , TBL_時間.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintDataCnt, xarrJissekiTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("afInsertWorkDataReport","crw.asp",xSql,"")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			afInsertWorkDataReport = True
			Exit Function
	End Select
	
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
	Select Case cfMkArraySearchData(xSql, xintDataCnt, xarrJikantaiTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("afInsertWorkDataReport","crw.asp",xSql,"")
			apintErrCd = 99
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
			Select Case cfMkArraySearchData(xSql, xintDataCnt, xarrJikantaiTbl, False)
				Case SQL_NG
					Call asOutputLogTxt("afInsertWorkDataReport","crw.asp",xSql,"")
					apintErrCd = 99
					Exit Function
			End Select
			
		Case SQL_SUCCESS
			If IsNull(xarrJikantaiTbl(0,0)) Then
				Erase xarrJikantaiTbl
				xintDataCnt = 0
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
	
	
	For xRow = 0 To UBound(xarrJissekiTbl, 2)
		
		'時間出力順、名称を設定
		xintJikanSort  = aparrLoopOutSort(CInt(xarrJissekiTbl(5, xRow)) * 2 + Int(CInt(xarrJissekiTbl(6, xRow))/30))
		xstrJikantaiNm = ""
		If CInt(xintJikanSort) <> 0 Then
			xintJikantaiSort = 0
			For xIdx = 0 To (xintDataCnt - 1)
				If Right("00" & xarrJikantaiTbl(1,xIdx),2) > Right("00" & xarrJikantaiTbl(3,xIdx),2) Then
					'開始時 > 終了時(日またぎ)の場合
					If (Right("00" & xarrJikantaiTbl(1, xIdx), 2) & Right("00" & xarrJikantaiTbl(2,xIdx),2)) <= (Right("00" & xarrJissekiTbl(5, xRow), 2) & Right("00" & xarrJissekiTbl(6, xRow), 2)) _
					Or (Right("00" & xarrJikantaiTbl(3, xIdx), 2) & Right("00" & xarrJikantaiTbl(4,xIdx),2)) >  (Right("00" & xarrJissekiTbl(5, xRow), 2) & Right("00" & xarrJissekiTbl(6, xRow), 2)) Then
						'開始時分 <= 実績時分 または 終了時分 > 実績時分 の場合
						xstrJikantaiNm   = xarrJikantaiTbl(5, xIdx)
						xintJikantaiSort = xarrJikantaiTbl(0, xIdx)
					End If
				Else
					If  (Right("00" & xarrJikantaiTbl(1, xIdx), 2) & Right("00" & xarrJikantaiTbl(2, xIdx), 2)) <= (Right("00" & xarrJissekiTbl(5, xRow), 2) & Right("00" & xarrJissekiTbl(6, xRow), 2)) _
					And (Right("00" & xarrJikantaiTbl(3, xIdx), 2) & Right("00" & xarrJikantaiTbl(4, xIdx), 2)) >  (Right("00" & xarrJissekiTbl(5, xRow), 2) & Right("00" & xarrJissekiTbl(6, xRow), 2)) Then
						'開始時分 <= 実績時分 かつ 終了時分 > 実績時分 の場合
						xstrJikantaiNm   = xarrJikantaiTbl(5, xIdx)
						xintJikantaiSort = xarrJikantaiTbl(0, xIdx)
					End If
				End If
			Next
			
			'WKにデータ挿入(時間別データ)
			xSql = ""
			xSql = xSql & "INSERT INTO SVA_営業報告時間"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 天候"
			xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
			xSql = xSql & "     , 時間出力順"
			xSql = xSql & "     , 時間名称"
			xSql = xSql & "     , 組数"
			xSql = xSql & "     , 客数"
			xSql = xSql & "     , 売上"
			xSql = xSql & "     , 日数"
			xSql = xSql & "     , 人件費"
			xSql = xSql & "     , 対象日"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & Session.SESSIONID & "'"
			xSql = xSql & "     , '" & apstrSysDate & "'" 
			xSql = xSql & "     ,  " & apstrLoopKigyoCd
			xSql = xSql & "     ,  " & xarrJissekiTbl(2, xRow)
			xSql = xSql & "     ,  " & IIf(IsNull(xarrJissekiTbl(4, xRow)),"0",xarrJissekiTbl(4, xRow))
			xSql = xSql & "     , 0"
			xSql = xSql & "     ,  " & xintJikanSort
			xSql = xSql & "     , '" & xarrJissekiTbl(5, xRow) & "時" & Right("00" & xarrJissekiTbl(6, xRow), 2) & "分台'"
			xSql = xSql & "     ,  " & xarrJissekiTbl(7, xRow)
			xSql = xSql & "     ,  " & xarrJissekiTbl(8, xRow)
			xSql = xSql & "     ,  " & xarrJissekiTbl(9, xRow) 
			xSql = xSql & "     ,  " & xarrJissekiTbl(11, xRow)
			xSql = xSql & "     ,  " & xarrJissekiTbl(10, xRow) 
			If apintReqJyoken = 3 Then
				'年月日指定の場合、対象日FromとToが同じ場合天候を表示する
				xSql = xSql & "     , '" & apstrReqHeader & "'"
				If apstrReqDateFrom = apstrReqDateTo Then
					xSql = xSql & "       + CASE " & IIf(IsNull(xarrJissekiTbl(4, xRow)),"0",xarrJissekiTbl(4, xRow))
					xSql = xSql & "              WHEN 0 THEN '  天候：未入力'"
					xSql = xSql & "              WHEN 1 THEN '  天候：晴'"
					xSql = xSql & "              WHEN 2 THEN '  天候：曇'"
					xSql = xSql & "              WHEN 3 THEN '  天候：雨'"
					xSql = xSql & "              WHEN 4 THEN '  天候：雪'"
					xSql = xSql & "              ELSE '  天候：その他'"
					xSql = xSql & "          END "
				End If
			Else
				'年度、年月度指定の場合、対象日From～Toも表示する
				xSql = xSql & "     , '" & apstrReqHeader & "   '"
				xSql = xSql & "       + '" & Left (apstrLoopDateFrom, 4)    & "年'"
				xSql = xSql & "       + '" & Mid  (apstrLoopDateFrom, 6, 2) & "月'"
				xSql = xSql & "       + '" & Right(apstrLoopDateFrom, 2)    & "日 ～ '"
				xSql = xSql & "       + '" & Left (apstrLoopDateTo, 4)      & "年'"
				xSql = xSql & "       + '" & Mid  (apstrLoopDateTo, 6, 2)   & "月'"
				xSql = xSql & "       + '" & Right(apstrLoopDateTo, 2)      & "日'"
			End If
			xSql = xSql & ")"
			'SQL実行
			If Not(cfExecSql(xSql)) Then
				Call asOutputLogTxt("afInsertWorkDataReport","crw.asp",xSql,"")
				apintErrCd = 99
				Exit Function
			End If
			
			'WKにデータ挿入/更新(時間帯別データ)
			If xintJikantaiSort <> 0 Then
				xSql = ""
				xSql = xSql & "SELECT *"
				xSql = xSql & "  FROM SVA_営業報告時間"
				xSql = xSql & " WHERE SESSIONID  = '" & Session.SESSIONID & "'"
				xSql = xSql & "   AND 作成日時   = '" & apstrSysDate & "'" 
				xSql = xSql & "   AND 企業CD     =  " & apstrLoopKigyoCd
				xSql = xSql & "   AND 店舗CD     =  " & xarrJissekiTbl(2, xRow)
				xSql = xSql & "   AND 時間出力順 =  " & xintJikantaiSort
				xSql = xSql & "   AND 時間帯ﾌﾗｸﾞ = 1"
				'SQL実行
				Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
					Case SQL_NG
						Call asOutputLogTxt("afInsertWorkDataReport","crw.asp",xSql,"")
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE
						'時間帯未登録時、INSERT実行
						xSql = ""
						xSql = xSql & "INSERT INTO SVA_営業報告時間"
						xSql = xSql & "     ( SESSIONID"
						xSql = xSql & "     , 作成日時"
						xSql = xSql & "     , 企業CD"
						xSql = xSql & "     , 店舗CD"
						xSql = xSql & "     , 天候"
						xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
						xSql = xSql & "     , 時間出力順"
						xSql = xSql & "     , 時間名称"
						xSql = xSql & "     , 組数"
						xSql = xSql & "     , 客数"
						xSql = xSql & "     , 売上"
						xSql = xSql & "     , 日数"
						xSql = xSql & "     , 人件費"
						xSql = xSql & "     , 対象日"
						xSql = xSql & ") VALUES ("
						xSql = xSql & "       '" & Session.SESSIONID & "'"
						xSql = xSql & "     , '" & apstrSysDate & "'" 
						xSql = xSql & "     ,  " & apstrLoopKigyoCd
						xSql = xSql & "     ,  " & xarrJissekiTbl(2, xRow)
						xSql = xSql & "     ,  " & IIf(IsNull(xarrJissekiTbl(4, xRow)),"0",xarrJissekiTbl(4, xRow))
						xSql = xSql & "     , 1"
						xSql = xSql & "     ,  " & xintJikantaiSort
						xSql = xSql & "     , '" & xstrJikantaiNm & "'"
						xSql = xSql & "     ,  " & xarrJissekiTbl(7, xRow)
						xSql = xSql & "     ,  " & xarrJissekiTbl(8, xRow)
						xSql = xSql & "     ,  " & xarrJissekiTbl(9, xRow) 
						xSql = xSql & "     ,  " & xarrJissekiTbl(11, xRow)
						xSql = xSql & "     ,  " & xarrJissekiTbl(10, xRow) 
						If apintReqJyoken = 3 Then
							'年月日指定の場合、対象日FromとToが同じ場合天候を表示する
							xSql = xSql & "     , '" & apstrReqHeader & "'"
							If apstrReqDateFrom = apstrReqDateTo Then
								xSql = xSql & "       + CASE " & IIf(IsNull(xarrJissekiTbl(4, xRow)),"0",xarrJissekiTbl(4, xRow))
								xSql = xSql & "              WHEN 0 THEN '  天候：未入力'"
								xSql = xSql & "              WHEN 1 THEN '  天候：晴'"
								xSql = xSql & "              WHEN 2 THEN '  天候：曇'"
								xSql = xSql & "              WHEN 3 THEN '  天候：雨'"
								xSql = xSql & "              WHEN 4 THEN '  天候：雪'"
								xSql = xSql & "              ELSE '  天候：その他'"
								xSql = xSql & "          END "
							End If
						Else
							'年度、年月度指定の場合、対象日From～Toも表示する
							xSql = xSql & "     , '" & apstrReqHeader & "   '"
							xSql = xSql & "       + '" & Left (apstrLoopDateFrom, 4)    & "年'"
							xSql = xSql & "       + '" & Mid  (apstrLoopDateFrom, 6, 2) & "月'"
							xSql = xSql & "       + '" & Right(apstrLoopDateFrom, 2)    & "日 ～ '"
							xSql = xSql & "       + '" & Left (apstrLoopDateTo, 4)    & "年'"
							xSql = xSql & "       + '" & Mid  (apstrLoopDateTo, 6, 2) & "月'"
							xSql = xSql & "       + '" & Right(apstrLoopDateTo, 2)    & "日'"
						End If
						xSql = xSql & ")"
					Case SQL_SUCCESS
						'時間帯登録時、UPDATE実行
						xSql = ""
						xSql = xSql & "UPDATE SVA_営業報告時間"
						xSql = xSql & "   SET 組数 = 組数 + " & xarrJissekiTbl(7, xRow)
						xSql = xSql & "     , 客数 = 客数 + " & xarrJissekiTbl(8, xRow)
						xSql = xSql & "     , 売上 = 売上 + " & xarrJissekiTbl(9, xRow)
						xSql = xSql & "     , 人件費 = 人件費 + " & xarrJissekiTbl(10, xRow)
						xSql = xSql & " WHERE SESSIONID  = '" & Session.SESSIONID & "'"
						xSql = xSql & "   AND 作成日時   = '" & apstrSysDate & "'" 
						xSql = xSql & "   AND 企業CD     =  " & apstrLoopKigyoCd
						xSql = xSql & "   AND 店舗CD     =  " & xarrJissekiTbl(2, xRow)
						xSql = xSql & "   AND 時間出力順 =  " & xintJikantaiSort
						xSql = xSql & "   AND 時間帯ﾌﾗｸﾞ = 1"
				End Select
				'SQL実行
				If Not(cfExecSql(xSql)) Then
					Call asOutputLogTxt("afInsertWorkDataReport","crw.asp",xSql,"")
					apintErrCd = 99
					Exit Function
				End If
				
			End If
			
		End If
	Next
	
	'正常終了
	afInsertWorkDataReport = True
End Function

' Add -S- Rev 13.2.27
'************************************************************************
'*	関数名	  : afInsertWorkDataReport_InOut 
'*	機能概要  : SQL文作成(IN/OUT別時間別売上一覧用)
'*	引数	  : 無し
'*	戻り値	  : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.13.2.17 新規作成 by 福岡
'*	          : Rev 15.6.5 平均客数算出方法変更 by 田中
'************************************************************************
Function afInsertWorkDataReport_InOut()
	Dim xIdx
	Dim xRow
	Dim xSql
	Dim xarrTempTbl()
	Dim xintTempCnt
	Dim xarrJissekiTbl()
	Dim xarrJikantaiTbl()
	Dim xintDataCnt
	Dim	xintJikanSort			'時間出力順
	Dim xintJikantaiSort		'時間帯出力順
	Dim xstrJikantaiNm			'時間帯名称
	Dim xstrJissekiTblNm		'時間別売上ﾃｰﾌﾞﾙ名
	Dim xstrJissekiInOutTblNm	'時間別INOUT売上ﾃｰﾌﾞﾙ名
	Dim xstrDateItemNm			'検索日付ﾌｨｰﾙﾄﾞ

On Error Resume Next
	
	afInsertWorkDataReport_InOut = False
	
	'使用するファイル名・フィールド名・対象日付・累計日付を取得
	Select Case apintReqJyoken
		Case 1	'年指定の場合
			xstrJissekiTblNm		= "A_月別時間売上F"
			xstrJissekiInOutTblNm	= "A_月別INOUT時間売上F"
			xstrDateItemNm			= "売上年度"
		Case 2	'月指定の場合
			xstrJissekiTblNm		= "A_月別時間売上F"
			xstrJissekiInOutTblNm	= "A_月別INOUT時間売上F"
			xstrDateItemNm			= "売上年月"
		Case 3	'日指定の場合
			xstrJissekiTblNm		= "A_日別時間売上F"
			xstrJissekiInOutTblNm	= "A_日別INOUT時間売上F"
			xstrDateItemNm			= "売上日"
	End Select
	
    '実績データ取得
    xSql = ""
	xSql = xSql & "SELECT TBL_時間.企業CD"
	xSql = xSql & "     , '" & apstrLoopKigyoNm & "'" 
	xSql = xSql & "     , TBL_時間.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
    If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & "     , TBL_天候.天候"
 	Else
		xSql = xSql & "     , 0 AS 天候"
	End If
	'日計を抽出
	xSql = xSql & "     , TBL_時間.時間"
	xSql = xSql & "     , TBL_時間.分"
	' IN
	If apintReqJikan = 1 Then
		xSql = xSql & "     , ISNULL(TBL_時間IN.O客数, 0)"
		xSql = xSql & "     , ISNULL(TBL_時間IN.O金額, 0)"
	Else
		xSql = xSql & "     , ISNULL(TBL_時間IN.S客数, 0)"
		xSql = xSql & "     , ISNULL(TBL_時間IN.S金額, 0)"
	End If
	xSql = xSql & "     , ISNULL(TBL_日数IN.日数, 0)"
	' OUT
	If apintReqJikan = 1 Then
		xSql = xSql & "     , ISNULL(TBL_時間OUT.O客数, 0)"
		xSql = xSql & "     , ISNULL(TBL_時間OUT.O金額, 0)"
	Else
		xSql = xSql & "     , ISNULL(TBL_時間OUT.S客数, 0)"
		xSql = xSql & "     , ISNULL(TBL_時間OUT.S金額, 0)"
	End If
	xSql = xSql & "     , ISNULL(TBL_日数OUT.日数, 0)"
	' TOTAL
	If apintReqJikan = 1 Then
		xSql = xSql & "     , ISNULL(TBL_時間.O客数, 0)"
		xSql = xSql & "     , ISNULL(TBL_時間.O金額, 0)"
	Else
		xSql = xSql & "     , ISNULL(TBL_時間.S客数, 0)"
		xSql = xSql & "     , ISNULL(TBL_時間.S金額, 0)"
	End If
	xSql = xSql & "     , ISNULL(TBL_日数.日数, 0)"
	xSql = xSql & "  FROM (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 時間"
	xSql = xSql & "             , 分"
	xSql = xSql & "             , SUM(O客数) AS O客数"
	xSql = xSql & "             , SUM(O金額) AS O金額"
	xSql = xSql & "             , SUM(S客数) AS S客数"
	xSql = xSql & "             , SUM(S金額) AS S金額"
	xSql = xSql & "         FROM (SELECT " & xstrJissekiTblNm & ".企業CD"
	xSql = xSql & "                    , " & xstrJissekiTblNm & ".店舗CD"
	If apintLoopBunseki = 0 Then			
		xSql = xSql & "                    , 時間"
		xSql = xSql & "                    , '00' AS 分"
	Else
		xSql = xSql & "                    , 時間"
		xSql = xSql & "                    , CASE WHEN 分<30 THEN '00' ELSE '30' END 分"
	End If
	xSql = xSql & "                    , O客数"
	xSql = xSql & "                    , O金額"
	xSql = xSql & "                    , S客数"
	xSql = xSql & "                    , S金額"
	xSql = xSql & "                 FROM " & cfGetJissekiDataSubQuery(xstrJissekiTblNm, apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
	xSql = xSql & "                WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "                  AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "                  AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "              ) WKTBL"
	xSql = xSql & "        GROUP BY"
	xSql = xSql & "              企業CD"
	xSql = xSql & "            , 店舗CD"
	xSql = xSql & "            , 時間"
	xSql = xSql & "            , 分"
	xSql = xSql & "       ) TBL_時間"		
    If (apintReqJyoken = 3) And (apstrReqDateFrom = apstrReqDateTo) Then
		'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "      (SELECT A_日別売上F.企業CD"
		xSql = xSql & "            , A_日別売上F.店舗CD"
		xSql = xSql & "            , A_日別売上F.天候"
		xSql = xSql & "         FROM A_日別売上F" 
		xSql = xSql & "        WHERE 企業CD = " & apstrLoopKigyoCd
		xSql = xSql & "          AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
		xSql = xSql & "          AND 売上日 BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
		xSql = xSql & "      ) TBL_天候"
		xSql = xSql & "   ON TBL_時間.企業CD = TBL_天候.企業CD"
		xSql = xSql & "  AND TBL_時間.店舗CD = TBL_天候.店舗CD"
	end if

	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , COUNT(売上日) 日数 "
	xSql = xSql & "          FROM (SELECT A_日別時間売上F.企業CD"
	xSql = xSql & "                     , A_日別時間売上F.店舗CD"
	xSql = xSql & "                     , 売上日"
	xSql = xSql & "                  FROM " & cfGetJissekiDataSubQuery("A_日別時間売上F", apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
	xSql = xSql & "                 WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "                   AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	If apintReqJyoken <> 3 Then
        '日数取得TBLをA_月別時間売上FからA_日別時間売上Fに変更
		xSql = xSql & "                   AND 売上日 BETWEEN '" & apstrLoopDateFrom & "' AND '" & apstrLoopDateTo & "'"
	Else
		xSql = xSql & "                   AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	End If
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       A_日別時間売上F.企業CD"
	xSql = xSql & "                     , A_日別時間売上F.店舗CD"
	xSql = xSql & "                     , 売上日"
	xSql = xSql & "               ) WK_日数"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "       ) TBL_日数"
	xSql = xSql & "    ON TBL_時間.企業CD = TBL_日数.企業CD"	
	xSql = xSql & "   AND TBL_時間.店舗CD = TBL_日数.店舗CD"	
	'IN
    xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 時間"
	xSql = xSql & "             , 分"
	xSql = xSql & "             , SUM(O客数) AS O客数"
	xSql = xSql & "             , SUM(O金額) AS O金額"
	xSql = xSql & "             , SUM(S客数) AS S客数"
	xSql = xSql & "             , SUM(S金額) AS S金額"
	xSql = xSql & "         FROM (SELECT " & xstrJissekiInOutTblNm & ".企業CD"
	xSql = xSql & "                    , " & xstrJissekiInOutTblNm & ".店舗CD"
	If apintLoopBunseki = 0 Then			
		xSql = xSql & "                    , 時間"
		xSql = xSql & "                    , '00' AS 分"
	Else
		xSql = xSql & "                    , 時間"
		xSql = xSql & "                    , CASE WHEN 分<30 THEN '00' ELSE '30' END 分"
	End If
	xSql = xSql & "                    , O客数"
	xSql = xSql & "                    , O金額"
	xSql = xSql & "                    , S客数"
	xSql = xSql & "                    , S金額"
	xSql = xSql & "                 FROM " & cfGetJissekiDataSubQuery(xstrJissekiInOutTblNm, apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
	xSql = xSql & "                WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "                  AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "                  AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "                  AND INOUT区分 = 1"
	xSql = xSql & "              ) WKTBL"
	xSql = xSql & "        GROUP BY"
	xSql = xSql & "              企業CD"
	xSql = xSql & "            , 店舗CD"
	xSql = xSql & "            , 時間"
	xSql = xSql & "            , 分"
	xSql = xSql & "       ) TBL_時間IN"		
	xSql = xSql & "    ON TBL_時間.企業CD = TBL_時間IN.企業CD"
	xSql = xSql & "   AND TBL_時間.店舗CD = TBL_時間IN.店舗CD"
	xSql = xSql & "   AND TBL_時間.時間 = TBL_時間IN.時間"
	xSql = xSql & "   AND TBL_時間.分 = TBL_時間IN.分"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , COUNT(売上日) 日数 "
	xSql = xSql & "          FROM (SELECT A_日別INOUT時間売上F.企業CD"
	xSql = xSql & "                     , A_日別INOUT時間売上F.店舗CD"
	xSql = xSql & "                     , 売上日"
	xSql = xSql & "                  FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F", apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
	xSql = xSql & "                 WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "                   AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	If apintReqJyoken <> 3 Then
        '日数取得TBLをA_月別INOUT時間売上FからA_日別INOUT時間売上Fに変更
		xSql = xSql & "                   AND 売上日 BETWEEN '" & apstrLoopDateFrom & "' AND '" & apstrLoopDateTo & "'"
	Else
		xSql = xSql & "                   AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	End If
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       A_日別INOUT時間売上F.企業CD"
	xSql = xSql & "                     , A_日別INOUT時間売上F.店舗CD"
	xSql = xSql & "                     , 売上日"
	xSql = xSql & "               ) WK_日数"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "       ) TBL_日数IN"
	xSql = xSql & "    ON TBL_時間IN.企業CD = TBL_日数IN.企業CD"
	xSql = xSql & "   AND TBL_時間IN.店舗CD = TBL_日数IN.店舗CD"
	' OUT
    xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 時間"
	xSql = xSql & "             , 分"
	xSql = xSql & "             , SUM(O客数) AS O客数"
	xSql = xSql & "             , SUM(O金額) AS O金額"
	xSql = xSql & "             , SUM(S客数) AS S客数"
	xSql = xSql & "             , SUM(S金額) AS S金額"
	xSql = xSql & "         FROM (SELECT " & xstrJissekiInOutTblNm & ".企業CD"
	xSql = xSql & "                    , " & xstrJissekiInOutTblNm & ".店舗CD"
	If apintLoopBunseki = 0 Then			
		xSql = xSql & "                    , 時間"
		xSql = xSql & "                    , '00' AS 分"
	Else
		xSql = xSql & "                    , 時間"
		xSql = xSql & "                    , CASE WHEN 分<30 THEN '00' ELSE '30' END 分"
	End If
	xSql = xSql & "                    , O客数"
	xSql = xSql & "                    , O金額"
	xSql = xSql & "                    , S客数"
	xSql = xSql & "                    , S金額"
	xSql = xSql & "                 FROM " & cfGetJissekiDataSubQuery(xstrJissekiInOutTblNm, apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
	xSql = xSql & "                WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "                  AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "                  AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	xSql = xSql & "                  AND INOUT区分 = 2"
	xSql = xSql & "              ) WKTBL"
	xSql = xSql & "        GROUP BY"
	xSql = xSql & "              企業CD"
	xSql = xSql & "            , 店舗CD"
	xSql = xSql & "            , 時間"
	xSql = xSql & "            , 分"
	xSql = xSql & "       ) TBL_時間OUT"		
	xSql = xSql & "    ON TBL_時間.企業CD = TBL_時間OUT.企業CD"
	xSql = xSql & "   AND TBL_時間.店舗CD = TBL_時間OUT.店舗CD"
	xSql = xSql & "   AND TBL_時間.時間 = TBL_時間OUT.時間"
	xSql = xSql & "   AND TBL_時間.分 = TBL_時間OUT.分"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , COUNT(売上日) 日数 "
	xSql = xSql & "          FROM (SELECT A_日別INOUT時間売上F.企業CD"
	xSql = xSql & "                     , A_日別INOUT時間売上F.店舗CD"
	xSql = xSql & "                     , 売上日"
	xSql = xSql & "                  FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F", apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
	xSql = xSql & "                 WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "                   AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	If apintReqJyoken <> 3 Then
        '日数取得TBLをA_月別INOUT時間売上FからA_日別INOUT時間売上Fに変更
		xSql = xSql & "                   AND 売上日 BETWEEN '" & apstrLoopDateFrom & "' AND '" & apstrLoopDateTo & "'"
	Else
		xSql = xSql & "                   AND " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	End If
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       A_日別INOUT時間売上F.企業CD"
	xSql = xSql & "                     , A_日別INOUT時間売上F.店舗CD"
	xSql = xSql & "                     , 売上日"
	xSql = xSql & "               ) WK_日数"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "       ) TBL_日数OUT"
	xSql = xSql & "    ON TBL_時間OUT.企業CD = TBL_日数OUT.企業CD"
	xSql = xSql & "   AND TBL_時間OUT.店舗CD = TBL_日数OUT.店舗CD"

    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON TBL_時間.企業CD = M_店舗.企業CD"	
	xSql = xSql & "   AND TBL_時間.店舗CD = M_店舗.店舗CD"	
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       TBL_時間.企業CD"
	xSql = xSql & "     , TBL_時間.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintDataCnt, xarrJissekiTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("afInsertWorkDataReport_InOut","crw.asp",xSql,"")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			afInsertWorkDataReport_InOut = True
			Exit Function
	End Select
	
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
	Select Case cfMkArraySearchData(xSql, xintDataCnt, xarrJikantaiTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("afInsertWorkDataReport_InOut","crw.asp",xSql,"")
			apintErrCd = 99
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
			Select Case cfMkArraySearchData(xSql, xintDataCnt, xarrJikantaiTbl, False)
				Case SQL_NG
					Call asOutputLogTxt("afInsertWorkDataReport_InOut","crw.asp",xSql,"")
					apintErrCd = 99
					Exit Function
			End Select
			
		Case SQL_SUCCESS
			If IsNull(xarrJikantaiTbl(0,0)) Then
				Erase xarrJikantaiTbl
				xintDataCnt = 0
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
	
	
	For xRow = 0 To UBound(xarrJissekiTbl, 2)
		
		'時間出力順、名称を設定
		xintJikanSort  = aparrLoopOutSort(CInt(xarrJissekiTbl(5, xRow)) * 2 + Int(CInt(xarrJissekiTbl(6, xRow))/30))
		xstrJikantaiNm = ""
		If CInt(xintJikanSort) <> 0 Then
			xintJikantaiSort = 0
			For xIdx = 0 To (xintDataCnt - 1)
				If Right("00" & xarrJikantaiTbl(1,xIdx),2) > Right("00" & xarrJikantaiTbl(3,xIdx),2) Then
					'開始時 > 終了時(日またぎ)の場合
					If (Right("00" & xarrJikantaiTbl(1, xIdx), 2) & Right("00" & xarrJikantaiTbl(2,xIdx),2)) <= (Right("00" & xarrJissekiTbl(5, xRow), 2) & Right("00" & xarrJissekiTbl(6, xRow), 2)) _
					Or (Right("00" & xarrJikantaiTbl(3, xIdx), 2) & Right("00" & xarrJikantaiTbl(4,xIdx),2)) >  (Right("00" & xarrJissekiTbl(5, xRow), 2) & Right("00" & xarrJissekiTbl(6, xRow), 2)) Then
						'開始時分 <= 実績時分 または 終了時分 > 実績時分 の場合
						xstrJikantaiNm   = xarrJikantaiTbl(5, xIdx)
						xintJikantaiSort = xarrJikantaiTbl(0, xIdx)
					End If
				Else
					If  (Right("00" & xarrJikantaiTbl(1, xIdx), 2) & Right("00" & xarrJikantaiTbl(2, xIdx), 2)) <= (Right("00" & xarrJissekiTbl(5, xRow), 2) & Right("00" & xarrJissekiTbl(6, xRow), 2)) _
					And (Right("00" & xarrJikantaiTbl(3, xIdx), 2) & Right("00" & xarrJikantaiTbl(4, xIdx), 2)) >  (Right("00" & xarrJissekiTbl(5, xRow), 2) & Right("00" & xarrJissekiTbl(6, xRow), 2)) Then
						'開始時分 <= 実績時分 かつ 終了時分 > 実績時分 の場合
						xstrJikantaiNm   = xarrJikantaiTbl(5, xIdx)
						xintJikantaiSort = xarrJikantaiTbl(0, xIdx)
					End If
				End If
			Next
			
			'WKにデータ挿入(時間別データ)
			xSql = ""
			xSql = xSql & "INSERT INTO SVA_営業報告時間INOUT"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 天候"
			xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
			xSql = xSql & "     , 時間出力順"
			xSql = xSql & "     , 時間名称"
			xSql = xSql & "     , IN客数"
			xSql = xSql & "     , IN売上"
			xSql = xSql & "     , IN日数"
			xSql = xSql & "     , OUT客数"
			xSql = xSql & "     , OUT売上"
			xSql = xSql & "     , OUT日数"
			xSql = xSql & "     , TOTAL客数"
			xSql = xSql & "     , TOTAL売上"
			xSql = xSql & "     , TOTAL日数"
			xSql = xSql & "     , 対象日"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & Session.SESSIONID & "'"
			xSql = xSql & "     , '" & apstrSysDate & "'" 
			xSql = xSql & "     ,  " & apstrLoopKigyoCd
			xSql = xSql & "     ,  " & xarrJissekiTbl(2, xRow)
			xSql = xSql & "     ,  " & IIf(IsNull(xarrJissekiTbl(4, xRow)),"0",xarrJissekiTbl(4, xRow))
			xSql = xSql & "     , 0"
			xSql = xSql & "     ,  " & xintJikanSort
			xSql = xSql & "     , '" & xarrJissekiTbl(5, xRow) & "時" & Right("00" & xarrJissekiTbl(6, xRow), 2) & "分台'"
			xSql = xSql & "     ,  " & xarrJissekiTbl(7, xRow)
			xSql = xSql & "     ,  " & xarrJissekiTbl(8, xRow)
			xSql = xSql & "     ,  " & xarrJissekiTbl(9, xRow) 
			xSql = xSql & "     ,  " & xarrJissekiTbl(10, xRow)
			xSql = xSql & "     ,  " & xarrJissekiTbl(11, xRow)
			xSql = xSql & "     ,  " & xarrJissekiTbl(12, xRow) 
			xSql = xSql & "     ,  " & xarrJissekiTbl(13, xRow)
			xSql = xSql & "     ,  " & xarrJissekiTbl(14, xRow)
			xSql = xSql & "     ,  " & xarrJissekiTbl(15, xRow) 
			If apintReqJyoken = 3 Then
				'年月日指定の場合、対象日FromとToが同じ場合天候を表示する
				xSql = xSql & "     , '" & apstrReqHeader & "'"
				If apstrReqDateFrom = apstrReqDateTo Then
					xSql = xSql & "       + CASE " & IIf(IsNull(xarrJissekiTbl(4, xRow)),"0",xarrJissekiTbl(4, xRow))
					xSql = xSql & "              WHEN 0 THEN '  天候：未入力'"
					xSql = xSql & "              WHEN 1 THEN '  天候：晴'"
					xSql = xSql & "              WHEN 2 THEN '  天候：曇'"
					xSql = xSql & "              WHEN 3 THEN '  天候：雨'"
					xSql = xSql & "              WHEN 4 THEN '  天候：雪'"
					xSql = xSql & "              ELSE '  天候：その他'"
					xSql = xSql & "          END "
				End If
			Else
				'年度、年月度指定の場合、対象日From～Toも表示する
				xSql = xSql & "     , '" & apstrReqHeader & "   '"
				xSql = xSql & "       + '" & Left (apstrLoopDateFrom, 4)    & "年'"
				xSql = xSql & "       + '" & Mid  (apstrLoopDateFrom, 6, 2) & "月'"
				xSql = xSql & "       + '" & Right(apstrLoopDateFrom, 2)    & "日 ～ '"
				xSql = xSql & "       + '" & Left (apstrLoopDateTo, 4)      & "年'"
				xSql = xSql & "       + '" & Mid  (apstrLoopDateTo, 6, 2)   & "月'"
				xSql = xSql & "       + '" & Right(apstrLoopDateTo, 2)      & "日'"
			End If
			xSql = xSql & ")"
			'SQL実行
			If Not(cfExecSql(xSql)) Then
				Call asOutputLogTxt("afInsertWorkDataReport_InOut","crw.asp",xSql,"")
				apintErrCd = 99
				Exit Function
			End If
			
			'WKにデータ挿入/更新(時間帯別データ)
			If xintJikantaiSort <> 0 Then
				xSql = ""
				xSql = xSql & "SELECT *"
				xSql = xSql & "  FROM SVA_営業報告時間INOUT"
				xSql = xSql & " WHERE SESSIONID  = '" & Session.SESSIONID & "'"
				xSql = xSql & "   AND 作成日時   = '" & apstrSysDate & "'" 
				xSql = xSql & "   AND 企業CD     =  " & apstrLoopKigyoCd
				xSql = xSql & "   AND 店舗CD     =  " & xarrJissekiTbl(2, xRow)
				xSql = xSql & "   AND 時間出力順 =  " & xintJikantaiSort
				xSql = xSql & "   AND 時間帯ﾌﾗｸﾞ = 1"
				'SQL実行
				Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
					Case SQL_NG
						Call asOutputLogTxt("afInsertWorkDataReport_InOut","crw.asp",xSql,"")
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE
						'時間帯未登録時、INSERT実行
						xSql = ""
						xSql = xSql & "INSERT INTO SVA_営業報告時間INOUT"
						xSql = xSql & "     ( SESSIONID"
						xSql = xSql & "     , 作成日時"
						xSql = xSql & "     , 企業CD"
						xSql = xSql & "     , 店舗CD"
						xSql = xSql & "     , 天候"
						xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
						xSql = xSql & "     , 時間出力順"
						xSql = xSql & "     , 時間名称"
						xSql = xSql & "     , IN客数"
						xSql = xSql & "     , IN売上"
						xSql = xSql & "     , IN日数"
						xSql = xSql & "     , OUT客数"
						xSql = xSql & "     , OUT売上"
						xSql = xSql & "     , OUT日数"
						xSql = xSql & "     , TOTAL客数"
						xSql = xSql & "     , TOTAL売上"
						xSql = xSql & "     , TOTAL日数"
						xSql = xSql & "     , 対象日"
						xSql = xSql & ") VALUES ("
						xSql = xSql & "       '" & Session.SESSIONID & "'"
						xSql = xSql & "     , '" & apstrSysDate & "'" 
						xSql = xSql & "     ,  " & apstrLoopKigyoCd
						xSql = xSql & "     ,  " & xarrJissekiTbl(2, xRow)
						xSql = xSql & "     ,  " & IIf(IsNull(xarrJissekiTbl(4, xRow)),"0",xarrJissekiTbl(4, xRow))
						xSql = xSql & "     , 1"
						xSql = xSql & "     ,  " & xintJikantaiSort
						xSql = xSql & "     , '" & xstrJikantaiNm & "'"
						xSql = xSql & "     ,  " & xarrJissekiTbl(7, xRow)
						xSql = xSql & "     ,  " & xarrJissekiTbl(8, xRow)
						xSql = xSql & "     ,  " & xarrJissekiTbl(9, xRow) 
						xSql = xSql & "     ,  " & xarrJissekiTbl(10, xRow)
						xSql = xSql & "     ,  " & xarrJissekiTbl(11, xRow)
						xSql = xSql & "     ,  " & xarrJissekiTbl(12, xRow) 
						xSql = xSql & "     ,  " & xarrJissekiTbl(13, xRow)
						xSql = xSql & "     ,  " & xarrJissekiTbl(14, xRow)
						xSql = xSql & "     ,  " & xarrJissekiTbl(15, xRow) 
						If apintReqJyoken = 3 Then
							'年月日指定の場合、対象日FromとToが同じ場合天候を表示する
							xSql = xSql & "     , '" & apstrReqHeader & "'"
							If apstrReqDateFrom = apstrReqDateTo Then
								xSql = xSql & "       + CASE " & IIf(IsNull(xarrJissekiTbl(4, xRow)),"0",xarrJissekiTbl(4, xRow))
								xSql = xSql & "              WHEN 0 THEN '  天候：未入力'"
								xSql = xSql & "              WHEN 1 THEN '  天候：晴'"
								xSql = xSql & "              WHEN 2 THEN '  天候：曇'"
								xSql = xSql & "              WHEN 3 THEN '  天候：雨'"
								xSql = xSql & "              WHEN 4 THEN '  天候：雪'"
								xSql = xSql & "              ELSE '  天候：その他'"
								xSql = xSql & "          END "
							End If
						Else
							'年度、年月度指定の場合、対象日From～Toも表示する
							xSql = xSql & "     , '" & apstrReqHeader & "   '"
							xSql = xSql & "       + '" & Left (apstrLoopDateFrom, 4)    & "年'"
							xSql = xSql & "       + '" & Mid  (apstrLoopDateFrom, 6, 2) & "月'"
							xSql = xSql & "       + '" & Right(apstrLoopDateFrom, 2)    & "日 ～ '"
							xSql = xSql & "       + '" & Left (apstrLoopDateTo, 4)    & "年'"
							xSql = xSql & "       + '" & Mid  (apstrLoopDateTo, 6, 2) & "月'"
							xSql = xSql & "       + '" & Right(apstrLoopDateTo, 2)    & "日'"
						End If
						xSql = xSql & ")"
					Case SQL_SUCCESS
						'時間帯登録時、UPDATE実行
						xSql = ""
						xSql = xSql & "UPDATE SVA_営業報告時間INOUT"
						xSql = xSql & "   SET IN客数     = IN客数    + " & xarrJissekiTbl(7, xRow)
						xSql = xSql & "     , IN売上     = IN売上    + " & xarrJissekiTbl(8, xRow)
						'0以上の場合のみ更新
						If CInt(xarrJissekiTbl(9, xRow)) > 0 Then
							xSql = xSql & " , IN日数     = "  & xarrJissekiTbl(9, xRow)
						End If
						xSql = xSql & "     , OUT客数    = OUT客数   + " & xarrJissekiTbl(10, xRow)
						xSql = xSql & "     , OUT売上    = OUT売上   + " & xarrJissekiTbl(11, xRow)
						'0以上の場合のみ更新
						If CInt(xarrJissekiTbl(12, xRow)) > 0 Then
							xSql = xSql & " , OUT日数    = "  & xarrJissekiTbl(12, xRow)
						End If
						xSql = xSql & "     , TOTAL客数  = TOTAL客数 + " & xarrJissekiTbl(13, xRow)
						xSql = xSql & "     , TOTAL売上  = TOTAL売上 + " & xarrJissekiTbl(14, xRow)
						xSql = xSql & " WHERE SESSIONID  = '" & Session.SESSIONID & "'"
						xSql = xSql & "   AND 作成日時   = '" & apstrSysDate & "'" 
						xSql = xSql & "   AND 企業CD     =  " & apstrLoopKigyoCd
						xSql = xSql & "   AND 店舗CD     =  " & xarrJissekiTbl(2, xRow)
						xSql = xSql & "   AND 時間出力順 =  " & xintJikantaiSort
						xSql = xSql & "   AND 時間帯ﾌﾗｸﾞ = 1"
				End Select
				'SQL実行
				If Not(cfExecSql(xSql)) Then
					Call asOutputLogTxt("afInsertWorkDataReport_InOut","crw.asp",xSql,"")
					apintErrCd = 99
					Exit Function
				End If
				
			End If
			
		End If
	Next
	
	'正常終了
	afInsertWorkDataReport_InOut = True
End Function
' Add -E- Rev 13.2.27

'************************************************************************
'*	関数名	  : afInsertWorkDataGrafh 
'*	機能概要  : 時間別売上よりデータ取得
'*	引数	  : 無し
'*	戻り値	  : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
'************************************************************************
Function afInsertWorkDataGrafh()
	Dim xSql
	Dim xIdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xIdx_Start			'営業開始時間インデックス
	Dim xstrJissekiTblNm	'時間別売上ﾃｰﾌﾞﾙ名
	Dim xstrDateItemNm		'日付項目名
	Dim xstrPrefix
	Dim xstrZenFrom			'前年実績FROM
	Dim xstrZenTo			'前年実績TO
	Dim xstrTenpoSql
	
On Error Resume Next
	
	afInsertWorkDataGrafh = False
	
	'営業開始時間インデックスの取得
	For xIdx = 0 To 47
		If CInt(aparrLoopOutSort(xIdx)) = 1 Then
			xIdx_Start = xIdx
			Exit For
		End If
	Next

	'使用するファイル名・フィールド名・対象日付・累計日付を取得
	Select Case apintReqJyoken
		Case 1	'年指定の場合
			xstrJissekiTblNm = "A_月別時間売上F"
			xstrDateItemNm	 = "売上年度"
			xstrZenFrom      = CLng(apstrReqDateFrom)-1
			xstrZenTo        = CLng(apstrReqDateTo)-1
		Case 2	'月指定の場合
			xstrJissekiTblNm = "A_月別時間売上F"
			xstrDateItemNm	 = "売上年月"
			xstrZenFrom      = CLng(Left(apstrReqDateFrom, 4)) - 1 & Right(apstrReqDateFrom, 3)
			xstrZenTo        = CLng(Left(apstrReqDateTo, 4)) - 1 & Right(apstrReqDateTo, 3)
		Case 3	'日指定の場合
			Dim xintSpan
			xstrJissekiTblNm = "A_日別時間売上F"
			xstrDateItemNm   = "売上日"
			xstrZenFrom      = DateAdd("yyyy", -1, apstrReqDateFrom)
			xintSpan         = WeekDay(xstrZenFrom) - WeekDay(apstrReqDateFrom)
			If Abs(xintSpan) < 4 Then
				xstrZenFrom = DateAdd("d", -xintSpan, xstrZenFrom)
			Else
				xstrZenFrom = DateAdd("d", 7-xintSpan, xstrZenFrom)
			End If
			xintSpan       = DateDiff("d", apstrReqDateFrom, apstrReqDateTo)
			xstrZenTo       = DateAdd("d", xintSpan, xstrZenFrom)
	End Select
	If apintReqJikan = 1 Then
		xstrPrefix = "O"
	Else
		xstrPrefix = "S"
	End If
	
	'店舗サブクエリの生成
	xstrTenpoSql = ""
	xstrTenpoSql = xstrTenpoSql & "(SELECT *"
	xstrTenpoSql = xstrTenpoSql & "   FROM M_店舗"
	
	xstrTenpoSql = xstrTenpoSql & ") WK_店舗"

	'店舗絞込み
	xstrTenpoSql = xstrTenpoSql & " INNER JOIN ("
	xstrTenpoSql = xstrTenpoSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, "", apstrSelKigyoCd, apstrTenpoData)
	xstrTenpoSql = xstrTenpoSql & " ) WK_選択店舗 "
	xstrTenpoSql = xstrTenpoSql & " ON "
	xstrTenpoSql = xstrTenpoSql & "     WK_店舗.企業CD = WK_選択店舗.企業CD "
	xstrTenpoSql = xstrTenpoSql & " AND WK_店舗.店舗CD = WK_選択店舗.店舗CD "
	

	Do
		If CInt(aparrLoopOutSort(xIdx)) <> 0 Then
			
			'登録処理実行
			xSql = ""
			xSql = xSql & "INSERT INTO SVA_G営業報告時間"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , 時間出力順"
			xSql = xSql & "     , 時間名称"
			xSql = xSql & "     , 客数"
			xSql = xSql & "     , 売上金額"
			xSql = xSql & "     , 前年客数"
			xSql = xSql & "     , 前年売上金額"
			xSql = xSql & "     ) "
			xSql = xSql & "SELECT '" & SESSION.SessionID & "'"
			xSql = xSql & "     , '" & apstrSysDate & "'"
			xSql = xSql & "     ,  " & aparrLoopOutSort(xIdx)
			xSql = xSql & "     , '" & Right("00" & Int(xidx/2), 2) & ":" & Right("00" & (xidx/2-Int(xidx/2))*60, 2) & "'" 
			xSql = xSql & "     , IsNull(SUM(当年客数),0)"
			xSql = xSql & "     , IsNull(SUM(当年売上),0)"
			xSql = xSql & "     , IsNull(SUM(前年客数),0)"
			xSql = xSql & "     , IsNull(SUM(前年売上),0)"
			xSql = xSql & "  FROM " & xstrTenpoSql
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT " & xstrJissekiTblNm & ".企業CD"
			xSql = xSql & "             , " & xstrJissekiTblNm & ".店舗CD"
			xSql = xSql & "             , IsNull(SUM(" & xstrPrefix & "客数),0) AS 当年客数"
			xSql = xSql & "             , IsNull(SUM(" & xstrPrefix & "金額),0) AS 当年売上"
			xSql = xSql & "          FROM " & xstrTenpoSql
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               " & cfGetJissekiDataSubQuery(xstrJissekiTblNm, apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
			xSql = xSql & "            ON WK_店舗.企業CD = " & xstrJissekiTblNm & ".企業CD"
			xSql = xSql & "           AND WK_店舗.店舗CD = " & xstrJissekiTblNm & ".店舗CD"
			xSql = xSql & "         WHERE " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
			If apintLoopBunseki = 1 Then
				xSql = xSql & "   AND 時間=" & Int(xidx/2)
				If (xidx/2 - Int(xidx/2))*60 = 30 Then
					xSql = xSql & "   AND 分 >= 30" 
				Else
					xSql = xSql & "   AND 分 < 30" 
				End If	
			Else
				xSql = xSql & " AND 時間=" & Int(xidx/2)
			End If
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               " & xstrJissekiTblNm & ".企業CD"
			xSql = xSql & "             , " & xstrJissekiTblNm & ".店舗CD"
			xSql = xSql & "       ) WK_当年"
			xSql = xSql & "    ON WK_店舗.企業CD = WK_当年.企業CD"
			xSql = xSql & "   AND WK_店舗.店舗CD = WK_当年.店舗CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT " & xstrJissekiTblNm & ".企業CD"
			xSql = xSql & "             , " & xstrJissekiTblNm & ".店舗CD"
			xSql = xSql & "             , IsNull(SUM(" & xstrPrefix & "客数),0) AS 前年客数"
			xSql = xSql & "             , IsNull(SUM(" & xstrPrefix & "金額),0) AS 前年売上"
			xSql = xSql & "          FROM " & xstrTenpoSql
			xSql = xSql & "         INNER JOIN"
			xSql = xSql & "               " & cfGetJissekiDataSubQuery(xstrJissekiTblNm, xstrZenFrom, xstrZenTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
			xSql = xSql & "            ON WK_店舗.企業CD = " & xstrJissekiTblNm & ".企業CD"
			xSql = xSql & "           AND WK_店舗.店舗CD = " & xstrJissekiTblNm & ".店舗CD"
			xSql = xSql & "         WHERE " & xstrDateItemNm & " BETWEEN '" & xstrZenFrom & "' AND '" & xstrZenTo & "'"
			If apintLoopBunseki = 1 Then
				xSql = xSql & "   AND 時間 = " & Int(xidx/2)
				If (xidx/2 - Int(xidx/2))*60 = 30 Then
					xSql = xSql & "   AND 分 >= 30" 
				Else
					xSql = xSql & "   AND 分 < 30" 
				End If	
			Else
				xSql = xSql & "   AND 時間 = " & Int(xidx/2)
			End If
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               " & xstrJissekiTblNm & ".企業CD"
			xSql = xSql & "             , " & xstrJissekiTblNm & ".店舗CD"
			xSql = xSql & "       ) WK_前年"
			xSql = xSql & "    ON WK_店舗.企業CD = WK_前年.企業CD"
			xSql = xSql & "   AND WK_店舗.店舗CD = WK_前年.店舗CD"
			'SQL実行
			objConn.execute xSql
			If err <> 0 Then
				Call asOutputLogTxt("afInsertWorkDataGrafh","crw.asp",xSql,"")
				apintErrCd = 99
				Exit Function
			End If
			
		End If
		
		'時分単位は1Step,時間単位は2Step
		xIdx = xIdx + (2 - apintLoopBunseki)
		If xIdx > 47 Then
			xIdx = 0
		End If
		
	Loop Until xIdx = xIdx_Start
	
	'データ存在チェック
	xSql = ""
	xSql = xSql & "SELECT SUM(客数) + SUM(売上金額) + SUM(前年客数) + SUM(前年売上金額)"
	xSql = xSql & "  FROM SVA_G営業報告時間"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("afInsertWorkDataGrafh","crw.asp",xSql,"")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 0
			Exit Function
		Case SQL_SUCCESS
			If xarrTempTbl(0,0) = "0" Then
				apintErrCd = 0
				Exit Function
			End If
	End Select
	
	
	'構成比の算出
	xSql = ""
	xSql = xSql & "UPDATE SVA_G営業報告時間"
	xSql = xSql & "   SET 客数構成比         = CASE WHEN 客数合計 = 0         THEN 0 ELSE Round((客数 / 客数合計), 4) * 100 END"
	xSql = xSql & "     , 売上金額構成比     = CASE WHEN 売上金額合計 = 0     THEN 0 ELSE Round((売上金額 / 売上金額合計), 4) * 100 END"
	xSql = xSql & "     , 前年客数構成比     = CASE WHEN 前年客数合計 = 0     THEN 0 ELSE Round((前年客数 / 前年客数合計), 4) * 100 END"
	xSql = xSql & "     , 前年売上金額構成比 = CASE WHEN 前年売上金額合計 = 0 THEN 0 ELSE Round((前年売上金額 / 前年売上金額合計), 4) * 100 END"
	xSql = xSql & "  FROM SVA_G営業報告時間"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT SESSIONID"
	xSql = xSql & "             , 作成日時"
	xSql = xSql & "             , SUM(客数) AS 客数合計"
	xSql = xSql & "             , SUM(売上金額) AS 売上金額合計"
	xSql = xSql & "             , SUM(前年客数) AS 前年客数合計"
	xSql = xSql & "             , SUM(前年売上金額) AS 前年売上金額合計"
	xSql = xSql & "          FROM SVA_G営業報告時間"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               SESSIONID"
	xSql = xSql & "             , 作成日時"
	xSql = xSql & "       ) AS WK_TBL"
	xSql = xSql & "    ON SVA_G営業報告時間.SESSIONID = WK_TBL.SESSIONID"
	xSql = xSql & "   AND SVA_G営業報告時間.作成日時  = WK_TBL.作成日時"
	xSql = xSql & " WHERE SVA_G営業報告時間.SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND SVA_G営業報告時間.作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call asOutputLogTxt("afInsertWorkDataGrafh","crw.asp",xSql,"")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afInsertWorkDataGrafh = True	
End Function

' Add -S- Rev 13.2.27
'************************************************************************
'*	関数名	  : afInsertWorkDataGrafh_InOut 
'*	機能概要  : 時間別売上よりデータ取得(IN/OUT別時間別売上一覧用)
'*	引数	  : 無し
'*	戻り値	  : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.13.2.27 新規作成 by 福岡
'************************************************************************
Function afInsertWorkDataGrafh_InOut()
	Dim xSql
	Dim xIdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xIdx_Start			'営業開始時間インデックス
	Dim xstrJissekiTblNm	'時間別売上ﾃｰﾌﾞﾙ名
	Dim xstrDateItemNm		'日付項目名
	Dim xstrPrefix
	Dim xstrZenFrom			'前年実績FROM
	Dim xstrZenTo			'前年実績TO
	Dim xstrTenpoSql
	Dim xIOT				'INOUT区分(1:IN / 2:OUT / 0:TOTAL)
	Dim xIdxWk				'xIdx保存用ワーク
On Error Resume Next
	
	afInsertWorkDataGrafh_InOut = False
	
	'営業開始時間インデックスの取得
	For xIdx = 0 To 47
		If CInt(aparrLoopOutSort(xIdx)) = 1 Then
			xIdx_Start = xIdx
			Exit For
		End If
	Next

	xIdxWk = xIdx			'xIdxをワークに保存

	'使用するファイル名・フィールド名・対象日付・累計日付を取得
	Select Case apintReqJyoken
		Case 1	'年指定の場合
			xstrJissekiTblNm = "A_月別INOUT時間売上F"
			xstrDateItemNm	 = "売上年度"
			xstrZenFrom      = CLng(apstrReqDateFrom)-1
			xstrZenTo        = CLng(apstrReqDateTo)-1
		Case 2	'月指定の場合
			xstrJissekiTblNm = "A_月別INOUT時間売上F"
			xstrDateItemNm	 = "売上年月"
			xstrZenFrom      = CLng(Left(apstrReqDateFrom, 4)) - 1 & Right(apstrReqDateFrom, 3)
			xstrZenTo        = CLng(Left(apstrReqDateTo, 4)) - 1 & Right(apstrReqDateTo, 3)
		Case 3	'日指定の場合
			Dim xintSpan
			xstrJissekiTblNm = "A_日別INOUT時間売上F"
			xstrDateItemNm   = "売上日"
			xstrZenFrom      = DateAdd("yyyy", -1, apstrReqDateFrom)
			xintSpan         = WeekDay(xstrZenFrom) - WeekDay(apstrReqDateFrom)
			If Abs(xintSpan) < 4 Then
				xstrZenFrom = DateAdd("d", -xintSpan, xstrZenFrom)
			Else
				xstrZenFrom = DateAdd("d", 7-xintSpan, xstrZenFrom)
			End If
			xintSpan       = DateDiff("d", apstrReqDateFrom, apstrReqDateTo)
			xstrZenTo       = DateAdd("d", xintSpan, xstrZenFrom)
	End Select
	If apintReqJikan = 1 Then
		xstrPrefix = "O"
	Else
		xstrPrefix = "S"
	End If
	
	'店舗サブクエリの生成
	xstrTenpoSql = ""
	xstrTenpoSql = xstrTenpoSql & "(SELECT *"
	xstrTenpoSql = xstrTenpoSql & "   FROM M_店舗"
	
	xstrTenpoSql = xstrTenpoSql & ") WK_店舗"

	'店舗絞込み
	xstrTenpoSql = xstrTenpoSql & " INNER JOIN ("
	xstrTenpoSql = xstrTenpoSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, "", apstrSelKigyoCd, apstrTenpoData)
	xstrTenpoSql = xstrTenpoSql & " ) WK_選択店舗 "
	xstrTenpoSql = xstrTenpoSql & " ON "
	xstrTenpoSql = xstrTenpoSql & "     WK_店舗.企業CD = WK_選択店舗.企業CD "
	xstrTenpoSql = xstrTenpoSql & " AND WK_店舗.店舗CD = WK_選択店舗.店舗CD "
	

	For xIOT = 0 To 2
		xIdx = xIdxWk
		Do
			If CInt(aparrLoopOutSort(xIdx)) <> 0 Then

				'使用するファイル名を取得
				If xIOT <> 0 Then	'IN/OUTの場合
					Select Case apintReqJyoken
					Case 1	'年指定の場合
						xstrJissekiTblNm = "A_月別INOUT時間売上F"
					Case 2	'月指定の場合
						xstrJissekiTblNm = "A_月別INOUT時間売上F"
					Case 3	'日指定の場合
						xstrJissekiTblNm = "A_日別INOUT時間売上F"
					End Select
				Else				'TOTALの場合
					Select Case apintReqJyoken
					Case 1	'年指定の場合
						xstrJissekiTblNm = "A_月別時間売上F"
					Case 2	'月指定の場合
						xstrJissekiTblNm = "A_月別時間売上F"
					Case 3	'日指定の場合
						xstrJissekiTblNm = "A_日別時間売上F"
					End Select
				End If
			
				'登録処理実行
				xSql = ""
				xSql = xSql & "INSERT INTO SVA_G営業報告時間INOUT"
				xSql = xSql & "     ( SESSIONID"
				xSql = xSql & "     , 作成日時"
				xSql = xSql & "     , INOUT区分"
				xSql = xSql & "     , 時間出力順"
				xSql = xSql & "     , 時間名称"
				xSql = xSql & "     , 客数"
				xSql = xSql & "     , 売上金額"
				xSql = xSql & "     , 前年客数"
				xSql = xSql & "     , 前年売上金額"
				xSql = xSql & "     ) "
				xSql = xSql & "SELECT '" & SESSION.SessionID & "'"
				xSql = xSql & "     , '" & apstrSysDate & "'"
				xSql = xSql & "     , " & xIOT
				xSql = xSql & "     ,  " & aparrLoopOutSort(xIdx)
				xSql = xSql & "     , '" & Right("00" & Int(xidx/2), 2) & ":" & Right("00" & (xidx/2-Int(xidx/2))*60, 2) & "'" 
				xSql = xSql & "     , IsNull(SUM(当年客数),0)"
				xSql = xSql & "     , IsNull(SUM(当年売上),0)"
				xSql = xSql & "     , IsNull(SUM(前年客数),0)"
				xSql = xSql & "     , IsNull(SUM(前年売上),0)"
				xSql = xSql & "  FROM " & xstrTenpoSql
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       (SELECT " & xstrJissekiTblNm & ".企業CD"
				xSql = xSql & "             , " & xstrJissekiTblNm & ".店舗CD"
				xSql = xSql & "             , IsNull(SUM(" & xstrPrefix & "客数),0) AS 当年客数"
				xSql = xSql & "             , IsNull(SUM(" & xstrPrefix & "金額),0) AS 当年売上"
				xSql = xSql & "          FROM " & xstrTenpoSql
				xSql = xSql & "         INNER JOIN"
				xSql = xSql & "               " & cfGetJissekiDataSubQuery(xstrJissekiTblNm, apstrReqDateFrom, apstrReqDateTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
				xSql = xSql & "            ON WK_店舗.企業CD = " & xstrJissekiTblNm & ".企業CD"
				xSql = xSql & "           AND WK_店舗.店舗CD = " & xstrJissekiTblNm & ".店舗CD"
				xSql = xSql & "         WHERE " & xstrDateItemNm & " BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
				If apintLoopBunseki = 1 Then
					xSql = xSql & "   AND 時間=" & Int(xidx/2)
					If (xidx/2 - Int(xidx/2))*60 = 30 Then
						xSql = xSql & "   AND 分 >= 30" 
					Else
						xSql = xSql & "   AND 分 < 30" 
					End If	
				Else
					xSql = xSql & " AND 時間=" & Int(xidx/2)
				End If
				If xIOT <> 0 Then	'IN/OUTの場合
						xSql = xSql & "   AND INOUT区分 = " & xIOT
				End If
				xSql = xSql & "         GROUP BY"
				xSql = xSql & "               " & xstrJissekiTblNm & ".企業CD"
				xSql = xSql & "             , " & xstrJissekiTblNm & ".店舗CD"
				xSql = xSql & "       ) WK_当年"
				xSql = xSql & "    ON WK_店舗.企業CD = WK_当年.企業CD"
				xSql = xSql & "   AND WK_店舗.店舗CD = WK_当年.店舗CD"
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       (SELECT " & xstrJissekiTblNm & ".企業CD"
				xSql = xSql & "             , " & xstrJissekiTblNm & ".店舗CD"
				xSql = xSql & "             , IsNull(SUM(" & xstrPrefix & "客数),0) AS 前年客数"
				xSql = xSql & "             , IsNull(SUM(" & xstrPrefix & "金額),0) AS 前年売上"
				xSql = xSql & "          FROM " & xstrTenpoSql
				xSql = xSql & "         INNER JOIN"
				xSql = xSql & "               " & cfGetJissekiDataSubQuery(xstrJissekiTblNm, xstrZenFrom, xstrZenTo, apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, apstrReqSelKigyo, apstrReqSelTenpoCSV, "", False)
				xSql = xSql & "            ON WK_店舗.企業CD = " & xstrJissekiTblNm & ".企業CD"
				xSql = xSql & "           AND WK_店舗.店舗CD = " & xstrJissekiTblNm & ".店舗CD"
				xSql = xSql & "         WHERE " & xstrDateItemNm & " BETWEEN '" & xstrZenFrom & "' AND '" & xstrZenTo & "'"
				If apintLoopBunseki = 1 Then
					xSql = xSql & "   AND 時間 = " & Int(xidx/2)
					If (xidx/2 - Int(xidx/2))*60 = 30 Then
						xSql = xSql & "   AND 分 >= 30" 
					Else
						xSql = xSql & "   AND 分 < 30" 
					End If	
				Else
					xSql = xSql & "   AND 時間 = " & Int(xidx/2)
				End If
				If xIOT <> 0 Then	'IN/OUTの場合
						xSql = xSql & "   AND INOUT区分 = " & xIOT
				End If
				xSql = xSql & "         GROUP BY"
				xSql = xSql & "               " & xstrJissekiTblNm & ".企業CD"
				xSql = xSql & "             , " & xstrJissekiTblNm & ".店舗CD"
				xSql = xSql & "       ) WK_前年"
				xSql = xSql & "    ON WK_店舗.企業CD = WK_前年.企業CD"
				xSql = xSql & "   AND WK_店舗.店舗CD = WK_前年.店舗CD"
				'SQL実行
				objConn.execute xSql
				If err <> 0 Then
					Call asOutputLogTxt("afInsertWorkDataGrafh_InOut","crw.asp",xSql,"")
					apintErrCd = 99
					Exit Function
				End If
			
			End If
		
			'時分単位は1Step,時間単位は2Step
			xIdx = xIdx + (2 - apintLoopBunseki)
			If xIdx > 47 Then
				xIdx = 0
			End If
		
		Loop Until xIdx = xIdx_Start
	Next
	
	'データ存在チェック
	xSql = ""
	xSql = xSql & "SELECT SUM(客数) + SUM(売上金額) + SUM(前年客数) + SUM(前年売上金額)"
	xSql = xSql & "  FROM SVA_G営業報告時間INOUT"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call asOutputLogTxt("afInsertWorkDataGrafh_InOut","crw.asp",xSql,"")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 0
			Exit Function
		Case SQL_SUCCESS
			If xarrTempTbl(0,0) = "0" Then
				apintErrCd = 0
				Exit Function
			End If
	End Select
	
	
	For xIOT = 0 To 2
		'構成比の算出
		xSql = ""
		xSql = xSql & "UPDATE SVA_G営業報告時間INOUT"
		xSql = xSql & "   SET 客数構成比         = CASE WHEN 客数合計 = 0         THEN 0 ELSE Round((客数 / 客数合計), 4) * 100 END"
		xSql = xSql & "     , 売上金額構成比     = CASE WHEN 売上金額合計 = 0     THEN 0 ELSE Round((売上金額 / 売上金額合計), 4) * 100 END"
		xSql = xSql & "     , 前年客数構成比     = CASE WHEN 前年客数合計 = 0     THEN 0 ELSE Round((前年客数 / 前年客数合計), 4) * 100 END"
		xSql = xSql & "     , 前年売上金額構成比 = CASE WHEN 前年売上金額合計 = 0 THEN 0 ELSE Round((前年売上金額 / 前年売上金額合計), 4) * 100 END"
		xSql = xSql & "  FROM SVA_G営業報告時間INOUT"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT SESSIONID"
		xSql = xSql & "             , 作成日時"
		xSql = xSql & "             , SUM(客数) AS 客数合計"
		xSql = xSql & "             , SUM(売上金額) AS 売上金額合計"
		xSql = xSql & "             , SUM(前年客数) AS 前年客数合計"
		xSql = xSql & "             , SUM(前年売上金額) AS 前年売上金額合計"
		xSql = xSql & "          FROM SVA_G営業報告時間INOUT"
		xSql = xSql & "          WHERE INOUT区分 = " & xIOT
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               SESSIONID"
		xSql = xSql & "             , 作成日時"
		xSql = xSql & "       ) AS WK_TBL"
		xSql = xSql & "    ON SVA_G営業報告時間INOUT.SESSIONID = WK_TBL.SESSIONID"
		xSql = xSql & "   AND SVA_G営業報告時間INOUT.作成日時  = WK_TBL.作成日時"
		xSql = xSql & " WHERE SVA_G営業報告時間INOUT.SESSIONID = '" & SESSION.SessionID & "'"
		xSql = xSql & "   AND SVA_G営業報告時間INOUT.作成日時  = '" & apstrSysDate & "'"
		xSql = xSql & "   AND SVA_G営業報告時間INOUT.INOUT区分 = " & xIOT
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
			Call asOutputLogTxt("afInsertWorkDataGrafh_InOut","crw.asp",xSql,"")
			apintErrCd = 99
			Exit Function
		End If
	Next

	'正常終了
	afInsertWorkDataGrafh_InOut = True	
End Function
' Add -E- Rev 13.2.27

'************************************************************************
'*	関数名	  : afInsertWorkDataTotal
'*	機能概要  : 総合計計算
'*	引数	  : 無し
'*	戻り値	  : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
'************************************************************************
Function afInsertWorkDataTotal()
	Dim xSql

On Error Resume Next
	
	afInsertWorkDataTotal = False
	
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_営業報告時間"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , 組数"
	xSql = xSql & "     , 客数"
	xSql = xSql & "     , 売上"
	xSql = xSql & "     , 日数"
	xSql = xSql & "     , 人件費"
	xSql = xSql & "     , 対象日 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 99999999"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 99999"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , SUM(組数)"
	xSql = xSql & "     , SUM(客数)"
	xSql = xSql & "     , SUM(売上)"
	xSql = xSql & "     , SUM(日数)"
	xSql = xSql & "     , SUM(人件費)"
	xSql = xSql & "     , CASE CHARINDEX('天候', 対象日) WHEN 0 THEN 対象日 ELSE LEFT (対象日, CHARINDEX('天候', 対象日) - 3) END 対象日"
	xSql = xSql & "  FROM SVA_営業報告時間"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , CASE CHARINDEX('天候', 対象日) WHEN 0 THEN 対象日 ELSE LEFT (対象日, CHARINDEX('天候', 対象日) - 3) END"

	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call asOutputLogTxt("afInsertWorkDataTotal","crw.asp",xSql,"")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afInsertWorkDataTotal = True
End Function

' Add -S- Rev 13.2.27
'************************************************************************
'*	関数名	  : afInsertWorkDataTotal_InOut
'*	機能概要  : 総合計計算(IN/OUT別時間別売上一覧用)
'*	引数	  : 無し
'*	戻り値	  : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.13.2.27 新規作成 by 福岡
'************************************************************************
Function afInsertWorkDataTotal_InOut()
	Dim xSql

On Error Resume Next
	
	afInsertWorkDataTotal_InOut = False
	
	xSql = ""
	xSql = xSql & "INSERT INTO SVA_営業報告時間INOUT"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 天候"
	xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , IN客数"
	xSql = xSql & "     , IN売上"
	xSql = xSql & "     , IN日数"
	xSql = xSql & "     , OUT客数"
	xSql = xSql & "     , OUT売上"
	xSql = xSql & "     , OUT日数"
	xSql = xSql & "     , TOTAL客数"
	xSql = xSql & "     , TOTAL売上"
	xSql = xSql & "     , TOTAL日数"
	xSql = xSql & "     , 対象日 ) "
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 99999999"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 99999"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , SUM(IN客数)"
	xSql = xSql & "     , SUM(IN売上)"
	xSql = xSql & "     , SUM(IN日数)"
	xSql = xSql & "     , SUM(OUT客数)"
	xSql = xSql & "     , SUM(OUT売上)"
	xSql = xSql & "     , SUM(OUT日数)"
	xSql = xSql & "     , SUM(TOTAL客数)"
	xSql = xSql & "     , SUM(TOTAL売上)"
	xSql = xSql & "     , SUM(TOTAL日数)"
	xSql = xSql & "     , CASE CHARINDEX('天候', 対象日) WHEN 0 THEN 対象日 ELSE LEFT (対象日, CHARINDEX('天候', 対象日) - 3) END 対象日"
	xSql = xSql & "  FROM SVA_営業報告時間INOUT"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
	xSql = xSql & "     , 時間出力順"
	xSql = xSql & "     , 時間名称"
	xSql = xSql & "     , CASE CHARINDEX('天候', 対象日) WHEN 0 THEN 対象日 ELSE LEFT (対象日, CHARINDEX('天候', 対象日) - 3) END"

	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call asOutputLogTxt("afInsertWorkDataTotal_InOut","crw.asp",xSql,"")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afInsertWorkDataTotal_InOut = True
End Function
' Add -E- Rev 13.2.27

'************************************************************************
'*	関数名	  : afUpdateWorkDataDisplayName
'*	機能概要  : ワークデータの表示企業/店舗名を更新
'*	引数	  : vReqOutputType : 出力種類(0:時間別売上一覧 1:IN/OUT別時間別売上一覧)
'*	戻り値	  : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'************************************************************************
' Upd -S- Rev 13.2.27
'Function afUpdateWorkDataDisplayName()
Function afUpdateWorkDataDisplayName(vReqOutputType)
' Upd -E- Rev 13.2.27
	Dim xSqlCommon
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
' Add -S- Rev 13.2.27
	Dim xUpdTableNm
' Add -E- Rev 13.2.27

On Error Resume Next
	
	afUpdateWorkDataDisplayName = False

' Add -S- Rev 13.2.27
	'出力種類(0:時間別売上一覧)の場合
	If vReqOutputType = P_CON_OTYPE_NORMAL Then
		xUpdTableNm = "SVA_営業報告時間"
	'出力種類(1:IN/OUT別時間別売上一覧)の場合
	Else
		xUpdTableNm = "SVA_営業報告時間INOUT"
	End If
' Add -E- Rev 13.2.27
	
	'帳票表示設定を取得
' Upd -S- Rev 13.2.27
'	If Not cfGetRptDispConf(aplngKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVA_営業報告時間", "企業CD", "店舗CD" _
'						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
'						, xstrItemTenpoNM, False) Then
	If Not cfGetRptDispConf(aplngKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), xUpdTableNm, "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
' Upd -E- Rev 13.2.27
		'エラー
		Call asOutputLogTxt("afUpdateWorkDataDisplayName","crw.asp","","帳票表示設定取得エラー")
		apintErrCd = 99
		Exit Function
	End If
	
	xSql = ""
' Upd -S- Rev 13.2.27
'	xSql = xSql & "UPDATE SVA_営業報告時間"
	xSql = xSql & "UPDATE " & xUpdTableNm
' Upd -E- Rev 13.2.27
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
' Upd -S- Rev 13.2.27
'	xSql = xSql & "  FROM SVA_営業報告時間"
	xSql = xSql & "  FROM " & xUpdTableNm
' Upd -E- Rev 13.2.27
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call asOutputLogTxt("afUpdateWorkDataDisplayName","crw.asp",xSql,"")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function

'************************************************************************
'*	関数名	  : afOpenRpt 
'*	機能概要  : レポート表示
'*	引数	  : vReqOutputType : 出力種類(0:時間別売上一覧 1:IN/OUT別時間別売上一覧)
'*	戻り値	  : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'************************************************************************
' Upd -S- Rev 13.2.27
'Function afOpenRpt()
Function afOpenRpt(vReqOutputType)
' Upd -E- Rev 13.2.27
	Dim xSql
	Dim xobjSvf
' Add -S- Rev 13.2.27
	Dim xTableNm	'テーブル名
	Dim xFileNm		'SVFファイル名
	Dim xTateYoko	'印刷の向き(0:縦/1:横)
	Dim xSortColStr	'ソート用項目文字
' Add -E- Rev 13.2.27

On Error Resume Next
	
	afOpenRpt = False

' Add -S- Rev 13.2.27
	'出力種類(0:時間別売上一覧)の場合
	If vReqOutputType = P_CON_OTYPE_NORMAL Then
		xTableNm	= "SVA_営業報告時間"
		xFileNm		= "tar030.xml"
		xTateYoko	= 0	'縦
		xSortColStr	= ""
	'出力種類(1:IN/OUT別時間別売上一覧)の場合
	Else
		xTableNm = "SVA_営業報告時間INOUT"
		xFileNm		= "tar030_InOut.xml"
		xTateYoko	= 1	'横
		xSortColStr	= "TOTAL"
	End If
' Add -E- Rev 13.2.27
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , Right('0000000' + Convert(Varchar, 企業CD), 8) + Right('0000' + Convert(Varchar, 店舗CD), 5) AS 改ページキー"
' Upd -S- Rev 13.2.27
'	xSql = xSql & "  FROM SVA_営業報告時間"
	xSql = xSql & "  FROM " & xTableNm
' Upd -E- Rev 13.2.27
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_PDFALL,P_CON_PHASE_PDFSELECT
		xSql = xSql & "   AND 作成日時 = '" & Request("CreateDate") & "'"
		Select Case Cint(Request("processing"))
		Case P_CON_PHASE_PDFSELECT
			xSql = xSql & "   AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
			xSql = xSql & "   AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
		End Select
	Case Else
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
' Add -S- Rev 13.2.27
		If CStr(apintTenpoKbn) <> CON_TENPO Then
' Add -E- Rev 13.2.27
			Select Case Cint(Request("Shuturyoku"))
			Case P_CON_SHUTURYOKU_TENPO
				xSql = xSql & "   AND 店舗CD <> '99999'"
			Case P_CON_SHUTURYOKU_GOUKEI
				xSql = xSql & "   AND 店舗CD = '99999'"
			End Select
' Add -S- Rev 13.2.27
		End If
' Add -E- Rev 13.2.27
    End Select
	xSql = xSql & " ORDER BY"
	Select Case Right(Session("PROCID"), 1)
' Upd -S- Rev 13.2.27
'		Case "2", "3"
		Case "2", "3", "8"
' Upd -S- Rev 13.2.27
			xSql = xSql & "       CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END"
		Case Else
			xSql = xSql & "       企業CD"
	End Select
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 時間帯ﾌﾗｸﾞ"
	Select Case apintReqSort
		Case 1 '客数順
' Upd -S- Rev 13.2.27
'			xSql = xSql & ", 客数 DESC"
			xSql = xSql & ", " & xSortColStr & "客数 DESC"
' Upd -E- Rev 13.2.27
		Case 2 '金額順
' Upd -S- Rev 13.2.27
'			xSql = xSql & ", 売上 DESC"
			xSql = xSql & ", " & xSortColStr & "売上 DESC"
' Upd -E- Rev 13.2.27
		Case 3 '時間順
	End Select
	xSql = xSql & "     , 時間出力順"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, true)
		Case SQL_NG
			Call asOutputLogTxt("afOpenRpt","crw.asp",xSql,"")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 0
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
' Upd -S- Rev 13.2.27
'	xobjSvf.pLayoutFileName = "tar030.xml"
	xobjSvf.pLayoutFileName = xFileNm
' Upd -E- Rev 13.2.27
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	Dim xstrTemp
	If apintReqJikan = 1 Then
		xstrTemp = "来店時間"
	Else
		xstrTemp = "精算時間"
	End If
	Select Case apintReqSort
		Case 1
			xobjSvf.AddItemAssign "Text表示順" , xstrTemp & "・客数順"
		Case 2
			xobjSvf.AddItemAssign "Text表示順" , xstrTemp & "・金額順"
		Case 3
			xobjSvf.AddItemAssign "Text表示順" , xstrTemp & "・時間順"
	End Select
	
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
' Upd -S- Rev 13.2.27
'		Call cfSrchWriteEndLog(False, apstrSysDate)
		Call cfSrchWriteEndLog(True, apstrSysDate)
' Upd -E- Rev 13.2.27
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
// Upd -S- Rev 13.2.27
//			SubPdfWin = window.open('../tar030/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			SubPdfWin = window.open('../tar030/pop_pdf.asp?hidPdfName=<%=fName%>&TateYoko=<%=xTateYoko%>','',jOption)
// Upd -S- Rev 13.2.27
			
		//-->
		</script>
<%
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenRpt = True
End Function

'************************************************************************
'*	関数名	  : afOpenGrf
'*	機能概要  : 明細表示HTML文作成
'*	引数	  : vReqOutputType : 出力種類(0:時間別売上一覧 1:IN/OUT別時間別売上一覧)
'*	戻り値	  : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
'************************************************************************
' Upd -S- Rev 13.2.27
'Function afOpenGrf()
Function afOpenGrf(vReqOutputType)
' Upd -E- Rev 13.2.27
	Dim xIdx
	Dim xSql
	Dim xobjSvf
	Dim xstrTitle
	Dim xarrTempTbl()
	Dim xintTempCnt
' Add -S- Rev 13.2.27
	Dim xstrTableNm
	Dim xstrOrderBy
	Dim xstrFileNm1
	Dim xstrFileNm2
' Add -E- Rev 13.2.27
	
On Error Resume Next
	
	afOpenGrf = False

' Add -S- Rev 13.2.27
	If vReqOutputType = P_CON_OTYPE_NORMAL Then
		xstrTableNm = "SVA_G営業報告時間"
		xstrOrderBy = ""
		xstrFileNm1 = "tar030g_1.xml"
		xstrFileNm2 = "tar030g_2.xml"
	Else
		xstrTableNm = "SVA_G営業報告時間INOUT"
		xstrOrderBy = " CASE WHEN INOUT区分 = 0 THEN 3 ELSE INOUT区分 END, "
		xstrFileNm1 = "tar030g_InOut_1.xml"
		xstrFileNm2 = "tar030g_InOut_2.xml"
	End If
' Add -E- Rev 13.2.27
	
	'★ タイトル作成
	xstrTitle = ""
	xstrTitle = xstrTitle & "時間別売上"
	If apintPrevFlg = 0 Then
		xstrTitle = xstrTitle & "（金額・客数）"
	Else
		xstrTitle = xstrTitle & "（構成比）"
	End If
	If apblnReqTenpoNoselect Then
		'店舗選択無しの場合
		If apstrReqSelKigyo = "0" Then
			'企業選択無しの場合
			xstrTitle = xstrTitle & " 【全店舗合計】 "
		Else
			'企業選択有りの場合、企業名取得
			xSql = "SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & apstrReqSelKigyo
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
				Case SQL_NG, SQL_DATA_NONE
					Call asOutputLogTxt("afOpenGrf","crw.asp",xSql,"")
					apintErrCd = 99
					Exit Function
			End Select
			xstrTitle = xstrTitle & " 【" & xarrTempTbl(0, 0) & " 合計】 "
		End If
	Else
		'店舗選択有りの場合
		If InStr(apstrReqSelTenpoCSV, ",") <> 0 or apstrReqSelTenpoCSV = "0" Then
			'店舗複数選択の場合
			xstrTitle = xstrTitle & " 【合計】 "
		Else
			'店舗選択が一つだけの場合、店舗名取得
			xSql = "SELECT 店舗名称 FROM M_店舗"
			'店舗絞込み
			xSql = xSql & " INNER JOIN ("
			xSql = xSql &   cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0, "", apstrSelKigyoCd, apstrTenpoData)
			xSql = xSql & " ) WK_選択店舗 "
			xSql = xSql & " ON "
			xSql = xSql & "     M_店舗.企業CD = WK_選択店舗.企業CD "
			xSql = xSql & " AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
				Case SQL_NG, SQL_DATA_NONE
					Call asOutputLogTxt("afOpenGrf","crw.asp",xSql,"")
					apintErrCd = 99
					Exit Function
			End Select
			xstrTitle = xstrTitle & " 【" & xarrTempTbl(0, 0) & "】 "
			
		End If
	End If 
	Select Case apintReqJyoken
		Case 1
			If apstrReqDateFrom = apstrReqDateTo Then
				xstrTitle = xstrTitle & apstrReqDateFrom & "年度　"
			Else
				xstrTitle = xstrTitle & apstrReqDateFrom & "年度～" & apstrReqDateTo & "年度　"
			End If
		Case 2
			If apstrReqDateFrom = apstrReqDateTo Then
				xstrTitle = xstrTitle & apstrReqDateFrom & "月度　"
			Else
				xstrTitle = xstrTitle & apstrReqDateFrom & "月度～" & apstrReqDateTo & "月度　"
			end If
		Case "3"
			If apstrReqDateFrom = apstrReqDateTo Then
				xstrTitle = xstrTitle & apstrReqDateTo & "　"
			Else
				xstrTitle = xstrTitle & apstrReqDateFrom & "～" & apstrReqDateTo & "　"
			End If
	End Select
	If apintReqJikan = 1 Then 
		xstrTitle = xstrTitle & "(来店時間-"
	Else
		xstrTitle = xstrTitle & "(精算時間-"
	End If
	Select Case apintReqSort
		Case 1
			xstrTitle = xstrTitle & "客数順)"
		Case 2
			xstrTitle = xstrTitle & "金額順)"
		Case 3
			xstrTitle = xstrTitle & "時間順)"
	End Select
	
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT *"
' Upd -S- Rev 13.2.27
'	xSql = xSql & "  FROM SVA_G営業報告時間"
	xSql = xSql & "  FROM " & xstrTableNm
' Upd -E- Rev 13.2.27
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
' Add -S- Rev 13.2.27
	xSql = xSql & xstrOrderBy
' Add -E- Rev 13.2.27
	Select Case apintReqSort
		Case 1 '客数順
			xSql = xSql & " 客数 DESC, 時間出力順"
		Case 2 '金額順
			xSql = xSql & " 売上金額 DESC, 時間出力順"
		Case 3 '時間順
			xSql = xSql & " 時間出力順"
	End Select
	
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			Call asOutputLogTxt("afOpenGrf","crw.asp",xSql,"")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 0
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	If apintPrevFlg = 0 Then
' Upd -S- Rev 13.2.27
'		xobjSvf.pLayoutFileName = "tar030g_1.xml"
		xobjSvf.pLayoutFileName = xstrFileNm1
' Upd -E- Rev 13.2.27
	Else
' Upd -S- Rev 13.2.27
'		xobjSvf.pLayoutFileName = "tar030g_2.xml"
		xobjSvf.pLayoutFileName = xstrFileNm2
' Upd -E- Rev 13.2.27
	End If
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "タイトル" , xstrTitle
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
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
			SubPdfWin = window.open('../tar030/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
		//-->
		</script>
<%
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	'正常終了
	afOpenGrf = True
End Function

'************************************************************************
'*	関数名	  : afGetWeekDay
'*	機能概要  : 曜日取得
'*	引数	  : apstrDate : 日付
'*	戻り値	  : 曜日名
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
'************************************************************************
function afGetWeekDay(apstrDate)
	
	select case WeekDay(apstrDate)
	case 1
		afGetWeekDay = "(日)"
	case 2
		afGetWeekDay = "(月)"
	case 3
		afGetWeekDay = "(火)"
	case 4
		afGetWeekDay = "(水)"
	case 5
		afGetWeekDay = "(木)"
	case 6
		afGetWeekDay = "(金)"
	case 7
		afGetWeekDay = "(土)"
	end select		

end function

'************************************************************************
'*	関数名	  : asErrorHTML 
'*	機能概要  : エラー時のHTML文作成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
'************************************************************************
Sub asErrorHTML()
	Dim xMsg
	Dim xIdx

	'操作監視履歴(検索終了)
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'エラー分別
	Select Case apintErrCd
		Case 0
			xMsg = MSG_INF007
		Case 1
			xMsg = Replace(MSG_INF006, "{0}", "売上基本マスタ")
		Case 2
			xMsg = "売上基本マスタに相違があるため表示できません。<br>同一条件(基本マスタ)で絞り込んでください"
		Case Else
			xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	End Select

%>
<br>
<body>
<table border="0" cellspacing="0" cellpadding="0" align="center" width="100%">
<tr align="center">
	<td nowrap align="center">
		<font color="red"><b><%= xMsg%></b></font>
	</td>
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
'*  更新履歴　: Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'************************************************************************
Sub asCreateHtml_Jouken()
	Dim xTenpoDataTbl()
	Dim xTenpoDataCnt
	Dim xHyoujiJouken
	Dim xAllDataCount
' Add -S- Rev 13.2.27
	Dim xOutputTypeNm
' Add -E- Rev 13.2.27

' Add -S- Rev 13.2.27
	'操作監視履歴(検索終了)
	If (PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
' Add -E- Rev 13.2.27

	'表示条件(時間)
	select case apintReqJikan
	case P_CON_JIKAN_RAITEN
		xHyoujiJouken = "来店時間・"
	case P_CON_JIKAN_SEISAN
		xHyoujiJouken = "精算時間・"
	end select

	'表示条件(並び順)
	select case apintReqSort
	case P_CON_SORT_KYAKUSUU
		xHyoujiJouken = xHyoujiJouken & "客数順"
	case P_CON_SORT_KINGAKU
		xHyoujiJouken = xHyoujiJouken & "金額順"
	case P_CON_SORT_JIKAN
		xHyoujiJouken = xHyoujiJouken & "時間順"
	end select

' Add -S- Rev 13.2.27
	If apintReqToraCorpFlg = P_CON_TORA_CORP_ON Then
		Select Case apintReqOutputType
		Case P_CON_OTYPE_NORMAL
			xOutputTypeNm	= "時間別売上一覧"
		Case P_CON_OTYPE_IN_OUT
			xOutputTypeNm = "IN/OUT別時間別売上一覧"
		End Select
	End If
' Add -E- Rev 13.2.27

	Select Case SESSION("PROCID")
' Upd -S- Rev 13.2.27
'    Case P_CON_PROGRAM_ID_SEE,P_CON_PROGRAM_ID_SOR,P_CON_PROGRAM_ID_SVR
    Case P_CON_PROGRAM_ID_SEE,P_CON_PROGRAM_ID_SOR,P_CON_PROGRAM_ID_SVR,P_CON_PROGRAM_ID_SVR_TORA
' Upd -E- Rev 13.2.27
' Upd -S- Rev 13.2.27
'		if not afGetAllDataCount(xAllDataCount) then
		if not afGetAllDataCount(apintReqOutputType, xAllDataCount) then
' Upd -E- Rev 13.2.27
			exit sub
		end if

		if xAllDataCount = 0 then
			apintErrCd = P_CON_ERR_NODATA
			asErrorHTML()
			exit sub
		end if
	end select

	'店舗データ取得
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
<div class="divMeisaiFrame">
    <table>
        <tr>
            <td width="40px">対象日</td>
            <td>：&nbsp;&nbsp;</td>
            <td id="taishoubi" width="450px"></td>
            <td>表示条件&nbsp;&nbsp;：&nbsp;&nbsp;<%=xHyoujiJouken%></td>
        </tr>
<%
		Select Case SESSION("PROCID")
        Case P_CON_PROGRAM_ID_SEE,P_CON_PROGRAM_ID_SOR
%>
        <tr>
            <td>
<%
			Select Case SESSION("PROCID")
			Case P_CON_PROGRAM_ID_SEE
%>
				企業名（R）
<%
' Upd -S- Rev 13.2.27
'	        Case P_CON_PROGRAM_ID_SOR
	        Case P_CON_PROGRAM_ID_SOR, P_CON_PROGRAM_ID_SVR_TORA
' Upd -E- Rev 13.2.27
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
<%' Add -S- Rev 13.2.27
			If apintReqToraCorpFlg = P_CON_TORA_CORP_ON Then
%>
            <td>出力内容&nbsp;&nbsp;：&nbsp;&nbsp;<%=xOutputTypeNm%></td>
<%
			End If
' Add -E- Rev 13.2.27%>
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
' Add -S- Rev 13.2.27
	If apintReqOutputType = P_CON_OTYPE_NORMAL Then
' Add -E- Rev 13.2.27
		Select Case SESSION("PROCID")
' Upd -S- Rev 13.2.27
'        Case P_CON_PROGRAM_ID_HONBU
        Case P_CON_PROGRAM_ID_HONBU, P_CON_PROGRAM_ID_HONBU_TORA
' Upd -E- Rev 13.2.27
			'「年度」指定で検索実行時は入力画面へのリンクは表示しない
			if apintReqJyoken <> 1 then
        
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
					If cfCheckUseFunction_t("taf120",True) Then
%>
						<a href="#" alt="売上時間別入力" id="linkUriageJikanbetu" class="link">売上時間別入力</a>
<%
					End If
			end if
%>
		</td></tr>
	</table>
<%
			end if
        End Select
' Add -S- Rev 13.2.27
	End If
' Add -E- Rev 13.2.27
    
    if apintReqJyoken <> 3 and apblnFlgUriKihonDiff = false Then
		apstrReqHeader = apstrReqHeader & "  " & Left (apstrLoopDateFrom, 4)    & "年"
		apstrReqHeader = apstrReqHeader & Mid  (apstrLoopDateFrom, 6, 2) & "月"
		apstrReqHeader = apstrReqHeader & Right(apstrLoopDateFrom, 2)    & "日 ～ "
		apstrReqHeader = apstrReqHeader & Left (apstrLoopDateTo, 4)      & "年"
		apstrReqHeader = apstrReqHeader & Mid  (apstrLoopDateTo, 6, 2)   & "月"
		apstrReqHeader = apstrReqHeader & Right(apstrLoopDateTo, 2)      & "日"
    end if
%>
	<input type="hidden" id="hidJikan" value="<%=apintReqJikan%>">
	<input type="hidden" id="hidSort" value="<%=apintReqSort%>">
	<input type="hidden" id="hidJyoken" value="<%=apintReqJyoken%>">
	<input type="hidden" id="hidTaishoubi" value="<%=apstrReqHeader%>">
	<input type="hidden" id="hidTaishoubi_KigyouTenpo" value="<%=Join(apTaishoubi_KigyouTenpo,",")%>">
	<input type="hidden" id="hidTaishoubi_Meisai" value="<%=Join(apTaishoubi_Meisai,",")%>">
<%' Add -S- Rev 13.2.27%>
	<input type="hidden" name="hidProcId" value="<%=Request("hidProcId")%>">
<%' Add -E- Rev 13.2.27%>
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
            $("#divMeisaiForPDF").load("../tar030/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFALL %>
				,CreateDate		: "<%= apstrSysDate %>"
				,hidPage		: csGetCookie('hidPage')
				,hidDate		: csGetCookie('hidDate')
				,hidTime		: csGetCookie('hidTime')
				,hidJikan		: $("#hidJikan").val()
				,hidSort		: $("#hidSort").val()
// Add -S- Rev 13.2.27
				,OutputType		: "<%= request("OutputType") %>"
// Add -E- Rev 13.2.27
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
            $("#divMeisaiForPDF").load("../tar030/crw.asp"
				, {
				processing		: <%= P_CON_PHASE_PDFSELECT %>
				,TenpoCD		: jTenpoCD
				,CreateDate		: "<%= apstrSysDate %>"
				,hidPage		: csGetCookie('hidPage')
				,hidDate		: csGetCookie('hidDate')
				,hidTime		: csGetCookie('hidTime')
				,hidJikan		: $("#hidJikan").val()
				,hidSort		: $("#hidSort").val()
// Add -S- Rev 13.2.27
				,OutputType		: "<%= request("OutputType") %>"
// Add -E- Rev 13.2.27
				}
			, function(text, status) {asjExecute_CallBack(text, status);
			})
        });
        
        //売上入力へ
        $("#linkUriage").click(function () {
			document.frmKensaku.action = "../taf100/default.asp";
			document.frmKensaku.submit();
		})

        //売上時間別入力へ
        $("#linkUriageJikanbetu").click(function () {
			document.frmKensaku.action = "../taf120/default.asp";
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
	var ttt
	ttt=0;

	if ($("#selTenpo_meisai").is(':visible')){
		if ($("#selTenpo_meisai option:selected").val() == undefined){
			$("#selTenpo_meisai").get(0).selectedIndex = 0;
			asjControlButtondisplay();
		}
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
	$("#divMeisai_meisai").load("../tar030/crw.asp"
		, {
		processing		: <%= P_CON_PHASE_CHANGEPAGE %>
		,TenpoCD		: jTenpoCD
		,CreateDate		: "<%= apstrSysDate %>"
		,hidSort		: "<%= apintReqSort %>"
		,selKigyoList	: "<%= request("selKigyoList") %>"
// Add -S- Rev 13.2.27
		,OutputType		: "<%= request("OutputType") %>"
// Add -E- Rev 13.2.27
		}
	, function(text, status) {
	    if (asjExecute_CallBack(text, status)){
	 		//ie6で画面遷移から戻ってきた時に店舗selectが残るので開いて閉じる
	 		$("#divKensaku").toggle();
	 		$("#divKensaku").toggle();
		}
	})
}

</script>
<%
End Sub

'************************************************************************
'*  関数名　: afGetTenpo
'*  機能概要: 検索結果店舗取得
'*  引数　　: rTenpoDataTbl：結果が格納される配列
'*			: rTenpoDataCnt：検索結果レコード数 
'*  備考　　:
'*  更新履歴: Rev.11.7.7 新規作成 by 田坂
'*  　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'************************************************************************
Function afGetTenpo(ByRef rTenpoDataTbl,ByRef rTenpoDataCnt)
	Dim xSql
	Dim xResult
	Dim xTblNm
' Add -S- Rev 13.2.27
	Dim xTblNmSVA
' Add -E- Rev 13.2.27

	'店舗名称の取得ﾃｰﾌﾞﾙを設定
	Select Case SESSION("PROCID")
' Upd -S- Rev 13.2.27
'    Case P_CON_PROGRAM_ID_HONBU
    Case P_CON_PROGRAM_ID_HONBU, P_CON_PROGRAM_ID_HONBU_TORA
' Upd -E- Rev 13.2.27
		xTblNm = "MT_店舗選択表示"
	Case P_CON_PROGRAM_ID_SEE
		xTblNm = "MT_店舗選択表示_See"
	Case P_CON_PROGRAM_ID_SOR
		xTblNm = "MT_店舗選択表示_Sor"
' Upd -S- Rev 13.2.27
'	Case P_CON_PROGRAM_ID_SVR
	Case P_CON_PROGRAM_ID_SVR, P_CON_PROGRAM_ID_SVR_TORA
' Upd -E- Rev 13.2.27
		xTblNm = "MT_店舗選択表示_Svr"
	End Select

' Add -S- Rev 13.2.27
	Select Case apintReqOutputType
	Case P_CON_OTYPE_NORMAL
		xTblNmSVA	= "SVA_営業報告時間"
	Case P_CON_OTYPE_IN_OUT
		xTblNmSVA	= "SVA_営業報告時間INOUT"
	End Select
' Add -E- Rev 13.2.27

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     RIGHT ('0000000' + CONVERT(VARCHAR, W.企業CD), 8) + RIGHT ('0000' + CONVERT(VARCHAR, W.店舗CD), 5) 企業店舗CD"
	xSql = xSql & "     , CASE W.店舗CD "
	xSql = xSql & "         WHEN '99999' THEN '★総合計★' "
	xSql = xSql & "         ELSE M.表示名称 "
	xSql = xSql & "         END "
	xSql = xSql & "     , CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END "
	xSql = xSql & "     , 店舗CD "
	xSql = xSql & " FROM"
	xSql = xSql & "     ( "
	xSql = xSql & "             " & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrSvrUserId, 0,apstrKiten, apstrSelKigyoCd, apstrTenpoData)
	xSql = xSql & "         UNION "
	xSql = xSql & "         SELECT"
	xSql = xSql & "             E.企業CD"
	xSql = xSql & "             , E.店舗CD"
	xSql = xSql & "         FROM"
' Upd -S- Rev 13.2.27
'	xSql = xSql & "             SVA_営業報告時間 E "
	xSql = xSql & "           " & xTblNmSVA & " E "
' Upd -E- Rev 13.2.27
	xSql = xSql & "         WHERE"
	xSql = xSql & "             E.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "             AND E.作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "     ) W "
	xSql = xSql & "     LEFT JOIN " & xTblNm & " M"
	xSql = xSql & "         ON W.企業CD = M.表示企業CD "
	xSql = xSql & "         AND W.店舗CD = M.表示店舗CD "
	xSql = xSql & "         AND ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	Select Case SESSION("PROCID")
' Upd -S- Rev 13.2.27
'	Case P_CON_PROGRAM_ID_SVR
	Case P_CON_PROGRAM_ID_SVR, P_CON_PROGRAM_ID_SVR_TORA
' Upd -E- Rev 13.2.27
		xSql = xSql & "         AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrSvrUserId & "' "
	end select

' Add -S- Rev 13.2.27
	If CStr(apintTenpoKbn) <> CON_TENPO Then
' Add -E- Rev 13.2.27
		Select Case Cint(Request("Shuturyoku"))
		Case P_CON_SHUTURYOKU_GOUKEI
			xSql = xSql & " WHERE W.店舗CD = 99999 "
		end select
	
		'総合計出力対象の場合、ｾﾚｸﾄﾎﾞｯｸｽ選択肢に「総合計」追加
		Select Case CInt(Request("Shuturyoku"))
		Case P_CON_SHUTURYOKU_ALL
			xSql = xSql & " UNION ( SELECT '9999999999999','★総合計★','99999999','99999') "
		End Select
' Add -S- Rev 13.2.27
	End If
' Add -E- Rev 13.2.27
	
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END"
    xSql = xSql & "     , 店舗CD"

	'SQL実行
	xResult = cfMkArraySearchData(xSql,rTenpoDataCnt,rTenpoDataTbl,true)
	Select Case xResult
		Case SQL_NG
			Call asOutputLogTxt("afGetTenpo","crw.asp",xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			asErrorHTML()
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_NODATA
			asErrorHTML()
			Exit Function
	End Select
	
	afGetTenpo = True

End Function

'************************************************************************
'*  関数名　　: asCreateHtml_Meisai
'*  機能概要　: 明細HTML生成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'************************************************************************
Sub asCreateHtml_Meisai()
Dim xMeisaiDataTbl_jikan()
Dim xMeisaiDataCnt_jikan
Dim xMeisaiDataTbl_meishou()
Dim xMeisaiDataCnt_meishou
Dim xIdx
Dim xTaishoubi
Dim xKigyoumei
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

	if not afGetMeisaiData(xMeisaiDataTbl_jikan,xMeisaiDataCnt_jikan,0) then
		exit sub
	end if
	if not afGetMeisaiData(xMeisaiDataTbl_meishou,xMeisaiDataCnt_meishou,1) then
		exit sub
	end if
	
	if xMeisaiDataCnt_jikan + xMeisaiDataCnt_meishou = 0 then
' Upd -S- Rev 13.2.27
'		if not afGetAllDataCount(xAllDataCount) then
		if not afGetAllDataCount(P_CON_OTYPE_NORMAL, xAllDataCount) then
' Upd -E- Rev 13.2.27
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
				apintErrCd = 2
			else
%>
				<script type="text/javascript">
					$("#btnPDFAll").hide();
					$("#btnPDFSELECT").hide();
					$("#taishoubi").text($("#hidTaishoubi").val());
				</script>
<%
				apintErrCd = P_CON_ERR_NODATA
			end if
			asErrorHTML()
		else
%>
			<script type="text/javascript">
				if (0 < '<%=xAllDataCount%>'){
					$("#btnPDFAll").show();
				}else{
					$("#btnPDFAll").hide();
				}
				$("#btnPDFSELECT").hide();
				switch ($("#hidJyoken").val()) {
				case "1":
				case "2":
					var tempArrayTaishoubi = new Array();
					var tempArrayTenpoKigyou = new Array();
					tempArrayTaishoubi = $("#hidTaishoubi_Meisai").val().split(",");
					tempArrayTenpoKigyou = $("#hidTaishoubi_KigyouTenpo").val().split(",");
					if (jQuery.inArray('<%=Request("TenpoCD")%>', tempArrayTenpoKigyou) != -1){
						$("#taishoubi").text(tempArrayTaishoubi[jQuery.inArray('<%=Request("TenpoCD")%>', tempArrayTenpoKigyou)]);
					}
					break;
				case "3":
					$("#taishoubi").text($("#hidTaishoubi").val());
					break;
				}
			</script>
<%
			apintErrCd = P_CON_ERR_NODATA
			asErrorHTML()
		end if
		Exit sub
	else
%>
		<script type="text/javascript">
			$("#btnPDFAll").show();
			$("#btnPDFSELECT").show();
		</script>
<%
	end if
	
'	if Request("TenpoCD") <> 9999999999999 then
		if xMeisaiDataCnt_jikan then
			xTaishoubi=xMeisaiDataTbl_jikan(12,0)
		else
			xTaishoubi=xMeisaiDataTbl_meishou(12,0)
		end if
%>
		<script type="text/javascript">
			$("#taishoubi").text('<%=xTaishoubi%>');
		</script>
<%
'	end if
%>
<!-- 明細 -->
	<table class="tbl_radius tbl_shadow tbl_center tableMeisai">
        <col width="169px">
        <col width="50px">
        <col width="61px">
        <col width="63px">
        <col width="63px">
        <col width="54px">
        <col width="53px">
        <col width="53px">
        <col width="96px">
        <col width="54px">
        <col width="87px">
        <thead>
	        <tr>
	            <td class="cell_header cell_center">時間</td>
	            <td class="cell_header cell_center">組数</td>
	            <td class="cell_header cell_center">平均組数</td>
	            <td class="cell_header cell_center">客数</td>
	            <td class="cell_header cell_center">平均客数</td>
	            <td class="cell_header cell_center">構成比</td>
	            <td class="cell_header cell_center">組単価</td>
	            <td class="cell_header cell_center">客単価</td>
	            <td class="cell_header cell_center">金額</td>
	            <td class="cell_header cell_center">構成比</td>
	            <td class="cell_header cell_center">人件費</td>
	        </tr>
        </thead>
        <tbody>
<%
			for xIdx = 0 To ubound(xMeisaiDataTbl_jikan,2)
				if xMeisaiDataTbl_jikan(1,xIdx) = "合計" then
%>
					</tbody>
					<tfoot>
					    <tr>
					        <td class="cell_header cell_center">合計</td>
							<td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(2,xIdx),0)%></td>
							<td class="sub_cell_field cell_right"></td>
							<td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(4,xIdx),0)%></td>
							<td class="sub_cell_field cell_right"></td>
							<td class="sub_cell_field cell_right"></td>
							<td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(7,xIdx),0)%></td>
							<td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(8,xIdx),0)%></td>
							<td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(9,xIdx),0)%></td>
							<td class="sub_cell_field cell_right"></td>
							<td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(11,xIdx),0)%></td>
					    </tr>
					</tfoot>
<%
				else
%>
					<tr>
					    <td class="cell_center"><%=xMeisaiDataTbl_jikan(1,xIdx)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(2,xIdx),0)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(3,xIdx),1)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(4,xIdx),0)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(5,xIdx),1)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(6,xIdx),1)%>%</td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(7,xIdx),0)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(8,xIdx),0)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(9,xIdx),0)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(10,xIdx),1)%>%</td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_jikan(11,xIdx),0)%></td>
					</tr>
<%
				end if
			next
%>
    </table>
<%
	if xMeisaiDataCnt_meishou then
%>
	<br>
	<table class="tbl_radius tbl_shadow tbl_center tableMeisai">
        <col width="169px">
        <col width="50px">
        <col width="61px">
        <col width="63px">
        <col width="63px">
        <col width="54px">
        <col width="53px">
        <col width="53px">
        <col width="96px">
        <col width="54px">
        <col width="87px">
        <thead>
	        <tr>
	            <td class="cell_header cell_center">名称</td>
	            <td class="cell_header cell_center">組数</td>
	            <td class="cell_header cell_center">平均組数</td>
	            <td class="cell_header cell_center">客数</td>
	            <td class="cell_header cell_center">平均客数</td>
	            <td class="cell_header cell_center">構成比</td>
	            <td class="cell_header cell_center">組単価</td>
	            <td class="cell_header cell_center">客単価</td>
	            <td class="cell_header cell_center">金額</td>
	            <td class="cell_header cell_center">構成比</td>
	            <td class="cell_header cell_center">人件費</td>
	        </tr>
        </thead>
        <tbody>
<%
			for xIdx = 0 To ubound(xMeisaiDataTbl_meishou,2)
				if xMeisaiDataTbl_meishou(1,xIdx) = "合計" then
%>
					</tbody>
					<tfoot>
					    <tr>
					        <td class="cell_header cell_center">合計</td>
							<td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(2,xIdx),0)%></td>
							<td class="sub_cell_field cell_right"></td>
							<td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(4,xIdx),0)%></td>
							<td class="sub_cell_field cell_right"></td>
							<td class="sub_cell_field cell_right"></td>
							<td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(7,xIdx),0)%></td>
							<td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(8,xIdx),0)%></td>
							<td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(9,xIdx),0)%></td>
							<td class="sub_cell_field cell_right"></td>
							<td class="sub_cell_field cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(11,xIdx),0)%></td>
					    </tr>
					</tfoot>
<%
				else
%>
					<tr>
					    <td class="cell_center"><%=xMeisaiDataTbl_meishou(1,xIdx)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(2,xIdx),0)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(3,xIdx),1)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(4,xIdx),0)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(5,xIdx),1)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(6,xIdx),1)%>%</td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(7,xIdx),0)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(8,xIdx),0)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(9,xIdx),0)%></td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(10,xIdx),1)%>%</td>
					    <td class="cell_right"><%=afFormatNumber(xMeisaiDataTbl_meishou(11,xIdx),0)%></td>
					</tr>
<%
				end if
			next
%>
    </table>
<%
	end if
%>
<script type="text/javascript">
    //=================================================
    // 画面ロード時
    //=================================================
    $(function () {
        //明細に交互に色を付ける
        $('.tableMeisai tbody tr:even td').addClass("cell_field_odd");
        $('.tableMeisai tbody tr:odd td').addClass("cell_field_even");
		
		//$("#taishoubi").text('<%=xTaishoubi%>');
	})
</script>
<%
End Sub

' Add -S- Rev 13.2.27
'************************************************************************
'*  関数名　　: asCreateHtml_Meisai_InOut
'*  機能概要　: 明細HTML生成(IN/OUT別時間別売上一覧用)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.13.2.27 新規作成 by 福岡
'************************************************************************
Sub asCreateHtml_Meisai_InOut()

Const CON_POS_IOT_STA	=  2	'IN/OUT/TOTALの開始位置
Const CON_POS_IOT_END	= 19	'IN/OUT/TOTALの終了位置

Dim xMeisaiDataTbl_jikan()
Dim xMeisaiDataCnt_jikan
Dim xMeisaiDataTbl_meishou()
Dim xMeisaiDataCnt_meishou
Dim xIdx
Dim xPos
Dim xLine
Dim xTotal
Dim xTaishoubi
Dim xKigyoumei
Dim xAllDataCount

'	Select Case SESSION("PROCID")
'    Case P_CON_PROGRAM_ID_SEE,P_CON_PROGRAM_ID_SOR
'		if Request("TenpoCD") = 9999999999999 then
'			xKigyoumei = afGetKigyouNM(request("selKigyoList"))
'		else
'			xKigyoumei = afGetKigyouNM(left(Request("TenpoCD"),8))
'		end if
%>
<!--
		<script type="text/javascript">
				$("#kigyoumei").text('<%=xKigyoumei%>');
		</script>
-->
<%
'	End Select

	if not afGetMeisaiData_InOut(xMeisaiDataTbl_jikan,xMeisaiDataCnt_jikan,0) then
		exit sub
	end if
	if not afGetMeisaiData_InOut(xMeisaiDataTbl_meishou,xMeisaiDataCnt_meishou,1) then
		exit sub
	end if
	if xMeisaiDataCnt_jikan + xMeisaiDataCnt_meishou = 0 then
		if not afGetAllDataCount(P_CON_OTYPE_IN_OUT, xAllDataCount) then
			exit sub
		end if
		if Request("TenpoCD") = 9999999999999 then
			if 0 < xAllDataCount then
%>
				<script type="text/javascript">
					$("#btnPDFAll").show();
					$("#btnPDFSELECT").hide();
					$("#taishoubi").text("");
				</script>
<%
				apintErrCd = 2
			else
%>
				<script type="text/javascript">
					$("#btnPDFAll").hide();
					$("#btnPDFSELECT").hide();
					$("#taishoubi").text($("#hidTaishoubi").val());
				</script>
<%
				apintErrCd = P_CON_ERR_NODATA
			end if
			asErrorHTML()
		else
%>
			<script type="text/javascript">
				if (0 < '<%=xAllDataCount%>'){
					$("#btnPDFAll").show();
				}else{
					$("#btnPDFAll").hide();
				}
				$("#btnPDFSELECT").hide();
				switch ($("#hidJyoken").val()) {
				case "1":
				case "2":
					var tempArrayTaishoubi = new Array();
					var tempArrayTenpoKigyou = new Array();
					tempArrayTaishoubi = $("#hidTaishoubi_Meisai").val().split(",");
					tempArrayTenpoKigyou = $("#hidTaishoubi_KigyouTenpo").val().split(",");
					if (jQuery.inArray('<%=Request("TenpoCD")%>', tempArrayTenpoKigyou) != -1){
						$("#taishoubi").text(tempArrayTaishoubi[jQuery.inArray('<%=Request("TenpoCD")%>', tempArrayTenpoKigyou)]);
					}
					break;
				case "3":
					$("#taishoubi").text($("#hidTaishoubi").val());
					break;
				}
			</script>
<%
			apintErrCd = P_CON_ERR_NODATA
			asErrorHTML()
		end if
		Exit sub
	else
%>
		<script type="text/javascript">
			$("#btnPDFAll").show();
			$("#btnPDFSELECT").show();
		</script>
<%
	end if
	
	if xMeisaiDataCnt_jikan then
		xTaishoubi=xMeisaiDataTbl_jikan(20,0)
	else
		xTaishoubi=xMeisaiDataTbl_meishou(20,0)
	end if
%>
		<script type="text/javascript">
			$("#taishoubi").text('<%=xTaishoubi%>');
		</script>
<!-- 明細 -->
<%
Const CON_WIDTH_TIME	= 170	'時間
Const CON_WIDTH_KYA_CNT	=  70	'客数
Const CON_WIDTH_KYA_AVE	=  75	'平均客数
Const CON_WIDTH_KYA_KOU	=  55	'構成比(客)
Const CON_WIDTH_KYA_TAN	=  60	'客単価
Const CON_WIDTH_KIN_GAK	=  95	'金額
Const CON_WIDTH_KIN_KOU	=  55	'構成比(売上)

Dim xTableWidth

xTableWidth = CON_WIDTH_TIME _
			+(CON_WIDTH_KYA_CNT _
			+ CON_WIDTH_KYA_AVE _
			+ CON_WIDTH_KYA_KOU _
			+ CON_WIDTH_KYA_TAN _
			+ CON_WIDTH_KIN_GAK _
			+ CON_WIDTH_KIN_KOU) * 3
%>
	<table class="tbl_radius tbl_shadow tbl_center tableMeisai" width="<%=xTableWidth%>px">
        <col width="<%=CON_WIDTH_TIME%>px">
<%	for xIdx = 0 To 2 %>
        <col width="<%=CON_WIDTH_KYA_CNT%>px">
        <col width="<%=CON_WIDTH_KYA_AVE%>px">
        <col width="<%=CON_WIDTH_KYA_KOU%>px">
        <col width="<%=CON_WIDTH_KYA_TAN%>px">
        <col width="<%=CON_WIDTH_KIN_GAK%>px">
        <col width="<%=CON_WIDTH_KIN_KOU%>px">
<%	Next %>
        <thead>
		<tr>
			<td class="cell_header cell_center" rowspan="2">時間</td>
			<td class="cell_header cell_center" colspan="6">IN</td>
			<td class="cell_header cell_center" colspan="6">OUT</td>
			<td class="cell_header cell_center" colspan="6">TOTAL</td>
		</tr>
		<tr>
<%	for xIdx = 0 To 2 %>
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">平均客数</td>
			<td class="cell_header cell_center">構成比</td>
			<td class="cell_header cell_center">客単価</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">構成比</td>
<%	Next %>
		</tr>
        </thead>
        <tbody>
<%
			for xIdx = 0 To ubound(xMeisaiDataTbl_jikan,2)
				if xMeisaiDataTbl_jikan(1,xIdx) = "合計" then
%>
					</tbody>
					<tfoot>
					    <tr>
					        <td class="cell_header cell_center">合計</td>
<%
					For xPos = CON_POS_IOT_STA To CON_POS_IOT_END
						' 合計無し・・・平均客数 / 構成比(客数) / 構成比(売上)
						If xPos = 3 Or xPos = 4 Or xPos = 7 Or xPos = 9 Or xPos = 10 Or xPos = 13 Or xPos = 15 Or xPos = 16 Or xPos = 19 Then
							xTotal = ""
						' 合計有り・・・客数 / 客単価 / 金額
						Else
							xTotal = afFormatNumber(xMeisaiDataTbl_jikan(xPos,xIdx),0)
						End If
%>
							<td class="sub_cell_field cell_right"><%=xTotal%></td>
<%
					Next
%>
					    </tr>
					</tfoot>
<%
				else
%>
					<tr>
					    <td class="cell_center"><%=xMeisaiDataTbl_jikan(1,xIdx)%></td>
<%
					For xPos = CON_POS_IOT_STA To CON_POS_IOT_END
						' 小数第1位まで・・・平均客数 / 構成比(客数) / 構成比(売上)
						If xPos = 3 Or xPos = 9 Or xPos = 15 Then
							xLine = afFormatNumber(xMeisaiDataTbl_jikan(xPos,xIdx),1)
						' 小数第1位まで＋%・・・構成比(客数) / 構成比(売上)
						ElseIf xPos = 4 Or xPos = 7 Or xPos = 10 Or xPos = 13 Or xPos = 16 Or xPos = 19 Then
							xLine = afFormatNumber(xMeisaiDataTbl_jikan(xPos,xIdx),1) & "%"
						' 小数無し・・・客数 / 客単価 / 金額
						Else
							xLine = afFormatNumber(xMeisaiDataTbl_jikan(xPos,xIdx),0)
						End If
%>
					    <td class="cell_right"><%=xLine%></td>
<%
					Next
%>
					</tr>
<%
				end if
			next
%>
    </table>
<%
	if xMeisaiDataCnt_meishou then
%>
	<br>
	<table class="tbl_radius tbl_shadow tbl_center tableMeisai" width="<%=xTableWidth%>px">
        <col width="<%=CON_WIDTH_TIME%>px">
<%	for xIdx = 0 To 2 %>
        <col width="<%=CON_WIDTH_KYA_CNT%>px">
        <col width="<%=CON_WIDTH_KYA_AVE%>px">
        <col width="<%=CON_WIDTH_KYA_KOU%>px">
        <col width="<%=CON_WIDTH_KYA_TAN%>px">
        <col width="<%=CON_WIDTH_KIN_GAK%>px">
        <col width="<%=CON_WIDTH_KIN_KOU%>px">
<%	Next %>
        <thead>
		<tr>
			<td class="cell_header cell_center" rowspan="2">時間</td>
			<td class="cell_header cell_center" colspan="6">IN</td>
			<td class="cell_header cell_center" colspan="6">OUT</td>
			<td class="cell_header cell_center" colspan="6">TOTAL</td>
		</tr>
		<tr>
<%	for xIdx = 0 To 2 %>
			<td class="cell_header cell_center">客数</td>
			<td class="cell_header cell_center">平均客数</td>
			<td class="cell_header cell_center">構成比</td>
			<td class="cell_header cell_center">客単価</td>
			<td class="cell_header cell_center">金額</td>
			<td class="cell_header cell_center">構成比</td>
<%	Next %>
		</tr>
        </thead>
        <tbody>
<%
			for xIdx = 0 To ubound(xMeisaiDataTbl_meishou,2)
				if xMeisaiDataTbl_meishou(1,xIdx) = "合計" then
%>
					</tbody>
					<tfoot>
					    <tr>
					        <td class="cell_header cell_center">合計</td>
<%
					For xPos = CON_POS_IOT_STA To CON_POS_IOT_END
						' 合計無し・・・平均客数 / 構成比(客数) / 構成比(売上)
						If xPos = 3 Or xPos = 4 Or xPos = 7 Or xPos = 9 Or xPos = 10 Or xPos = 13 Or xPos = 15 Or xPos = 16 Or xPos = 19 Then
							xTotal = ""
						' 合計有り・・・客数 / 客単価 / 金額
						Else
							xTotal = afFormatNumber(xMeisaiDataTbl_meishou(xPos,xIdx),0)
						End If
%>
							<td class="sub_cell_field cell_right"><%=xTotal%></td>
<%
					Next
%>
					    </tr>
					</tfoot>
<%
				else
%>
					<tr>
					    <td class="cell_center"><%=xMeisaiDataTbl_meishou(1,xIdx)%></td>
<%
					For xPos = CON_POS_IOT_STA To CON_POS_IOT_END
						' 小数第1位まで・・・平均客数 / 構成比(客数) / 構成比(売上)
						If xPos = 3 Or xPos = 9 Or xPos = 15 Then
							xLine = afFormatNumber(xMeisaiDataTbl_meishou(xPos,xIdx),1)
						' 小数第1位まで＋%・・・構成比(客数) / 構成比(売上)
						ElseIf xPos = 4 Or xPos = 7 Or xPos = 10 Or xPos = 13 Or xPos = 16 Or xPos = 19 Then
							xLine = afFormatNumber(xMeisaiDataTbl_meishou(xPos,xIdx),1) & "%"
						' 小数無し・・・客数 / 客単価 / 金額
						Else
							xLine = afFormatNumber(xMeisaiDataTbl_meishou(xPos,xIdx),0)
						End If
%>
					    <td class="cell_right"><%=xLine%></td>
<%
					Next
%>
					</tr>
<%
				end if
			next
%>
    </table>
<%
	end if
%>
<script type="text/javascript">
    //=================================================
    // 画面ロード時
    //=================================================
    $(function () {
        //明細に交互に色を付ける
        $('.tableMeisai tbody tr:even td').addClass("cell_field_odd");
        $('.tableMeisai tbody tr:odd td').addClass("cell_field_even");
		
		//$("#taishoubi").text('<%=xTaishoubi%>');
	})
</script>
<%
End Sub
' Add -E- Rev 13.2.27

'************************************************************************
'*  関数名　: afGetMeisaiData
'*  機能概要: 明細表示用データ取得
'*  引数　　: rMeisaiDataTbl：結果が格納される配列
'*			: rMeisaiDataCnt：検索結果レコード数 
'*			: vJikantaiFlg	：時間帯フラグ 
'*  備考　　:
'*  更新履歴: Rev.11.7.7 新規作成 by 田坂
'************************************************************************
Function afGetMeisaiData(ByRef rMeisaiDataTbl,ByRef rMeisaiDataCnt,ByVal vJikantaiFlg)
	Dim xSql
	Dim xResult

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     E.時間帯ﾌﾗｸﾞ"
	xSql = xSql & "     , E.時間名称"
	xSql = xSql & "     , E.組数"
	xSql = xSql & "     , E.組数 / E.日数 平均組数"
	xSql = xSql & "     , E.客数"
	xSql = xSql & "     , E.客数 / E.日数 平均客数"
	xSql = xSql & "     , CASE ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(客数) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間 "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.客数 / ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(客数) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間 "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         END 客数構成比"
	xSql = xSql & "     , CASE E.組数 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.売上 / E.組数 "
	xSql = xSql & "         END 組単価"
	xSql = xSql & "     , CASE E.客数 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.売上 / E.客数 "
	xSql = xSql & "         END 客単価"
	xSql = xSql & "     , E.売上 金額"
	xSql = xSql & "     , CASE ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(売上) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間 "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.売上 / ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(売上) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間 "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         END 構成比"
	xSql = xSql & "     , E.人件費"
	xSql = xSql & "     , E.対象日 "
	xSql = xSql & "     , E.企業CD "
	xSql = xSql & " FROM"
	xSql = xSql & "     SVA_営業報告時間 E "
	xSql = xSql & " WHERE"
	xSql = xSql & "     E.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "     AND E.作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "     AND E.企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "     AND E.店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "		AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & " UNION ALL "
	xSql = xSql & " SELECT"
	xSql = xSql & "     E2.時間帯ﾌﾗｸﾞ"
	xSql = xSql & "     , '合計' 時間名称"
	xSql = xSql & "     , SUM(E2.組数) 組数"
	xSql = xSql & "     , 0 平均組数"
	xSql = xSql & "     , SUM(E2.客数) 客数"
	xSql = xSql & "     , 0 平均客数"
	xSql = xSql & "     , 0 客数構成比"
	xSql = xSql & "     , CASE SUM(E2.組数) "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE SUM(E2.売上) / SUM(E2.組数) "
	xSql = xSql & "         END 組単価"
	xSql = xSql & "     , CASE SUM(E2.客数) "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE SUM(E2.売上) / SUM(E2.客数) "
	xSql = xSql & "         END 客単価"
	xSql = xSql & "     , SUM(E2.売上) 売上"
	xSql = xSql & "     , 0 構成比"
	xSql = xSql & "     , SUM(E2.人件費)"
	xSql = xSql & "     , '' 対象日 "
	xSql = xSql & "     , 0 企業CD "
	xSql = xSql & " FROM"
	xSql = xSql & "     SVA_営業報告時間 E2 "
	xSql = xSql & " WHERE"
	xSql = xSql & "     E2.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "     AND E2.作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "     AND E2.企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "     AND E2.店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "		AND E2.時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & " GROUP BY"
	xSql = xSql & "     E2.時間帯ﾌﾗｸﾞ "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     企業CD DESC"
	xSql = xSql & "     ,時間帯ﾌﾗｸﾞ"
	Select Case apintReqSort
		Case 1 '客数順
			xSql = xSql & ", 客数 DESC"
		Case 2 '金額順
			xSql = xSql & ", 売上 DESC"
		Case 3 '時間順
	End Select
	xSql = xSql & "     , 対象日 DESC"

	'SQL実行
	xResult = cfMkArraySearchData(xSql,rMeisaiDataCnt,rMeisaiDataTbl,true)
	Select Case xResult
		Case SQL_NG
			Call asOutputLogTxt("afGetMeisaiData","crw.asp",xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			asErrorHTML()
			Exit Function
	End Select
	
	afGetMeisaiData = True

End Function

' Add -S- Rev 13.2.27
'************************************************************************
'*  関数名　: afGetMeisaiData_InOut
'*  機能概要: 明細表示用データ取得(IN/OUT別時間別売上一覧用)
'*  引数　　: rMeisaiDataTbl：結果が格納される配列
'*			: rMeisaiDataCnt：検索結果レコード数 
'*			: vJikantaiFlg	：時間帯フラグ 
'*  備考　　:
'*  更新履歴: Rev.13.2.27 新規作成 by 福岡
'************************************************************************
Function afGetMeisaiData_InOut(ByRef rMeisaiDataTbl,ByRef rMeisaiDataCnt,ByVal vJikantaiFlg)
	Dim xSql
	Dim xResult

	afGetMeisaiData_InOut = false

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     E.時間帯ﾌﾗｸﾞ"
	xSql = xSql & "     , E.時間名称"
	'IN
	xSql = xSql & "     , E.IN客数"
	xSql = xSql & "     , CASE E.IN日数 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.IN客数 / E.IN日数 "
	xSql = xSql & "         END IN平均客数"
	xSql = xSql & "     , CASE ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(IN客数) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間INOUT "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.IN客数 / ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(IN客数) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間INOUT "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         END IN客数構成比"
	xSql = xSql & "     , CASE E.IN客数 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.IN売上 / E.IN客数 "
	xSql = xSql & "         END IN客単価"
	xSql = xSql & "     , E.IN売上 IN金額"
	xSql = xSql & "     , CASE ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(IN売上) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間INOUT "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.IN売上 / ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(IN売上) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間INOUT "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         END IN構成比"
	'OUT
	xSql = xSql & "     , E.OUT客数"
	xSql = xSql & "     , CASE E.OUT日数 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.OUT客数 / E.OUT日数 "
	xSql = xSql & "         END OUT平均客数"
	xSql = xSql & "     , CASE ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(OUT客数) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間INOUT "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.OUT客数 / ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(OUT客数) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間INOUT "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         END OUT客数構成比"
	xSql = xSql & "     , CASE E.OUT客数 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.OUT売上 / E.OUT客数 "
	xSql = xSql & "         END OUT客単価"
	xSql = xSql & "     , E.OUT売上 OUT金額"
	xSql = xSql & "     , CASE ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(OUT売上) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間INOUT "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.OUT売上 / ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(OUT売上) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間INOUT "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         END OUT構成比"
	' TOTAL
	xSql = xSql & "     , E.TOTAL客数"
	xSql = xSql & "     , CASE E.TOTAL日数 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.TOTAL客数 / E.TOTAL日数 "
	xSql = xSql & "         END TOTAL平均客数"
	xSql = xSql & "     , CASE ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(TOTAL客数) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間INOUT "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.TOTAL客数 / ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(TOTAL客数) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間INOUT "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         END 客数構成比"
	xSql = xSql & "     , CASE E.TOTAL客数 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.TOTAL売上 / E.TOTAL客数 "
	xSql = xSql & "         END 客単価"
	xSql = xSql & "     , E.TOTAL売上 金額"
	xSql = xSql & "     , CASE ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(TOTAL売上) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間INOUT "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE E.TOTAL売上 / ( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "                 SUM(TOTAL売上) "
	xSql = xSql & "             FROM"
	xSql = xSql & "                 SVA_営業報告時間INOUT "
	xSql = xSql & "             WHERE"
	xSql = xSql & "					SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "					AND 作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "					AND 企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "					AND 店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "					AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & "         ) * 100 "
	xSql = xSql & "         END 構成比"
	xSql = xSql & "     , E.対象日 "
	xSql = xSql & "     , E.企業CD "
	xSql = xSql & " FROM"
	xSql = xSql & "     SVA_営業報告時間INOUT E WITH(NOLOCK) "
	xSql = xSql & " WHERE"
	xSql = xSql & "     E.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "     AND E.作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "     AND E.企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "     AND E.店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "		AND 時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & " UNION ALL "
	xSql = xSql & " SELECT"
	xSql = xSql & "     E2.時間帯ﾌﾗｸﾞ"
	xSql = xSql & "     , '合計' 時間名称"
	' IN
	xSql = xSql & "     , SUM(E2.IN客数) IN客数"
	xSql = xSql & "     , 0 IN平均客数"
	xSql = xSql & "     , 0 IN客数構成比"
	xSql = xSql & "     , CASE SUM(E2.IN客数) "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE SUM(E2.IN売上) / SUM(E2.IN客数) "
	xSql = xSql & "         END IN客単価"
	xSql = xSql & "     , SUM(E2.IN売上) IN売上"
	xSql = xSql & "     , 0 IN構成比"
	' OUT
	xSql = xSql & "     , SUM(E2.OUT客数) OUT客数"
	xSql = xSql & "     , 0 OUT平均客数"
	xSql = xSql & "     , 0 OUT客数構成比"
	xSql = xSql & "     , CASE SUM(E2.OUT客数) "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE SUM(E2.OUT売上) / SUM(E2.OUT客数) "
	xSql = xSql & "         END OUT客単価"
	xSql = xSql & "     , SUM(E2.OUT売上) OUT売上"
	xSql = xSql & "     , 0 OUT構成比"
	' TOTAL
	xSql = xSql & "     , SUM(E2.TOTAL客数) 客数"
	xSql = xSql & "     , 0 平均客数"
	xSql = xSql & "     , 0 客数構成比"
	xSql = xSql & "     , CASE SUM(E2.TOTAL客数) "
	xSql = xSql & "         WHEN 0 THEN 0 "
	xSql = xSql & "         ELSE SUM(E2.TOTAL売上) / SUM(E2.TOTAL客数) "
	xSql = xSql & "         END 客単価"
	xSql = xSql & "     , SUM(E2.TOTAL売上) 売上"
	xSql = xSql & "     , 0 構成比"
	xSql = xSql & "     , '' 対象日 "
	xSql = xSql & "     , 0 企業CD "
	xSql = xSql & " FROM"
	xSql = xSql & "     SVA_営業報告時間INOUT E2 WITH(NOLOCK) "
	xSql = xSql & " WHERE"
	xSql = xSql & "     E2.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "     AND E2.作成日時 = '" & Request("CreateDate") & "'"
	xSql = xSql & "     AND E2.企業CD = '" & Left(Request("TenpoCD"),8) & "'"
	xSql = xSql & "     AND E2.店舗CD = '" & Right(Request("TenpoCD"),5) & "'"
	xSql = xSql & "		AND E2.時間帯ﾌﾗｸﾞ = " & vJikantaiFlg
	xSql = xSql & " GROUP BY"
	xSql = xSql & "     E2.時間帯ﾌﾗｸﾞ "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     企業CD DESC"
	xSql = xSql & "     ,時間帯ﾌﾗｸﾞ"
	Select Case apintReqSort
		Case 1 '客数順
			xSql = xSql & ", TOTAL客数 DESC"
		Case 2 '金額順
			xSql = xSql & ", TOTAL売上 DESC"
		Case 3 '時間順
	End Select
	xSql = xSql & "     , 対象日 DESC"

	'SQL実行
	xResult = cfMkArraySearchData(xSql,rMeisaiDataCnt,rMeisaiDataTbl,true)
	Select Case xResult
		Case SQL_NG
			Call asOutputLogTxt("afGetMeisaiData_InOut","crw.asp",xSql,"")
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			asErrorHTML()
			Exit Function
	End Select
	
	afGetMeisaiData_InOut = True

End Function
' Add -E- Rev 13.2.27

'************************************************************************
'*  関数名		: afGetKigyouNM
'*  機能概要	: 企業名称を取得
'*  引数		: vKigyouCD：企業CD
'*  戻り値		: 企業名称
'*  備考		:
'*  更新履歴	: Rev.11.7.7 新規作成 by 田坂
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
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			asErrorHTML()
			Exit Function
	End Select

	afGetKigyouNM = xResult
	
End Function

'************************************************************************
'*  関数名		: afFormatNumber
'*  機能概要	: 数値をカンマ区切り、指定の少数桁で四捨五入にする
'*  引数		: vNumber：数値
'*				: vlngBeam：小数点以下桁数
'*  戻り値		: カンマ区切りの数値
'*  備考		:
'*  更新履歴	: Rev11.6.30 新規作成 by 田坂
'************************************************************************
Function afFormatNumber(ByVal vNumber,ByVal vlngBeam)
	if IsNull(vNumber) then
		afFormatNumber = vNumber
		exit function
	end if

	afFormatNumber = FormatNumber(vNumber,vlngBeam,-1,0,-1)
End Function

'************************************************************************
'*  関数名　: afGetAllDataCount
'*  機能概要: データ数取得
'*	引数　　: vReqOutputType : 出力種類(0:時間別売上一覧 1:IN/OUT別時間別売上一覧)
'*  　　　　: rMeisaiDataCnt：検索結果レコード数 
'*  備考　　:
'*  更新履歴: Rev.11.8.20 新規作成 by 田坂
'*  更新履歴: Rev.13.2.27 新規作成 by 福岡
'************************************************************************
' Upd -S- Rev 13.2.27
'Function afGetAllDataCount(ByRef rMeisaiDataCnt)
Function afGetAllDataCount(ByVal vReqOutputType, ByRef rMeisaiDataCnt)
' Upd -E- Rev 13.2.27
	Dim xSql
	Dim xResult
	Dim xMeisaiDataCnt
	Dim xMeisaiDataTbl()
' Add -S- Rev 13.2.27
	Dim xCntTableNm
' Add -E- Rev 13.2.27

' Add -S- Rev 13.2.27
	'出力種類(0:時間別売上一覧)の場合
	If vReqOutputType = P_CON_OTYPE_NORMAL Then
		xCntTableNm = "SVA_営業報告時間"
	'出力種類(1:IN/OUT別時間別売上一覧)の場合
	Else
		xCntTableNm = "SVA_営業報告時間INOUT"
	End If
' Add -E- Rev 13.2.27

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     COUNT('X') "
	xSql = xSql & " FROM"
' Upd -S- Rev 13.2.27
'	xSql = xSql & "     SVA_営業報告時間 S "
	xSql = xSql & "     " & xCntTableNm & " S "
' Upd -E- Rev 13.2.27
	xSql = xSql & " WHERE"
	xSql = xSql & "     S.SESSIONID = '" & Session.SessionID & "'"
	Select Case Cint(Request("processing"))
    Case P_CON_PHASE_SEARCH
		xSql = xSql & "     AND S.作成日時 = '" & apstrSysDate & "'"
    Case Else
		xSql = xSql & "     AND S.作成日時 = '" & Request("CreateDate") & "'"
	End Select

	'SQL実行
	xResult = cfMkArraySearchData(xSql,xMeisaiDataCnt,xMeisaiDataTbl,true)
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

Function IIf(i,j,k)
	If i Then IIf = j Else IIf = k
End Function

'************************************************************************
'*  関数名　　: afCheckUriageKihonMaster() 
'*  機能概要　: 売上基本マスタの存在チェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev11.9.5 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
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
' Upd -S- Rev 13.2.27
'	Case P_CON_PROGRAM_ID_HONBU
	Case P_CON_PROGRAM_ID_HONBU, P_CON_PROGRAM_ID_HONBU_TORA
' Upd -E- Rev 13.2.27
		xSql = xSql & "             MT_店舗選択表示 MT"
	Case P_CON_PROGRAM_ID_SEE
		xSql = xSql & "             MT_店舗選択表示_See MT"
	Case P_CON_PROGRAM_ID_SOR
		xSql = xSql & "             MT_店舗選択表示_Sor MT"
' Upd -S- Rev 13.2.27
'	Case P_CON_PROGRAM_ID_SVR
	Case P_CON_PROGRAM_ID_SVR, P_CON_PROGRAM_ID_SVR_TORA
' Upd -E- Rev 13.2.27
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
