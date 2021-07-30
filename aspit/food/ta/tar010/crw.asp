<!-- crw.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	
<!--#INCLUDE FILE="../../common_t/fcTenpoSelect/fcTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->

<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="js_common.asp"-->
<!--#INCLUDE FILE="meisai.asp"-->

<%
'************************************************************************
'*	ファイル名  : crw.asp
'*  機能概要    : 検索結果を表示
'*  備考        :
'*  更新履歴    : 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'*              : Rev 12.1.31 NEC/日幸商事(No337)対応 by 高木
'*              : Rev 13.2.15 レスポンス改善 by 神田
'*              : Rev 13.9.3  合計は端数値引が加味されていたバグ対応 by 土井
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*              : Rev 16.6.21  売上ポータルのカレンダー内リンクから遷移かつ店舗ログイン時、内部的エラーになる不具合を修正 by 田坂
'*              : Rev 17.8.28  No.17_041 SVA_売上日報のINSERTにおけるタイムアウト改善 by 松尾
'*              : Rev 17.10.20 【保守対応】店舗ログイン時の内部エラー対応（help-1402） by 力久
'*              : Rev 19.8.2   No.19_019 売上日報支払内訳の名称の不具合の件 by tamura
'*              : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'*　            : Rev 21.6.14   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
'hidPhase = 0：検索実行
'hidPhase = 1：プレビュー
'hidPhase = 2：次のデータ
'hidPhase = 3：前のデータ
'hidPhase = 4：店舗セレクト変更時
'hidPhase = 5：全店舗PDF出力
'hidPhase = 6：データ出力、表示店舗PDF出力
'hidPhase = 7：画面遷移時検索実行
%>

<%

'文字コード設定	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
	
'◆ 変数宣言 ◆
Dim apstrNow				'登録日時
Dim apstrSystemDate			'ﾌﾟﾚﾋﾞｭｰ押下時間
Dim apFcOwnerKigyoCd		'ﾛｸﾞｲﾝ企業CD(FCｵｰﾅｰ企業)
Dim apFcOwnerKigyoNm		'ﾛｸﾞｲﾝ企業名(FCｵｰﾅｰ企業)
Dim apstrSelKigyoCd			'選択企業コード
Dim aplngSelKigyoCd			'検索対象企業CD
Dim apstrSelKigyoNm			'選択企業名称
Dim apintHasuuKbn			'端数値引区分(0:オフ,1:オン)
Dim apintBunsekiKingaku		'分析金額(0:純利売上,1:総売上)
Dim agintJyoken				'引継検索条件【1:年度 2:月度 3:日】
Dim apintTenpoKbn           '店舗区分 (0:店舗, 1:本部)
Dim agintKikan				'引継検索条件【0:単日指定 1:範囲指定
Dim apintUriage				'売上金額

Dim apstrTenpoData			'選択店舗データ
Dim agstrMeisaiTenpo		'選択店舗CD
Dim agstrMeisaiData			'選択店舗CD(カンマ区切り)
Dim agintTenpoCnt			'選択店舗件数
Dim apstrSelKigyoTenpoTxt	'選択店舗CD(カンマ区切り)
Dim apstrTenpoID			'引継店舗ID
Dim apstrSelTenpoName		'選択店舗名称(カンマ区切り)
Dim apstrSelTenpoTxt
Dim apintGokeiFlg			'総合計フラグ
Dim agintRuikeiFlg			'累計表示フラグ
Dim agintUrikbnFlg			'売上区分マスタの支払項目判定フラグ(0:データなし,1:企業1本,2:店舗設定あり)

Dim agintYearF				'対象年FROM
Dim agintMonthF				'対象月FROM
Dim agintDateF				'対象日FROM
Dim agintYearT				'対象年TO
Dim agintMonthT				'対象月TO
Dim agintDateT				'対象日TO
Dim agstrDateF				'明細対象期間FROM
Dim agstrDateT				'明細対象期間TO
Dim agstrRuikeiDateF		'累計対象期間FROM
Dim agstrRuikeiDateT		'累計対象期間TO
Dim apstrDateF_F			'明細対象期間FROM(日付)
Dim apstrDateF_T			'明細対象期間FROM_To(日付)
Dim apstrDateT_F			'明細対象期間TO_From(日付)
Dim apstrDateT_T			'明細対象期間TO(日付)
Dim agstrarrtHeader			'対象期間ヘッダ配列（企業CDキー）
Dim apintScreenId			'ユーザ分類
Dim agstrKessanD			'決算日
Dim agstrKessanM			'決算月
Dim agintGetudoFlg			'月度フラグ
Dim agintNendoFlg			'年度フラグ
Dim apintMeisaiCnt			'明細表示用カウント
Dim apstrMasterStartDate	'閉店店舗開始期間
Dim agintReducedtaxrateItemOutputFlg	'軽減税率表示ﾌﾗｸﾞ
Dim apstrReducedtaxrateStartDate	    '軽減税率開始日
Dim apintReducedtaxrateCommentFlg	    '軽減税率注釈ﾌﾗｸﾞ

Dim agstrHeader				'対象期間ヘッダ
Dim agstrTaishoF
Dim agstrTaishoT
Dim apstrSelTenpoArr()

Dim aglngMeisaiHyouji		' 明細表示(1: チケット優先 2:クレジット優先)

Dim apstrUriagebiF			'対象日付FROM
Dim apstrUriagebiT			'対象日付TO
Dim apstrRuikeibiF			'累計日付FROM
Dim apstrRuikeibiT			'累計日付TO

Dim agstrSql				'SQL文
Dim agstrSql2				'SQL文
Dim xErrMsg

Dim apstrMeisaiInitialTenpoCd


	'メイン
	Call asMakeMain
%>

<%
Sub asMakeMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*            : Rev 17.8.28  No.17_041 SVA_売上日報のINSERTにおけるタイムアウト改善 by 松尾
'*            : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'*            : Rev 21.6.14   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
	Dim apintRecCont		'ｶｳﾝﾄ
	Dim xSql				'SQL
	Dim xResult				'検索結果
	Dim xCnt				'検索結果件数
	Dim xTaisyoKigyo()		'対象企業(FCｻﾞｰ)
	Dim xIdx				'ｲﾝﾃﾞｯｸｽ
	Dim xIdy				'ｲﾝﾃﾞｯｸｽ
	Dim xStatus				'ｽﾃｰﾀｽ表示回数(ｶｳﾝﾄﾀﾞｳﾝ)
	Dim xDataFlg			'ﾃﾞｰﾀ有無ﾌﾗｸﾞ
    Dim xResultCode
    Dim xTargetDateForm
    Dim xTargetDateTo

    'セッションチェック
	If Not(cfValidateSessionConnection) Then
		Exit Sub
	End If

	'DB接続
	If  Not cfConnectDatabase() Then
		Call csOutputLogTxt(Err.Number, "asMain: " & Err.Description, "Error", Session("PROCID"))
		Call asEditError(SQL_NG)
		Exit Sub
	End If
	apstrSystemDate  = cfSetDatetime()	'ｼｽﾃﾑ日付	

	'操作監視履歴(検索開始)
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSystemDate)
	End If

	'◆ 引継データセット ◆
	'日付セット
	If Request("hidPhase") = "0" OR Request("hidPhase") = "1" Or Request("hidPhase") = "7" Then	
		apstrNow=Format(now(),"yyyy/mm/dd") & " " & Format(now(),"hh:nn:ss")
	else
		apstrNow=Request("hidNow")
	end if
			
	'画面識別ID
	apintScreenId = Right(SESSION("PROCID"),1)
	If IsNull(apintScreenId) Or apintScreenId = "" Then
		apintScreenId = 0
	End If

	'企業CD
'	If Request("selKigyoList") = "" Then
	If Cstr(apintScreenId) = "0" Then
		'通常版
		apstrSelKigyoCd  = Session("Wk_ComCd")
		apFcOwnerKigyoCd = ""
		apFcOwnerKigyoNm = ""
	Else
		If Cstr(apintScreenId) = "3" Then
			apstrSelKigyoCd  = Request("selKigyoList")
			apFcOwnerKigyoCd = ""
			apFcOwnerKigyoNm = ""
		Else
			'ジー機能
			apstrSelKigyoCd	 = Request("selKigyoList")	
			apFcOwnerKigyoCd = Session("Wk_ComCd")			'FCジー企業CD
			apFcOwnerKigyoNm = Session("WK_ComName")		'FCジー企業名
		End If
	End If
	
	apstrTenpoData = Request("selTenpoList")						'引継選択店舗CD
	agintYearF     = Request("selHizuke_StartY")					'FROM年
	agintMonthF    = Right("00" & Request("selHizuke_StartM"),2)	'FROM月
	agintDateF     = Right("00" & Request("selHizuke_StartD"),2)	'FROM日
	agintYearT     = Request("selHizuke_EndY")						'TO年
	agintMonthT    = Right("00" & Request("selHizuke_EndM"),2)		'TO月
	agintDateT     = Right("00" & Request("selHizuke_EndD"),2)		'TO日
	apstrMasterStartDate = Request("hidMasterStartDate")
	agintReducedtaxrateItemOutputFlg = Request("reducedtaxrateItemOutputFlg")
        			
	'企業CD
	If InStr(Request("selKigyoList"), "-99") > 0 Or Request("selKigyoList") = "" Then
		'選択無しが含まれている場合(ｼﾞｰ・ｻﾞｰのみ)
		apintKigyoCd = "0"
	Else
		apintKigyoCd = Clng(Request("selKigyoList"))
	End If
      
	agintJyoken         = Request("rdoJyoken")			'引継検索条件【1:年度 2:月度 3:日】
	apintTenpoKbn       = Request("hidTenpoKbn")		'店舗区分
	apstrSelTenpoTxt    = Request("selTenpo")			'選択店舗CD 
	apstrTenpoID        = Request("selTenpo")			'選択店舗ID
 	apstrTenpoIDMeisai  = Request("hidMeisaiselTenpo")	'明細選択店舗ID
	apintSort           = Request("selSort")			'ｿｰﾄ順
	apintBunsekiKingaku = Request("hidBunsekiKingaku")	'分析金額
	apstrDateTime       = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")	'現在日時
	apintGokeiFlg       = Request("hidShuturyoku")		'合計フラグ設定
	aglngMeisaiHyouji   = Request("hidMeisaijun")		'明細表示(1: チケット優先 2:クレジット優先)
    agintKikan          = Request("rdoKikan")			'引継検索条件【1:単日指定 2:範囲指定】
	apintUriage         = Request("Uriage")

	If Request("hidPhase") <> "6" Then	
	'変数初期化
	xDataFlg = false	
	apstrDateF_F = ""
	apstrDateT_T = ""

    'ワークテーブルのデータ削除
    If Request("hidPhase") = "0" Or Request("hidPhase") = "1" Then	
        If Not (afDelWork_UriageNipo ())Then
            Exit Sub
        End If
        If Not (afDelWork_UriageNipoTicket()) Then
            Exit Sub
        End If
    End If

	'◆ メイン処理 ◆
		'表示対象企業取得(企業単位)
		xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,IsNull(端数値引区分,0),IsNull(分析金額,0)"
		xSql = xSql & "  FROM M_企業"
		xSql = xSql & " LEFT JOIN M_売上基本"
		xSql = xSql & " ON M_企業.企業CD=M_売上基本.企業CD"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_店舗"
		xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
		'店舗絞込み
		xSql = xSql & " INNER JOIN ("
		xSql = xSql &   cfGetSelectedTenpoSubQuery(apintScreenId, Session("Wk_ComCD"), Session("LogonId"), 0, "", apstrselKigyoCd, apstrTenpoID)
		xSql = xSql & " ) WK_選択店舗 "
		xSql = xSql & " ON "
		xSql = xSql & "     M_店舗.企業CD = WK_選択店舗.企業CD "
		xSql = xSql & " AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,端数値引区分,分析金額"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       M_企業.企業CD"
		
		'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xTaisyoKigyo, "asMain(crw.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE, SQL_DATA_DEL
			'データ無し処理
			Call cfCloseDatabase
			Call asEditError(SQL_DATA_NONE)
			Exit Sub
        Case Else
            'SQL_NG
			Call cfCloseDatabase
			Call asEditError(4)
			Exit Sub
        End Select

		'取得した企業分繰り返す
		For xIdx = 0 To (xCnt - 1)
			'企業データを変数にセット
			agstrKessanD    = CLng(xTaisyoKigyo(1,xIdx))	'決算日
			agstrKessanM    = CLng(xTaisyoKigyo(2,xIdx))	'決算月
			agintGetudoFlg  = CLng(xTaisyoKigyo(3,xIdx))	'月度ﾌﾗｸﾞ
			agintNendoFlg   = CLng(xTaisyoKigyo(4,xIdx))	'年度ﾌﾗｸﾞ
			aplngSelKigyoCd = xTaisyoKigyo(0,xIdx)			'企業CD
			apstrSelKigyoNm = xTaisyoKigyo(5,xIdx)			'企業名称
			apintHasuuKbn   = CLng(xTaisyoKigyo(6,xIdx))	'端数値引区分(0:オフ,1:オン)
            apintBunsekiKingaku   = CLng(xTaisyoKigyo(7,xIdx))'分析金額(0:純利売上,1:総売上)
			'選択店舗データを取得 & 存在チェック
			If CLng(apintTenpoKbn) = 1 Then
				'本部ﾛｸﾞｲﾝの場合
				apstrSelTenpoTxt	= Request("selTenpo")	'選択店舗CD 
	    			'店舗が選択された場合、店舗CDを取得　※Request("selTenpo")は表示順のため
		    		If afGetTenpoCd() = False Then
						Call asEditError(2)
		     			Exit Sub
					End If
			Else
				'店舗ﾛｸﾞｲﾝの場合
				apstrSelTenpoTxt	= Request("hidTenpoCd")	'店舗CD
			End If
	    
			'対象日付・累積日付を取得
			Call afGetHiduke()

			If Request("hidPhase") = "0" OR Request("hidPhase") = "1" Or Request("hidPhase") = "7" Then

				'SQL文作成：ワークデータ作成
				Call asMakeSQL(apstrNow)

				'SQL実行
				xCnt = 0
				objConn.commandtimeout = 120
				Server.ScriptTimeout = 120

                xResultCode = cfExecuteSql_CPT(agstrSql, Nothing, xCnt, "asMain(crw.asp)", SESSION("PROCID"), False)
                If agintRuikeiFlg = 1 Then
                    xResultCode = cfExecuteSql_CPT(agstrSql2, Nothing, xCnt, "asMain(crw.asp)", SESSION("PROCID"), False)
                End If
                Select Case xResultCode
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
					Call asEditError(5)
					Call cfCloseDatabase
					Exit Sub
                End Select

				If xCnt > 0 Then
					'ﾃﾞｰﾀ有り
					xDataFlg = True

					'予算・実働データを登録
					If Not (afUpdateYosanJitudou(apstrNow)) Then
						Call asEditError(5)
						Call cfCloseDatabase()
						Exit Sub
					End If

					'ワークデータ更新：支払項目1・2算出
					If not(afUpdWK(apstrNow)) Then
						Call asEditError(5)
						Call cfCloseDatabase()
						Exit Sub
					End If
				End If
			End If
		Next

		If Request("hidPhase") = "0" Or Request("hidPhase") = "1" Or Request("hidPhase") = "7" Then
			'データ存在チェック
			If Not(xDataFlg) Then
				IF Cstr(apintScreenId) = "0" And agintJyoken <> "1" Then
					'データ無し
					asDisplayMsg(SQL_DATA_NONE_MOVE)
					Exit Sub
				Else			 
					Call asEditError(SQL_DATA_NONE)
					Call cfCloseDatabase
					Exit Sub
				End If
			End If
	
			'SQL文実行：総合計データ作成
			If CStr(apintGokeiFlg)="1" Or CStr(apintGokeiFlg)="2" Then
				If Not(afTotalSQL(apstrNow)) Then
					Call asEditError(5)
					Call cfCloseDatabase
					Exit Sub
				End If
			End If

			'チケット売上反映
			If Not(afUpdTikectCredit(apstrNow)) Then
				Call asEditError(8)
				Call cfCloseDatabase
				Exit Sub
			End If

			'帳票出力用項目の更新
			If Not(afUpdWK5()) Then
				Call asEditError(5)
				Call cfCloseDatabase
				Exit Sub
			End If
		End If
	End If

	If afReportHTML() = False Then
		If Request("hidPhase") = "0" Then
			Call asEditError(6)
			Exit Sub
		End If
	End If
	
	'DB切断
	Call cfCloseDatabase

End Sub
%>
<%
Function afGetReducedtaxrateStartDate()
'************************************************************************
'*  関数名　　: Function afGetReducedtaxrateStartDate
'*  版数　　　: 001
'*  機能概要　: 軽減税率開始日を取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: Rev 19.8.29 新規作成 by 白水
'************************************************************************
Dim xSql
Dim xResultCode

	afGetReducedtaxrateStartDate = False

	xSql = ""
	xSql = xSql & "SELECT 軽減税率開始日 "
	xSql = xSql & "FROM  M_ｺﾝﾄﾛｰﾙ "
	xSql = xSql & "WHERE ID = 1 "

	'店舗CDﾃﾞｰﾀ取得
    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, apstrReducedtaxrateStartDate, "afGetReducedtaxrateStartDate(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select
        
	afGetReducedtaxrateStartDate = True

End Function
%>
<%
Function afGetTenpoCd()
'************************************************************************
'*  関数名　　: Function afGetTenpoCd
'*  版数　　　: 001
'*  機能概要　: 引継店舗CDを取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xTenpoCd
Dim xTenpoName
Dim xKigyoTenpo
Dim xIdx
Dim xResultCode

	afGetTenpoCd = False

	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintScreenId, Session("wk_ComCd"), Session("LOGONID"), 0,"", apstrSelKigyoCd, apstrSelTenpoTxt)
	xSql = xSql & "       ) WK_選択店舗"

	'店舗CDﾃﾞｰﾀ取得
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, apstrSelTenpoArr, "afGetTenpoCd(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	'店舗CDのｶﾝﾏ区切り編集
	xTenpoCd = ""
	xKigyoTenpo = ""
	
	For xIdx = 0 To Ubound(apstrSelTenpoArr,2)
		If xIdx = 0 Then
			xTenpoCd    = xTenpoCd & Trim(apstrSelTenpoArr(1,xIdx))
'			xTenpoName    = xTenpoName & Trim(apstrSelTenpoArr(2,xIdx))
			xKigyoTenpo = xKigyoTenpo & Right("00000000" & Trim(apstrSelTenpoArr(0,xIdx)),8) & Right("0000" & Trim(apstrSelTenpoArr(1,xIdx)),4)
		Else
			xTenpoCd    = xTenpoCd & "," & Trim(apstrSelTenpoArr(1,xIdx))
			xKigyoTenpo = xKigyoTenpo & "," & Right("00000000" & Trim(apstrSelTenpoArr(0,xIdx)),8) & Right("0000" & Trim(apstrSelTenpoArr(1,xIdx)),4)
'			xTenpoName  = xTenpoName & "," & Trim(apstrSelTenpoArr(2,xIdx))
		End If
	Next
	
	apstrSelTenpoTxt      = xTenpoCd	'店舗CD (ｶﾝﾏ区切り)
	apstrSelKigyoTenpoTxt = xKigyoTenpo	'企業CD + 店舗CD (ｶﾝﾏ区切り)
    apstrSelTenpoName     = xTenpoName  '店舗名称
        
	afGetTenpoCd = True

End Function
%>
<%
function afGetMeisai()
'************************************************************************
'*  関数名　　: function afGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 選択店舗データを取得 & 存在チェック
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　: 
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'************************************************************************
	
Dim apstrTemp			'検索結果格納変数
Dim apintTenpoData		'選択店舗データ
Dim agstrTenpoData		'選択店舗データ(配列)
	
Dim apstrNM				'日別 OR 月別
Dim apstrFileNM			'存在チェック用ファイル名
Dim apstrSql			'存在チェック用SQL
Dim apstrFieldNM		'存在チェック用フィールド名
Dim aplngTenpoCd		'存在チェック用店舗CD
	
Dim apintIndex			'ループカウンタ
Dim apintCnt			'ループカウンタ
Dim apintIdx			'ループカウンタ
Dim apintKaisi			'開始文字位置
Dim apintStart			'開始文字位置
Dim apintFlg			'データなしフラグ
Dim apblnFlgTenpoNoSel	'店舗選択無しフラグ
	
	'◆ 戻り値セット ◆
	afGetMeisai = false
	
	'◆ 選択店舗データを取得 ◆
	apintTenpoData	= Replace(Request("selTenpoList")," ","")
	agstrTenpoData  = Split(cstr(apintTenpoData),",",-1,1)
		
	'◆ 戻り値セット ◆
	afGetMeisai = true

end function
%>
<%
sub afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付を取得
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
	
Dim xKessanM				'決算月

Dim apstrChkFrom				'月度（年度）チェック用日付FROM
Dim apstrChkTo					'月度（年度）チェック用日付TO

Dim xDateF_F				'明細対象期間FROM(日付)
Dim xDateF_T				'明細対象期間FROM_To(日付)
Dim xDateT_F				'明細対象期間TO_From(日付)
Dim xDateT_T				'明細対象期間TO(日付)

Dim apintF
Dim apintT
	
	'◇ 対象期間を設定する ◇
	select case agintJyoken
	'----- 年度指定 -----
	case 1
		'①明細対象期間FROM
		agstrDateF = agintYearF
		call csChangeNendo(agstrDateF,CLng(agstrKessanM),CLng(agstrKessanD), _
							CLng(agintNendoFlg),CLng(agintGetudoFlg),xDateF_F,xDateF_T)
		'②明細対象期間TO
		agstrDateT = agintYearT
		call csChangeNendo(agstrDateT,CLng(agstrKessanM),CLng(agstrKessanD), _
							CLng(agintNendoFlg),CLng(agintGetudoFlg),xDateT_F,xDateT_T)
		'対象期間ヘッダ
		If Left(agstrDateF, 4) <> Left(agstrDateT, 4) Then
			agstrHeader = Left(agstrDateF,4) & "年度" & " ～ " & Left(agstrDateT,4) & "年度　　"
		Else
			agstrHeader = Left(agstrDateF, 4) & "年度　　"
		End If
		agstrHeader = agstrHeader & Left(xDateF_F,4) & "年" & Mid(xDateF_F,6,2) & "月"
		agstrHeader = agstrHeader & Right(xDateF_F,2) & "日" & " ～ "
		agstrHeader = agstrHeader & Left(xDateT_T,4) & "年" & Mid(xDateT_T,6,2) & "月"
		agstrHeader = agstrHeader & Right(xDateT_T,2) & "日"
		'累計表示無し
		agintRuikeiFlg = 0

	'----- 月度指定 ------
	case 2
		'①明細対象期間FROM
		agstrDateF = agintYearF & "/" & agintMonthF
		call csGetGetudoDate(agstrDateF,CLng(agstrKessanD),CLng(agintGetudoFlg), _
								xDateF_F,xDateF_T)
		'②明細対象期間TO
		agstrDateT = agintYearT & "/" & agintMonthT
		call csGetGetudoDate(agstrDateT,CLng(agstrKessanD),CLng(agintGetudoFlg), _
								xDateT_F,xDateT_T)

		xKessanM = CLng(agstrKessanM) + 1
		if (xKessanM = 13) then
			xKessanM  = "01"
		else
			xKessanM = right("00" & xKessanM,2)
		end if
		
		'年度チェック
		if (cfGetNendo(agstrDateF,CLng(agstrKessanM),CLng(agintNendoFlg)) = _
				cfGetNendo(agstrDateT,CLng(agstrKessanM),CLng(agintNendoFlg))) then
			'＜累計表示あり＞
			agintRuikeiFlg = 1
		else
			'＜累計表示無し＞
			agintRuikeiFlg = 0
		end if

		'③累計対象日FROM
		if (xKessanM <= agintMonthF) then
			agstrRuikeiDateF = agintYearF & "/" & xKessanM
		else
			agstrRuikeiDateF = agintYearF - 1 & "/" & xKessanM
		end if
        
		'④累計対象日TO
		agstrRuikeiDateT = agintYearT & "/" & agintMonthT

		'年をまたぐとき	2001/11/01		  
		'対象期間ヘッダ
		If (Left(agstrDateF, 7) <> Left(agstrDateT, 7)) Then
			agstrHeader = Left(agstrDateF,4) & "年" & Mid(agstrDateF,6,2) & "月度" & " ～ " 
			agstrHeader = agstrHeader & Left(agstrDateT,4) & "年" & Mid(agstrDateT,6,2) & "月度"
		Else
			agstrHeader = Left(agstrDateF,4) & "年" & Mid(agstrDateF,6,2) & "月度"
		End If
		agstrHeader = agstrHeader & "　　" & Left(xDateF_F,4) & "年" & Mid(xDateF_F,6,2) & "月"
		agstrHeader = agstrHeader & Right(xDateF_F,2) & "日" & " ～ "
		agstrHeader = agstrHeader & Left(xDateT_T,4) & "年" & Mid(xDateT_T,6,2) & "月"
		agstrHeader = agstrHeader & Right(xDateT_T,2) & "日"

	'----- 日指定 -----
	case 3
		'①明細対象期間FROM
		agstrDateF = agintYearF & "/" & agintMonthF & "/" & agintDateF
		
		'②明細対象期間TO
		agstrDateT = agintYearT & "/" & agintMonthT & "/" & agintDateT

		apstrChkFrom = cfChangeNengetudo(agstrDateF,CLng(agstrKessanM), _
							CLng(agstrKessanD),CLng(agintNendoFlg),CLng(agintGetudoFlg))
		apstrChkTo = cfChangeNengetudo(agstrDateT,CLng(agstrKessanM), _
							CLng(agstrKessanD),CLng(agintNendoFlg),CLng(agintGetudoFlg))
		
		if (apstrChkFrom = apstrChkTo) then
			'＜累計表示あり＞
			agintRuikeiFlg = 1
		else
			'＜累計表示なし＞
			agintRuikeiFlg = 0
		end if
		
		'③累計対象日FROM
		if (agstrKessanD = 99) then
			agstrRuikeiDateF = left(agstrDateF,8) & "01"
		else
			if (right(agstrDateF,2) > right("00" & agstrKessanD,2)) then
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & agstrKessanD,2)
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & datepart("d",dateadd("d",1,agstrRuikeiDateF)),2)
			else
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & agstrKessanD,2)
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & datepart("d",dateadd("d",1,agstrRuikeiDateF)),2)
				agstrRuikeiDateF = datepart("yyyy",dateadd("m",-1,agstrRuikeiDateF)) & "/" & right("00" & datepart("m",dateadd("m",-1,agstrRuikeiDateF)),2) & "/" & right(agstrRuikeiDateF,2)
			end if
		end if
		
		'④累計対象日TO
		agstrRuikeiDateT = agintYearT & "/" & agintMonthT & "/" & agintDateT

		'対象期間ヘッダ
		'FROM～TOが同じ日は、天候も表示する
		if agstrDateF = agstrDateT then
			agstrHeader = Left(agstrDateF,4) & "年" & _
						  Mid(agstrDateF,6,2) & "月" & _
						  Right(agstrDateF,2) & "日" & _
						  " " & _
						  afGetWeekDay(agstrDateF)
		else
			agstrHeader = Left(agstrDateF,4) & "年" & _
						  Mid(agstrDateF,6,2) & "月" & _
						  Right(agstrDateF,2) & "日" & _
						  " ～ " & _
						  Left(agstrDateT,4) & "年" & _
						  Mid(agstrDateT,6,2) & "月" & _
						  Right(agstrDateT,2) & "日"
		end if
	end select

	apstrDateF_F = xDateF_F
	apstrDateF_T = xDateF_T
	apstrDateT_F = xDateT_F
	apstrDateT_T = xDateT_T
	If agstrarrtHeader = "" Then
		agstrarrtHeader = aplngSelKigyoCd & "," & agstrHeader
	Else
		agstrarrtHeader = agstrarrtHeader & "|" & aplngSelKigyoCd & "," & agstrHeader
	End If

    '軽減税率注釈ﾌﾗｸﾞの初期化
    apintReducedtaxrateCommentFlg = 0
    '軽減税率開始日を取得
    If Not afGetReducedtaxrateStartDate() Then Exit Sub

    If agintJyoken = 3 Then
        xTargetDateForm = agstrDateF
        xTargetDateTo   = agstrDateT
    Else
        xTargetDateForm = apstrDateF_F
        xTargetDateTo   = apstrDateT_T
    End If

    '軽減税率注釈ﾌﾗｸﾞの設定
    '軽減税率表示のチェックがONの時かつ対象日が軽減税率開始日をまたぐ場合のみ表示
    If agintReducedtaxrateItemOutputFlg = 1 And (apstrReducedtaxrateStartDate > xTargetDateForm And  apstrReducedtaxrateStartDate <= xTargetDateTo) Then
        apintReducedtaxrateCommentFlg = 1
    End If
    
end sub
%>

<%
Sub asMakeSQL(pNow)
'************************************************************************
'*  関数名　　: Sub asMakeSQL(pNow) 
'*  版数　　　: 001
'*  機能概要　: SQL文作成
'*  引数　　　: pNow : 作成日付
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*  更新履歴　: Rev 13.2.15 レスポンス改善のため、予算・実働をUPDATE処理に移動 by 神田
'*  更新履歴　: Rev 13.9.3  合計は端数値引が加味されていたバグ対応 by 土井
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*            : Rev 17.8.28  No.17_041 SVA_売上日報のINSERTにおけるタイムアウト改善 by 松尾
'*            : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'*            : Rev 21.6.14   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
'◆ 変数宣言 ◆
Dim apstrUriageF		'売上ファイル
Dim apstrUriageF2		'売上ファイル
Dim apstrUriageMF		'売上支払明細ファイル
Dim apstrUriageMF2		'売上支払明細ファイル
Dim apstrUriageF_Sub	'売上ファイル
Dim apstrUriageF2_Sub	'売上ファイル
Dim apstrUriageMF_Sub	'売上支払明細ファイル
Dim apstrUriageMF2_Sub	'売上支払明細ファイル
Dim apstrUriNM			'売上ファイル・売上予算ファイルのフィールド名

Dim apstrWhereDateU		'SQL文の日付部分（売上F）
Dim apstrWhereDateRU	'SQL文の累計日付部分（売上F）

Dim apstrSQL1
Dim apstrSQL2
Dim apstrSQL3

Dim xTenpoMSQL			'絞込み店舗マスタSQL

	'◆ 使用するファイル名・フィールド名・対象日付・累計日付を取得 ◆
	Select Case agintJyoken
	Case 1
	'年指定の場合
		apstrUriageF  = "A_月別売上F"
        apstrUriageF2 = "A_月別売上F2"
		apstrUriageMF = "A_月別売上支払明細F"
		apstrUriageMF2 = "A_月別売上支払明細F2"
		apstrUriageF_Sub  = cfGetJissekiDataSubQuery("A_月別売上F", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
        apstrUriageF2_Sub  = cfGetJissekiDataSubQuery("A_月別売上F2", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
		apstrUriageMF_Sub = cfGetJissekiDataSubQuery("A_月別売上支払明細F", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
		apstrUriageMF2_Sub = cfGetJissekiDataSubQuery("A_月別売上支払明細F2", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
		apstrUriNM     = "売上年度"
		apstrUriagebiF = agstrDateF
		apstrUriagebiT = agstrDateT
		apstrRuikeibiF = agstrDateF
		apstrRuikeibiT = agstrDateT

		apstrSQL1 = "NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL"
		apstrSQL2 = ""
		apstrSQL3 = "NULL,NULL,NULL,NULL"
	Case 2
	'月指定の場合
		apstrUriageF  = "A_月別売上F"
        apstrUriageF2 = "A_月別売上F2"
		apstrUriageMF = "A_月別売上支払明細F"
		apstrUriageMF2 = "A_月別売上支払明細F2"
		apstrUriageF_Sub  = cfGetJissekiDataSubQuery("A_月別売上F", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
        apstrUriageF2_Sub  = cfGetJissekiDataSubQuery("A_月別売上F2", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
		apstrUriageMF_Sub = cfGetJissekiDataSubQuery("A_月別売上支払明細F", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
		apstrUriageMF2_Sub = cfGetJissekiDataSubQuery("A_月別売上支払明細F2", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
		apstrUriNM     = "売上年月"
		apstrUriagebiF = agstrDateF
		apstrUriagebiT = agstrDateT
		apstrRuikeibiF = agstrRuikeiDateF
		apstrRuikeibiT = agstrRuikeiDateT

		apstrSQL1 = "NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL"
		apstrSQL2 = ""
		apstrSQL3 = "NULL,NULL,NULL,NULL"
	Case 3
	'日指定の場合
		apstrUriageF  = "A_日別売上F"
        apstrUriageF2 = "A_日別売上F2"
		apstrUriageMF = "A_日別売上支払明細F"
		apstrUriageMF2 = "A_日別売上支払明細F2"
		apstrUriageF_Sub  = cfGetJissekiDataSubQuery("A_日別売上F", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"),"", False)
        apstrUriageF2_Sub  = cfGetJissekiDataSubQuery("A_日別売上F2", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"),"", False)
		apstrUriageMF_Sub = cfGetJissekiDataSubQuery("A_日別売上支払明細F", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False) 
		apstrUriageMF2_Sub = cfGetJissekiDataSubQuery("A_日別売上支払明細F2", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False) 
		apstrUriNM     = "売上日"
		apstrUriagebiF = agstrDateF
		apstrUriagebiT = agstrDateT
		apstrRuikeibiF = agstrRuikeiDateF
		apstrRuikeibiT = agstrRuikeiDateT

		apstrSQL1 = ""
		apstrSQL1 = apstrSQL1 & "   WA_売上F.仕入準備金 "
		apstrSQL1 = apstrSQL1 & " , WA_売上F.仕入金 "
		apstrSQL1 = apstrSQL1 & " , WA_売上F.繰越準備金 "
		apstrSQL1 = apstrSQL1 & " , WA_売上F.入金後過不足 "
		apstrSQL1 = apstrSQL1 & " , WA_売上F.金種10000 "
		apstrSQL1 = apstrSQL1 & " , WA_売上F.金種5000 "
		apstrSQL1 = apstrSQL1 & " , WA_売上F.金種2000 "
		apstrSQL1 = apstrSQL1 & " , WA_売上F.金種1000 "
		apstrSQL1 = apstrSQL1 & " , WA_売上F.金種500 "
		apstrSQL1 = apstrSQL1 & " , WA_売上F.金種100 "
		apstrSQL1 = apstrSQL1 & " , WA_売上F.金種50 "
		apstrSQL1 = apstrSQL1 & " , WA_売上F.金種10 "
		apstrSQL1 = apstrSQL1 & " , WA_売上F.金種5 "
		apstrSQL1 = apstrSQL1 & " , WA_売上F.金種1 "

		apstrSQL2 = ""
		apstrSQL2 = apstrSQL2 & " , SUM(" & apstrUriageF & ".仕入準備金) AS 仕入準備金 "
		apstrSQL2 =	apstrSQL2 & " , SUM(" & apstrUriageF & ".仕入金) AS 仕入金 "
		apstrSQL2 = apstrSQL2 & " , SUM(" & apstrUriageF & ".繰越準備金) AS 繰越準備金 "
		apstrSQL2 = apstrSQL2 & " , SUM(" & apstrUriageF & ".入金後過不足) AS 入金後過不足 "
		apstrSQL2 = apstrSQL2 & " , SUM(" & apstrUriageF & ".金種10000) AS 金種10000 "
		apstrSQL2 = apstrSQL2 & " , SUM(" & apstrUriageF & ".金種5000) AS 金種5000 "
		apstrSQL2 = apstrSQL2 & " , SUM(" & apstrUriageF & ".金種2000) AS 金種2000 "
		apstrSQL2 = apstrSQL2 & " , SUM(" & apstrUriageF & ".金種1000) AS 金種1000 "
		apstrSQL2 = apstrSQL2 & " , SUM(" & apstrUriageF & ".金種500) AS 金種500 "
		apstrSQL2 =	apstrSQL2 & " , SUM(" & apstrUriageF & ".金種100) AS 金種100 "
		apstrSQL2 =	apstrSQL2 & " , SUM(" & apstrUriageF & ".金種50) AS 金種50 "
		apstrSQL2 =	apstrSQL2 & " , SUM(" & apstrUriageF & ".金種10) AS 金種10 "
		apstrSQL2 =	apstrSQL2 & " , SUM(" & apstrUriageF & ".金種5) AS 金種5 "
		apstrSQL2 =	apstrSQL2 & " , SUM(" & apstrUriageF & ".金種1) AS 金種1 "

		apstrSQL3 = ""
		apstrSQL3 = apstrSQL3 & "   WA_R売上F.R仕入準備金 "
		apstrSQL3 = apstrSQL3 & " , WA_R売上F.R仕入金 "
		apstrSQL3 = apstrSQL3 & " , WA_R売上F.R繰越準備金 "
		apstrSQL3 = apstrSQL3 & " , WA_R売上F.R入金後過不足 "
	End Select

	'◆ 日付の条件文を作成 ◆
	'（日計）売上F
	apstrWhereDateU = " AND " & apstrUriageF & "." & apstrUriNM  & " BETWEEN '" & apstrUriagebiF & "' AND '" & apstrUriagebiT & "' "
	'（累計）売上F
	apstrWhereDateRU = " AND " & apstrUriageF & "." & apstrUriNM  & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "

	'◆ 店舗指定 ◆
	xTenpoMSQL = " (SELECT M_店舗.* FROM M_店舗 WHERE 企業CD=" & aplngSelKigyoCd & ""
	Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
	Case "0" 
	Case "1" 
		xTenpoMSQL = xTenpoMSQL & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
	Case "2" 
		xTenpoMSQL = xTenpoMSQL & " AND (企業CD=" & apFcOwnerKigyoCd & "or FCｻﾞｰ企業CD=" & apFcOwnerKigyoCd & ")"
	Case "3"
		xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8) "
		xTenpoMSQL = xTenpoMSQL & "     + RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN ("
		xTenpoMSQL = xTenpoMSQL & "     SELECT CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8) "
		xTenpoMSQL = xTenpoMSQL & "            + RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) from M_SVR担当店舗"
		xTenpoMSQL = xTenpoMSQL & "      WHERE ﾛｸﾞｲﾝ企業CD = " & Session("Wk_ComCd") & " AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & SESSION("LOGONID") & "')"
	End Select
	xTenpoMSQL = xTenpoMSQL & ") M_店舗 "

	'◆ SQL文作成 ◆
	'◇ 抽出項目 ◇
	'売上ファイルより抽出
	agstrSql = "INSERT INTO SVA_売上日報 " 
	agstrSql = agstrSql & "(SESSIONID,作成日時,FCKEY,企業CD,店舗CD,天候,店舗名称,席数,坪数,総売上,割引件数, " 
	agstrSql = agstrSql & " 割引金額,値引件数,値引金額,販促券件数,販促券金額,ｻｰﾋﾞｽ料,純売上,外税対象売上,外税対象売上_標準税率分,外税対象売上_軽減税率分, " 
	agstrSql = agstrSql & " 内税対象売上,内税対象売上_標準税率分,内税対象売上_軽減税率分,非課税対象売上,消費税,消費税_標準税率分,消費税_軽減税率分, " 
	agstrSql = agstrSql & " 内税消費税,内税消費税_標準税率分,内税消費税_軽減税率分,組数,客数,現金売上件数,現金売上金額,ｸﾚｼﾞｯﾄ売上件数, " 
	agstrSql = agstrSql & " ｸﾚｼﾞｯﾄ売上金額,金券売上件数,金券売上金額,ｸｰﾎﾟﾝ売上釣銭あり件数,ｸｰﾎﾟﾝ売上釣銭あり金額,ｸｰﾎﾟﾝ売上釣銭なし件数, " 
	agstrSql = agstrSql & " ｸｰﾎﾟﾝ売上釣銭なし金額,掛売売上件数,掛売売上金額,端数値引件数,端数値引金額, " 
	agstrSql = agstrSql & " 戻し件数,戻し金額,訂正件数,訂正金額,準備金,入金件数,入金金額,出金件数,出金金額, " 
	agstrSql = agstrSql & " 返金件数,返金金額,ﾚｼﾞ残高,銀行入金額,釣銭回収額,過不足,仕入準備金,仕入金, " 
	agstrSql = agstrSql & " 繰越準備金,入金後過不足,金種10000,金種5000,金種2000,金種1000,金種500,金種100, " 
	agstrSql = agstrSql & " 金種50,金種10,金種5,金種1,値引後売上,合計,ｸｰﾎﾟﾝ差額,理論残高,有効日数, " 
	agstrSql = agstrSql & " 客数予算,売上予算,実労働時間,"

	agstrSql = agstrSql & " 支払1CD,支払1項目名,支払2CD,支払2項目名,計0回数,計0金額,計1回数,計1金額,計2回数,計2金額,計3回数, " 
	agstrSql = agstrSql & " 計3金額,計4回数,計4金額,計5回数,計5金額,計6回数,計6金額,計7回数,計7金額, " 
	agstrSql = agstrSql & " 計8回数,計8金額,計9回数,計9金額,計10回数,計10金額,計11回数,計11金額, " 
	agstrSql = agstrSql & " 計12回数,計12金額,計13回数,計13金額,計14回数,計14金額,計15回数,計15金額, " 
	agstrSql = agstrSql & " 計16回数,計16金額,計17回数,計17金額,計18回数,計18金額,計19回数,計19金額, " 
	agstrSql = agstrSql & " 計20回数,計20金額,計21回数,計21金額,"
	agstrSql = agstrSql & " 計22回数,計22金額,計23回数,計23金額,計24回数,計24金額,計25回数,計25金額,"
	agstrSql = agstrSql & " 計26回数,計26金額,計27回数,計27金額,計28回数,計28金額,計29回数,計29金額,"
	agstrSql = agstrSql & " 計30回数,計30金額,計31回数,計31金額,計32回数,計32金額,計33回数,計33金額,"
	agstrSql = agstrSql & " 計34回数,計34金額,計35回数,計35金額,計36回数,計36金額,計37回数,計37金額,"
	agstrSql = agstrSql & " 計38回数,計38金額,計39回数,計39金額,計40回数,計40金額,計41回数,計41金額,"
	agstrSql = agstrSql & " 計42回数,計42金額,計43回数,計43金額,計44回数,計44金額,計45回数,計45金額,"
	agstrSql = agstrSql & " 計46回数,計46金額,計47回数,計47金額,計48回数,計48金額,計49回数,計49金額,"
	agstrSql = agstrSql & " 計50回数,計50金額,計51回数,計51金額,計52回数,計52金額,計53回数,計53金額,"
	agstrSql = agstrSql & " 計54回数,計54金額,計55回数,計55金額,計56回数,計56金額,計57回数,計57金額,"
	agstrSql = agstrSql & " 計58回数,計58金額,計59回数,計59金額,計60回数,計60金額,計61回数,計61金額,"
	agstrSql = agstrSql & " 計62回数,計62金額,計63回数,計63金額,計64回数,計64金額,計65回数,計65金額,"
	agstrSql = agstrSql & " 計66回数,計66金額,計67回数,計67金額,計68回数,計68金額,計69回数,計69金額,"
	agstrSql = agstrSql & " 計70回数,計70金額,計71回数,計71金額,計72回数,計72金額,計73回数,計73金額,"
	agstrSql = agstrSql & " 計74回数,計74金額,計75回数,計75金額,計76回数,計76金額,計77回数,計77金額,"
	agstrSql = agstrSql & " 計78回数,計78金額,計79回数,計79金額,計80回数,計80金額,計81回数,計81金額,"
	agstrSql = agstrSql & " 計82回数,計82金額,計83回数,計83金額,計84回数,計84金額,計85回数,計85金額,"
	agstrSql = agstrSql & " 計86回数,計86金額,計87回数,計87金額,計88回数,計88金額,計89回数,計89金額,"
	agstrSql = agstrSql & " 計90回数,計90金額,計91回数,計91金額,計92回数,計92金額,計93回数,計93金額,"
	agstrSql = agstrSql & " 計94回数,計94金額,計95回数,計95金額,計96回数,計96金額,計97回数,計97金額,"
	agstrSql = agstrSql & " 計98回数,計98金額,計99回数,計99金額,"

	agstrSql = agstrSql & " 表示区分,総合計表示区分,対象期間,対象日FROM,対象日TO, " 
	agstrSql = agstrSql & " 累計対象日FROM,累計対象日TO,検索条件,累計ﾌﾗｸﾞ,値割引税 " 

    agstrSql = agstrSql & " , ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数 "
    agstrSql = agstrSql & " , ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額 "
    agstrSql = agstrSql & " , 会計前一括取消件数 "
    agstrSql = agstrSql & " , 会計前一括取消金額 " 
    agstrSql = agstrSql & " , 注釈ﾌﾗｸﾞ " 

	agstrSql = agstrSql & ") " 
	'◇ SELECT項目 ◇
	agstrSql = agstrSql & "SELECT DISTINCT "
	agstrSql = agstrSql & "   '" & SESSION.SessionID & "'"
	agstrSql = agstrSql & " , '" & pNow & "'"
	agstrSql = agstrSql & " , RIGHT('000000000'+CONVERT(VARCHAR," & apstrUriageF & ".企業CD),9)+RIGHT('00000'+CONVERT(VARCHAR," & apstrUriageF & ".店舗CD),5) AS FCKEY "
	agstrSql = agstrSql & " , " & apstrUriageF & ".企業CD "
	agstrSql = agstrSql & " , " & apstrUriageF & ".店舗CD "
	'  日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
	If (agintJyoken = 3) And (agstrDateF = agstrDateT) Then
		agstrSql = agstrSql & " , " & apstrUriageF & ".天候 "
	Else
		agstrSql = agstrSql & " , 0 AS 天候 "
	End If
	'  M_店舗より抽出
	agstrSql = agstrSql & " , M_店舗.店舗名称 "
	agstrSql = agstrSql & " , M_店舗.席数 "
	agstrSql = agstrSql & " , M_店舗.坪数 "
	'  日計を抽出
	agstrSql = agstrSql & " , WA_売上F.総売上 "
	agstrSql = agstrSql & " , WA_売上F.割引件数 "
	agstrSql = agstrSql & " , WA_売上F.割引金額 "
	agstrSql = agstrSql & " , WA_売上F.値引件数 "
	agstrSql = agstrSql & " , WA_売上F.値引金額 "
	agstrSql = agstrSql & " , WA_売上F.販促券件数 "
	agstrSql = agstrSql & " , WA_売上F.販促券金額 "
	agstrSql = agstrSql & " , WA_売上F.ｻｰﾋﾞｽ料 "
	agstrSql = agstrSql & " , WA_売上F.純売上 "
	agstrSql = agstrSql & " , WA_売上F.外税対象売上 "
	agstrSql = agstrSql & " , ISNULL(WA_売上F.外税対象売上_標準税率分,0) "
	agstrSql = agstrSql & " , ISNULL(WA_売上F.外税対象売上_軽減税率分,0) "
	agstrSql = agstrSql & " , WA_売上F.内税対象売上 "
	agstrSql = agstrSql & " , ISNULL(WA_売上F.内税対象売上_標準税率分,0) "
	agstrSql = agstrSql & " , ISNULL(WA_売上F.内税対象売上_軽減税率分,0) "
	agstrSql = agstrSql & " , WA_売上F.非課税対象売上 "
	agstrSql = agstrSql & " , WA_売上F.消費税 "
	agstrSql = agstrSql & " , ISNULL(WA_売上F.消費税_標準税率分,0) "
	agstrSql = agstrSql & " , ISNULL(WA_売上F.消費税_軽減税率分,0) "
	agstrSql = agstrSql & " , WA_売上F.内税消費税 "
	agstrSql = agstrSql & " , ISNULL(WA_売上F.内税消費税_標準税率分,0) "
	agstrSql = agstrSql & " , ISNULL(WA_売上F.内税消費税_軽減税率分,0) "
	agstrSql = agstrSql & " , WA_売上F.組数 "
	agstrSql = agstrSql & " , WA_売上F.客数 "
	agstrSql = agstrSql & " , WA_売上F.現金売上件数 "
	agstrSql = agstrSql & " , WA_売上F.現金売上金額 "
	agstrSql = agstrSql & " , WA_売上F.ｸﾚｼﾞｯﾄ売上件数 "
	agstrSql = agstrSql & " , WA_売上F.ｸﾚｼﾞｯﾄ売上金額 "
	agstrSql = agstrSql & " , WA_売上F.金券売上件数 "
	agstrSql = agstrSql & " , WA_売上F.金券売上金額 "
	agstrSql = agstrSql & " , WA_売上F.ｸｰﾎﾟﾝ売上釣銭あり件数 "
	agstrSql = agstrSql & " , WA_売上F.ｸｰﾎﾟﾝ売上釣銭あり金額 "
	agstrSql = agstrSql & " , WA_売上F.ｸｰﾎﾟﾝ売上釣銭なし件数 "
	agstrSql = agstrSql & " , WA_売上F.ｸｰﾎﾟﾝ売上釣銭なし金額 "
	agstrSql = agstrSql & " , WA_売上F.掛売売上件数 "
	agstrSql = agstrSql & " , WA_売上F.掛売売上金額 "
	agstrSql = agstrSql & " , WA_売上F.端数値引件数 "
	agstrSql = agstrSql & " , WA_売上F.端数値引金額 "
	agstrSql = agstrSql & " , WA_売上F.戻し件数 "
	agstrSql = agstrSql & " , WA_売上F.戻し金額 "
	agstrSql = agstrSql & " , WA_売上F.訂正件数 "
	agstrSql = agstrSql & " , WA_売上F.訂正金額 "
	agstrSql = agstrSql & " , WA_売上F.準備金 "
	agstrSql = agstrSql & " , WA_売上F.入金件数 "
	agstrSql = agstrSql & " , WA_売上F.入金金額 "
	agstrSql = agstrSql & " , WA_売上F.出金件数 "
	agstrSql = agstrSql & " , WA_売上F.出金金額 "
	agstrSql = agstrSql & " , WA_売上F.返金件数 "
	agstrSql = agstrSql & " , WA_売上F.返金金額 "
	agstrSql = agstrSql & " , WA_売上F.ﾚｼﾞ残高 "
	agstrSql = agstrSql & " , WA_売上F.銀行入金額 "
	agstrSql = agstrSql & " , WA_売上F.釣銭回収額 "
	agstrSql = agstrSql & " , WA_売上F.過不足 "
	agstrSql = agstrSql & " , " & apstrSQL1
	agstrSql = agstrSql & " , WA_売上F.値引後売上 "
	agstrSql = agstrSql & " , WA_売上F.合計 "
	agstrSql = agstrSql & " , WA_売上F.ｸｰﾎﾟﾝ差額 "
	agstrSql = agstrSql & " , WA_売上F.理論残高 "
	agstrSql = agstrSql & " , WA_売上F.有効日数 "
	agstrSql = agstrSql & " , 0 AS 客数予算 "
	agstrSql = agstrSql & " , 0 AS 売上予算 "
	agstrSql = agstrSql & " , 0 AS 実労働時間 "

	agstrSql = agstrSql & " , 0 "
	agstrSql = agstrSql & " , '' "
	agstrSql = agstrSql & " , 0 "
	agstrSql = agstrSql & " , '' "
	agstrSql = agstrSql & " , 計0回数 "
	agstrSql = agstrSql & " , 計0金額 "
	agstrSql = agstrSql & " , 計1回数 "
	agstrSql = agstrSql & " , 計1金額 "
	agstrSql = agstrSql & " , 計2回数 "
	agstrSql = agstrSql & " , 計2金額 "
	agstrSql = agstrSql & " , 計3回数 "
	agstrSql = agstrSql & " , 計3金額 "
	agstrSql = agstrSql & " , 計4回数 "
	agstrSql = agstrSql & " , 計4金額 "
	agstrSql = agstrSql & " , 計5回数 "
	agstrSql = agstrSql & " , 計5金額 "
	agstrSql = agstrSql & " , 計6回数 "
	agstrSql = agstrSql & " , 計6金額 "
	agstrSql = agstrSql & " , 計7回数 "
	agstrSql = agstrSql & " , 計7金額 "
	agstrSql = agstrSql & " , 計8回数 "
	agstrSql = agstrSql & " , 計8金額 "
	agstrSql = agstrSql & " , 計9回数 "
	agstrSql = agstrSql & " , 計9金額 "
	agstrSql = agstrSql & " , 計10回数 "
	agstrSql = agstrSql & " , 計10金額 "
	agstrSql = agstrSql & " , 計11回数 "
	agstrSql = agstrSql & " , 計11金額 "
	agstrSql = agstrSql & " , 計12回数 "
	agstrSql = agstrSql & " , 計12金額 "
	agstrSql = agstrSql & " , 計13回数 "
	agstrSql = agstrSql & " , 計13金額 "
	agstrSql = agstrSql & " , 計14回数 "
	agstrSql = agstrSql & " , 計14金額 "
	agstrSql = agstrSql & " , 計15回数 "
	agstrSql = agstrSql & " , 計15金額 "
	agstrSql = agstrSql & " , 計16回数 "
	agstrSql = agstrSql & " , 計16金額 "
	agstrSql = agstrSql & " , 計17回数 "
	agstrSql = agstrSql & " , 計17金額 "
	agstrSql = agstrSql & " , 計18回数 "
	agstrSql = agstrSql & " , 計18金額 "
	agstrSql = agstrSql & " , 計19回数 "
	agstrSql = agstrSql & " , 計19金額 "
	agstrSql = agstrSql & " , 計20回数 "
	agstrSql = agstrSql & " , 計20金額 "
	agstrSql = agstrSql & " , 計21回数 "
	agstrSql = agstrSql & " , 計21金額 "
	agstrSql = agstrSql & " , 計22回数 "
	agstrSql = agstrSql & " , 計22金額 "
	agstrSql = agstrSql & " , 計23回数 "
	agstrSql = agstrSql & " , 計23金額 "
	agstrSql = agstrSql & " , 計24回数 "
	agstrSql = agstrSql & " , 計24金額 "
	agstrSql = agstrSql & " , 計25回数 "
	agstrSql = agstrSql & " , 計25金額 "
	agstrSql = agstrSql & " , 計26回数 "
	agstrSql = agstrSql & " , 計26金額 "
	agstrSql = agstrSql & " , 計27回数 "
	agstrSql = agstrSql & " , 計27金額 "
	agstrSql = agstrSql & " , 計28回数 "
	agstrSql = agstrSql & " , 計28金額 "
	agstrSql = agstrSql & " , 計29回数 "
	agstrSql = agstrSql & " , 計29金額 "
	agstrSql = agstrSql & " , 計30回数 "
	agstrSql = agstrSql & " , 計30金額 "
	agstrSql = agstrSql & " , 計31回数 "
	agstrSql = agstrSql & " , 計31金額 "
	agstrSql = agstrSql & " , 計32回数 "
	agstrSql = agstrSql & " , 計32金額 "
	agstrSql = agstrSql & " , 計33回数 "
	agstrSql = agstrSql & " , 計33金額 "
	agstrSql = agstrSql & " , 計34回数 "
	agstrSql = agstrSql & " , 計34金額 "
	agstrSql = agstrSql & " , 計35回数 "
	agstrSql = agstrSql & " , 計35金額 "
	agstrSql = agstrSql & " , 計36回数 "
	agstrSql = agstrSql & " , 計36金額 "
	agstrSql = agstrSql & " , 計37回数 "
	agstrSql = agstrSql & " , 計37金額 "
	agstrSql = agstrSql & " , 計38回数 "
	agstrSql = agstrSql & " , 計38金額 "
	agstrSql = agstrSql & " , 計39回数 "
	agstrSql = agstrSql & " , 計39金額 "
	agstrSql = agstrSql & " , 計40回数 "
	agstrSql = agstrSql & " , 計40金額 "
	agstrSql = agstrSql & " , 計41回数 "
	agstrSql = agstrSql & " , 計41金額 "
	agstrSql = agstrSql & " , 計42回数 "
	agstrSql = agstrSql & " , 計42金額 "
	agstrSql = agstrSql & " , 計43回数 "
	agstrSql = agstrSql & " , 計43金額 "
	agstrSql = agstrSql & " , 計44回数 "
	agstrSql = agstrSql & " , 計44金額 "
	agstrSql = agstrSql & " , 計45回数 "
	agstrSql = agstrSql & " , 計45金額 "
	agstrSql = agstrSql & " , 計46回数 "
	agstrSql = agstrSql & " , 計46金額 "
	agstrSql = agstrSql & " , 計47回数 "
	agstrSql = agstrSql & " , 計47金額 "
	agstrSql = agstrSql & " , 計48回数 "
	agstrSql = agstrSql & " , 計48金額 "
	agstrSql = agstrSql & " , 計49回数 "
	agstrSql = agstrSql & " , 計49金額 "
	agstrSql = agstrSql & " , 計50回数 "
	agstrSql = agstrSql & " , 計50金額 "
	agstrSql = agstrSql & " , 計51回数 "
	agstrSql = agstrSql & " , 計51金額 "
	agstrSql = agstrSql & " , 計52回数 "
	agstrSql = agstrSql & " , 計52金額 "
	agstrSql = agstrSql & " , 計53回数 "
	agstrSql = agstrSql & " , 計53金額 "
	agstrSql = agstrSql & " , 計54回数 "
	agstrSql = agstrSql & " , 計54金額 "
	agstrSql = agstrSql & " , 計55回数 "
	agstrSql = agstrSql & " , 計55金額 "
	agstrSql = agstrSql & " , 計56回数 "
	agstrSql = agstrSql & " , 計56金額 "
	agstrSql = agstrSql & " , 計57回数 "
	agstrSql = agstrSql & " , 計57金額 "
	agstrSql = agstrSql & " , 計58回数 "
	agstrSql = agstrSql & " , 計58金額 "
	agstrSql = agstrSql & " , 計59回数 "
	agstrSql = agstrSql & " , 計59金額 "
	agstrSql = agstrSql & " , 計60回数 "
	agstrSql = agstrSql & " , 計60金額 "
	agstrSql = agstrSql & " , 計61回数 "
	agstrSql = agstrSql & " , 計61金額 "
	agstrSql = agstrSql & " , 計62回数 "
	agstrSql = agstrSql & " , 計62金額 "
	agstrSql = agstrSql & " , 計63回数 "
	agstrSql = agstrSql & " , 計63金額 "
	agstrSql = agstrSql & " , 計64回数 "
	agstrSql = agstrSql & " , 計64金額 "
	agstrSql = agstrSql & " , 計65回数 "
	agstrSql = agstrSql & " , 計65金額 "
	agstrSql = agstrSql & " , 計66回数 "
	agstrSql = agstrSql & " , 計66金額 "
	agstrSql = agstrSql & " , 計67回数 "
	agstrSql = agstrSql & " , 計67金額 "
	agstrSql = agstrSql & " , 計68回数 "
	agstrSql = agstrSql & " , 計68金額 "
	agstrSql = agstrSql & " , 計69回数 "
	agstrSql = agstrSql & " , 計69金額 "
	agstrSql = agstrSql & " , 計70回数 "
	agstrSql = agstrSql & " , 計70金額 "
	agstrSql = agstrSql & " , 計71回数 "
	agstrSql = agstrSql & " , 計71金額 "
	agstrSql = agstrSql & " , 計72回数 "
	agstrSql = agstrSql & " , 計72金額 "
	agstrSql = agstrSql & " , 計73回数 "
	agstrSql = agstrSql & " , 計73金額 "
	agstrSql = agstrSql & " , 計74回数 "
	agstrSql = agstrSql & " , 計74金額 "
	agstrSql = agstrSql & " , 計75回数 "
	agstrSql = agstrSql & " , 計75金額 "
	agstrSql = agstrSql & " , 計76回数 "
	agstrSql = agstrSql & " , 計76金額 "
	agstrSql = agstrSql & " , 計77回数 "
	agstrSql = agstrSql & " , 計77金額 "
	agstrSql = agstrSql & " , 計78回数 "
	agstrSql = agstrSql & " , 計78金額 "
	agstrSql = agstrSql & " , 計79回数 "
	agstrSql = agstrSql & " , 計79金額 "
	agstrSql = agstrSql & " , 計80回数 "
	agstrSql = agstrSql & " , 計80金額 "
	agstrSql = agstrSql & " , 計81回数 "
	agstrSql = agstrSql & " , 計81金額 "
	agstrSql = agstrSql & " , 計82回数 "
	agstrSql = agstrSql & " , 計82金額 "
	agstrSql = agstrSql & " , 計83回数 "
	agstrSql = agstrSql & " , 計83金額 "
	agstrSql = agstrSql & " , 計84回数 "
	agstrSql = agstrSql & " , 計84金額 "
	agstrSql = agstrSql & " , 計85回数 "
	agstrSql = agstrSql & " , 計85金額 "
	agstrSql = agstrSql & " , 計86回数 "
	agstrSql = agstrSql & " , 計86金額 "
	agstrSql = agstrSql & " , 計87回数 "
	agstrSql = agstrSql & " , 計87金額 "
	agstrSql = agstrSql & " , 計88回数 "
	agstrSql = agstrSql & " , 計88金額 "
	agstrSql = agstrSql & " , 計89回数 "
	agstrSql = agstrSql & " , 計89金額 "
	agstrSql = agstrSql & " , 計90回数 "
	agstrSql = agstrSql & " , 計90金額 "
	agstrSql = agstrSql & " , 計91回数 "
	agstrSql = agstrSql & " , 計91金額 "
	agstrSql = agstrSql & " , 計92回数 "
	agstrSql = agstrSql & " , 計92金額 "
	agstrSql = agstrSql & " , 計93回数 "
	agstrSql = agstrSql & " , 計93金額 "
	agstrSql = agstrSql & " , 計94回数 "
	agstrSql = agstrSql & " , 計94金額 "
	agstrSql = agstrSql & " , 計95回数 "
	agstrSql = agstrSql & " , 計95金額 "
	agstrSql = agstrSql & " , 計96回数 "
	agstrSql = agstrSql & " , 計96金額 "
	agstrSql = agstrSql & " , 計97回数 "
	agstrSql = agstrSql & " , 計97金額 "
	agstrSql = agstrSql & " , 計98回数 "
	agstrSql = agstrSql & " , 計98金額 "
	agstrSql = agstrSql & " , 計99回数 "
	agstrSql = agstrSql & " , 計99金額 "

	agstrSql = agstrSql & " , 0 "
	agstrSql = agstrSql & " , 0 "
	'  AR2対応追加項目
	agstrSql = agstrSql & " , '" & agstrHeader & "' AS 対象期間 "
	agstrSql = agstrSql & " , '" & agstrDateF  & "' AS 対象日FROM "
	agstrSql = agstrSql & " , '" & agstrDateT  & "' AS 対象日TO "
	agstrSql = agstrSql & " , '" & agstrRuikeiDateF & "' AS 累計対象日FROM "
	agstrSql = agstrSql & " , '" & agstrRuikeiDateT & "' AS 累計対象日TO "
	agstrSql = agstrSql & " , "  & agintJyoken & "  AS 検索条件 "
	agstrSql = agstrSql & " , "  & agintRuikeiFlg   & " AS 累計ﾌﾗｸﾞ "
	agstrSql = agstrSql & " , WA_売上F.値割引税 "

    agstrSql = agstrSql & " , WA_売上F.ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数 " 'WA_売上F.ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数
    agstrSql = agstrSql & " , WA_売上F.ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額 " 'WA_売上F.ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額
    agstrSql = agstrSql & " , WA_売上F.会計前一括取消件数 " 'WA_売上F.会計前一括取消件数
    agstrSql = agstrSql & " , WA_売上F.会計前一括取消金額 " 'WA_売上F.会計前一括取消金額
	agstrSql = agstrSql & " , "  & apintReducedtaxrateCommentFlg   & " AS 注釈ﾌﾗｸﾞ "

	'◇ 抽出ファイル ◇
	'売上ファイル
	agstrSql = agstrSql & "  FROM " & apstrUriageF_Sub
	'店舗マスタ
	agstrSql = agstrSql & " INNER JOIN " & xTenpoMSQL
	agstrSql = agstrSql & "    ON " & apstrUriageF & ".企業CD = M_店舗.企業CD " 
	agstrSql = agstrSql & "   AND " & apstrUriageF & ".店舗CD = M_店舗.店舗CD "
	'----- 日計 -----
	'○ 売上ファイル ○
	agstrSql = agstrSql & " INNER JOIN ( " 
	agstrSql = agstrSql & "      SELECT " & apstrUriageF & ".企業CD "
	agstrSql = agstrSql & "            , " & apstrUriageF & ".店舗CD "
	'  日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
	If (agintJyoken = 3) And (agstrDateF = agstrDateT) Then
		agstrSql = agstrSql & "        , " & apstrUriageF & ".売上日"
	End If
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".総売上) AS 総売上 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".値割引税) AS 値割引税 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".割引件数) AS 割引件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".割引金額) AS 割引金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".値引件数) AS 値引件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".値引金額) AS 値引金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".販促券件数) AS 販促券件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".販促券金額) AS 販促券金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".ｻｰﾋﾞｽ料) AS ｻｰﾋﾞｽ料 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".純売上) AS 純売上 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".外税対象売上) AS 外税対象売上 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".外税対象売上_標準税率分) AS 外税対象売上_標準税率分 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".外税対象売上_軽減税率分) AS 外税対象売上_軽減税率分 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".内税対象売上) AS 内税対象売上 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".内税対象売上_標準税率分) AS 内税対象売上_標準税率分 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".内税対象売上_軽減税率分) AS 内税対象売上_軽減税率分 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".非課税対象売上) AS 非課税対象売上 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".消費税) AS 消費税 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".消費税_標準税率分) AS 消費税_標準税率分 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".消費税_軽減税率分) AS 消費税_軽減税率分 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".内税消費税) AS 内税消費税 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".内税消費税_標準税率分) AS 内税消費税_標準税率分 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".内税消費税_軽減税率分) AS 内税消費税_軽減税率分 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".組数) AS 組数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".客数) AS 客数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".現金売上件数) AS 現金売上件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".現金売上金額) AS 現金売上金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".ｸﾚｼﾞｯﾄ売上件数) AS ｸﾚｼﾞｯﾄ売上件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".ｸﾚｼﾞｯﾄ売上金額) AS ｸﾚｼﾞｯﾄ売上金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".金券売上件数) AS 金券売上件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".金券売上金額) AS 金券売上金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭あり件数) AS ｸｰﾎﾟﾝ売上釣銭あり件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭あり金額) AS ｸｰﾎﾟﾝ売上釣銭あり金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭なし件数) AS ｸｰﾎﾟﾝ売上釣銭なし件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭なし金額) AS ｸｰﾎﾟﾝ売上釣銭なし金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".掛売売上件数) AS 掛売売上件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".掛売売上金額) AS 掛売売上金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".端数値引件数) AS 端数値引件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".端数値引金額) AS 端数値引金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".戻し件数) AS 戻し件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".戻し金額) AS 戻し金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".訂正件数) AS 訂正件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".訂正金額) AS 訂正金額 "
    agstrSql = agstrSql & "            , SUM(" & apstrUriageF2 & ".ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数) AS ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF2 & ".ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額) AS ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF2 & ".会計前一括取消件数) AS 会計前一括取消件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF2 & ".会計前一括取消金額) AS 会計前一括取消金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".準備金) AS 準備金 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".入金件数) AS 入金件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".入金金額) AS 入金金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".出金件数) AS 出金件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".出金金額) AS 出金金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".返金件数) AS 返金件数 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".返金金額) AS 返金金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".ﾚｼﾞ残高) AS ﾚｼﾞ残高 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".銀行入金額) AS 銀行入金額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".釣銭回収額) AS 釣銭回収額 "
	agstrSql = agstrSql & "            , SUM(" & apstrUriageF & ".過不足) AS 過不足 "
	agstrSql = agstrSql & "              " & apstrSQL2
	agstrSql = agstrSql & "            , (CASE WHEN " & apintHasuuKbn & " = 0 "
	agstrSql = agstrSql & "                    THEN SUM([総売上]-[割引金額]-[値引金額]-[販促券金額]) "
	agstrSql = agstrSql & "                    ELSE SUM([総売上]-[割引金額]-[値引金額]-[販促券金額]-[端数値引金額]) END) AS 値引後売上 "
	'Rev 13.9.3 edit 合計は端数値引は加味しない（純売上に既に加味されているので）
	'agstrSql = agstrSql & "            , (CASE WHEN " & apintHasuuKbn & " = 0 "
	'                                          --- ▼ 値割引税は合計に含まない ---
	'agstrSql = agstrSql & "                    THEN SUM([純売上]+[消費税]) "
	'agstrSql = agstrSql & "                    ELSE SUM([純売上]+[消費税]-[端数値引金額]) END) AS 合計 "
	'                                          --- ▲ ---
	agstrSql = agstrSql & "            , SUM([純売上]+[消費税]) AS 合計 "
	agstrSql = agstrSql & "            , 0 AS ｸｰﾎﾟﾝ差額 "
	agstrSql = agstrSql & "            , SUM([準備金]+[現金売上金額]+[入金金額]-[出金金額]-[返金金額]) AS 理論残高 "
	If (agintJyoken = 3) Then
	'  日指定
		agstrSql = agstrSql & "        , COUNT(" & apstrUriageF & ".企業CD) AS 有効日数 "
	Else
	'  月・年指定
		agstrSql = agstrSql & "        , SUM(" & apstrUriageF & ".売上件数) AS 有効日数 "
	End If
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計0回数  IS NULL THEN 0 ELSE 計0回数  END) AS 計0回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計1回数  IS NULL THEN 0 ELSE 計1回数  END) AS 計1回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計2回数  IS NULL THEN 0 ELSE 計2回数  END) AS 計2回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計3回数  IS NULL THEN 0 ELSE 計3回数  END) AS 計3回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計4回数  IS NULL THEN 0 ELSE 計4回数  END) AS 計4回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計5回数  IS NULL THEN 0 ELSE 計5回数  END) AS 計5回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計6回数  IS NULL THEN 0 ELSE 計6回数  END) AS 計6回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計7回数  IS NULL THEN 0 ELSE 計7回数  END) AS 計7回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計8回数  IS NULL THEN 0 ELSE 計8回数  END) AS 計8回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計9回数  IS NULL THEN 0 ELSE 計9回数  END) AS 計9回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計10回数 IS NULL THEN 0 ELSE 計10回数 END) AS 計10回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計11回数 IS NULL THEN 0 ELSE 計11回数 END) AS 計11回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計12回数 IS NULL THEN 0 ELSE 計12回数 END) AS 計12回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計13回数 IS NULL THEN 0 ELSE 計13回数 END) AS 計13回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計14回数 IS NULL THEN 0 ELSE 計14回数 END) AS 計14回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計15回数 IS NULL THEN 0 ELSE 計15回数 END) AS 計15回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計16回数 IS NULL THEN 0 ELSE 計16回数 END) AS 計16回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計17回数 IS NULL THEN 0 ELSE 計17回数 END) AS 計17回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計18回数 IS NULL THEN 0 ELSE 計18回数 END) AS 計18回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計19回数 IS NULL THEN 0 ELSE 計19回数 END) AS 計19回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計20回数 IS NULL THEN 0 ELSE 計20回数 END) AS 計20回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計21回数 IS NULL THEN 0 ELSE 計21回数 END) AS 計21回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計22回数 IS NULL THEN 0 ELSE 計22回数 END) AS 計22回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計23回数 IS NULL THEN 0 ELSE 計23回数 END) AS 計23回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計24回数 IS NULL THEN 0 ELSE 計24回数 END) AS 計24回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計25回数 IS NULL THEN 0 ELSE 計25回数 END) AS 計25回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計26回数 IS NULL THEN 0 ELSE 計26回数 END) AS 計26回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計27回数 IS NULL THEN 0 ELSE 計27回数 END) AS 計27回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計28回数 IS NULL THEN 0 ELSE 計28回数 END) AS 計28回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計29回数 IS NULL THEN 0 ELSE 計29回数 END) AS 計29回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計30回数 IS NULL THEN 0 ELSE 計30回数 END) AS 計30回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計31回数 IS NULL THEN 0 ELSE 計31回数 END) AS 計31回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計32回数 IS NULL THEN 0 ELSE 計32回数 END) AS 計32回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計33回数 IS NULL THEN 0 ELSE 計33回数 END) AS 計33回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計34回数 IS NULL THEN 0 ELSE 計34回数 END) AS 計34回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計35回数 IS NULL THEN 0 ELSE 計35回数 END) AS 計35回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計36回数 IS NULL THEN 0 ELSE 計36回数 END) AS 計36回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計37回数 IS NULL THEN 0 ELSE 計37回数 END) AS 計37回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計38回数 IS NULL THEN 0 ELSE 計38回数 END) AS 計38回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計39回数 IS NULL THEN 0 ELSE 計39回数 END) AS 計39回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計40回数 IS NULL THEN 0 ELSE 計40回数 END) AS 計40回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計41回数 IS NULL THEN 0 ELSE 計41回数 END) AS 計41回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計42回数 IS NULL THEN 0 ELSE 計42回数 END) AS 計42回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計43回数 IS NULL THEN 0 ELSE 計43回数 END) AS 計43回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計44回数 IS NULL THEN 0 ELSE 計44回数 END) AS 計44回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計45回数 IS NULL THEN 0 ELSE 計45回数 END) AS 計45回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計46回数 IS NULL THEN 0 ELSE 計46回数 END) AS 計46回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計47回数 IS NULL THEN 0 ELSE 計47回数 END) AS 計47回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計48回数 IS NULL THEN 0 ELSE 計48回数 END) AS 計48回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計49回数 IS NULL THEN 0 ELSE 計49回数 END) AS 計49回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計50回数 IS NULL THEN 0 ELSE 計50回数 END) AS 計50回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計51回数 IS NULL THEN 0 ELSE 計51回数 END) AS 計51回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計52回数 IS NULL THEN 0 ELSE 計52回数 END) AS 計52回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計53回数 IS NULL THEN 0 ELSE 計53回数 END) AS 計53回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計54回数 IS NULL THEN 0 ELSE 計54回数 END) AS 計54回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計55回数 IS NULL THEN 0 ELSE 計55回数 END) AS 計55回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計56回数 IS NULL THEN 0 ELSE 計56回数 END) AS 計56回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計57回数 IS NULL THEN 0 ELSE 計57回数 END) AS 計57回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計58回数 IS NULL THEN 0 ELSE 計58回数 END) AS 計58回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計59回数 IS NULL THEN 0 ELSE 計59回数 END) AS 計59回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計60回数 IS NULL THEN 0 ELSE 計60回数 END) AS 計60回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計61回数 IS NULL THEN 0 ELSE 計61回数 END) AS 計61回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計62回数 IS NULL THEN 0 ELSE 計62回数 END) AS 計62回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計63回数 IS NULL THEN 0 ELSE 計63回数 END) AS 計63回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計64回数 IS NULL THEN 0 ELSE 計64回数 END) AS 計64回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計65回数 IS NULL THEN 0 ELSE 計65回数 END) AS 計65回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計66回数 IS NULL THEN 0 ELSE 計66回数 END) AS 計66回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計67回数 IS NULL THEN 0 ELSE 計67回数 END) AS 計67回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計68回数 IS NULL THEN 0 ELSE 計68回数 END) AS 計68回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計69回数 IS NULL THEN 0 ELSE 計69回数 END) AS 計69回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計70回数 IS NULL THEN 0 ELSE 計70回数 END) AS 計70回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計71回数 IS NULL THEN 0 ELSE 計71回数 END) AS 計71回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計72回数 IS NULL THEN 0 ELSE 計72回数 END) AS 計72回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計73回数 IS NULL THEN 0 ELSE 計73回数 END) AS 計73回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計74回数 IS NULL THEN 0 ELSE 計74回数 END) AS 計74回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計75回数 IS NULL THEN 0 ELSE 計75回数 END) AS 計75回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計76回数 IS NULL THEN 0 ELSE 計76回数 END) AS 計76回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計77回数 IS NULL THEN 0 ELSE 計77回数 END) AS 計77回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計78回数 IS NULL THEN 0 ELSE 計78回数 END) AS 計78回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計79回数 IS NULL THEN 0 ELSE 計79回数 END) AS 計79回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計80回数 IS NULL THEN 0 ELSE 計80回数 END) AS 計80回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計81回数 IS NULL THEN 0 ELSE 計81回数 END) AS 計81回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計82回数 IS NULL THEN 0 ELSE 計82回数 END) AS 計82回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計83回数 IS NULL THEN 0 ELSE 計83回数 END) AS 計83回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計84回数 IS NULL THEN 0 ELSE 計84回数 END) AS 計84回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計85回数 IS NULL THEN 0 ELSE 計85回数 END) AS 計85回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計86回数 IS NULL THEN 0 ELSE 計86回数 END) AS 計86回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計87回数 IS NULL THEN 0 ELSE 計87回数 END) AS 計87回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計88回数 IS NULL THEN 0 ELSE 計88回数 END) AS 計88回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計89回数 IS NULL THEN 0 ELSE 計89回数 END) AS 計89回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計90回数 IS NULL THEN 0 ELSE 計90回数 END) AS 計90回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計91回数 IS NULL THEN 0 ELSE 計91回数 END) AS 計91回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計92回数 IS NULL THEN 0 ELSE 計92回数 END) AS 計92回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計93回数 IS NULL THEN 0 ELSE 計93回数 END) AS 計93回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計94回数 IS NULL THEN 0 ELSE 計94回数 END) AS 計94回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計95回数 IS NULL THEN 0 ELSE 計95回数 END) AS 計95回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計96回数 IS NULL THEN 0 ELSE 計96回数 END) AS 計96回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計97回数 IS NULL THEN 0 ELSE 計97回数 END) AS 計97回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計98回数 IS NULL THEN 0 ELSE 計98回数 END) AS 計98回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計99回数 IS NULL THEN 0 ELSE 計99回数 END) AS 計99回数 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計0金額  IS NULL THEN 0 ELSE 計0金額  END) AS 計0金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計1金額  IS NULL THEN 0 ELSE 計1金額  END) AS 計1金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計2金額  IS NULL THEN 0 ELSE 計2金額  END) AS 計2金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計3金額  IS NULL THEN 0 ELSE 計3金額  END) AS 計3金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計4金額  IS NULL THEN 0 ELSE 計4金額  END) AS 計4金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計5金額  IS NULL THEN 0 ELSE 計5金額  END) AS 計5金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計6金額  IS NULL THEN 0 ELSE 計6金額  END) AS 計6金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計7金額  IS NULL THEN 0 ELSE 計7金額  END) AS 計7金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計8金額  IS NULL THEN 0 ELSE 計8金額  END) AS 計8金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計9金額  IS NULL THEN 0 ELSE 計9金額  END) AS 計9金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計10金額 IS NULL THEN 0 ELSE 計10金額 END) AS 計10金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計11金額 IS NULL THEN 0 ELSE 計11金額 END) AS 計11金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計12金額 IS NULL THEN 0 ELSE 計12金額 END) AS 計12金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計13金額 IS NULL THEN 0 ELSE 計13金額 END) AS 計13金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計14金額 IS NULL THEN 0 ELSE 計14金額 END) AS 計14金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計15金額 IS NULL THEN 0 ELSE 計15金額 END) AS 計15金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計16金額 IS NULL THEN 0 ELSE 計16金額 END) AS 計16金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計17金額 IS NULL THEN 0 ELSE 計17金額 END) AS 計17金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計18金額 IS NULL THEN 0 ELSE 計18金額 END) AS 計18金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計19金額 IS NULL THEN 0 ELSE 計19金額 END) AS 計19金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計20金額 IS NULL THEN 0 ELSE 計20金額 END) AS 計20金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計21金額 IS NULL THEN 0 ELSE 計21金額 END) AS 計21金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計22金額 IS NULL THEN 0 ELSE 計22金額 END) AS 計22金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計23金額 IS NULL THEN 0 ELSE 計23金額 END) AS 計23金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計24金額 IS NULL THEN 0 ELSE 計24金額 END) AS 計24金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計25金額 IS NULL THEN 0 ELSE 計25金額 END) AS 計25金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計26金額 IS NULL THEN 0 ELSE 計26金額 END) AS 計26金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計27金額 IS NULL THEN 0 ELSE 計27金額 END) AS 計27金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計28金額 IS NULL THEN 0 ELSE 計28金額 END) AS 計28金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計29金額 IS NULL THEN 0 ELSE 計29金額 END) AS 計29金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計30金額 IS NULL THEN 0 ELSE 計30金額 END) AS 計30金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計31金額 IS NULL THEN 0 ELSE 計31金額 END) AS 計31金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計32金額 IS NULL THEN 0 ELSE 計32金額 END) AS 計32金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計33金額 IS NULL THEN 0 ELSE 計33金額 END) AS 計33金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計34金額 IS NULL THEN 0 ELSE 計34金額 END) AS 計34金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計35金額 IS NULL THEN 0 ELSE 計35金額 END) AS 計35金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計36金額 IS NULL THEN 0 ELSE 計36金額 END) AS 計36金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計37金額 IS NULL THEN 0 ELSE 計37金額 END) AS 計37金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計38金額 IS NULL THEN 0 ELSE 計38金額 END) AS 計38金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計39金額 IS NULL THEN 0 ELSE 計39金額 END) AS 計39金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計40金額 IS NULL THEN 0 ELSE 計40金額 END) AS 計40金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計41金額 IS NULL THEN 0 ELSE 計41金額 END) AS 計41金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計42金額 IS NULL THEN 0 ELSE 計42金額 END) AS 計42金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計43金額 IS NULL THEN 0 ELSE 計43金額 END) AS 計43金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計44金額 IS NULL THEN 0 ELSE 計44金額 END) AS 計44金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計45金額 IS NULL THEN 0 ELSE 計45金額 END) AS 計45金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計46金額 IS NULL THEN 0 ELSE 計46金額 END) AS 計46金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計47金額 IS NULL THEN 0 ELSE 計47金額 END) AS 計47金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計48金額 IS NULL THEN 0 ELSE 計48金額 END) AS 計48金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計49金額 IS NULL THEN 0 ELSE 計49金額 END) AS 計49金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計50金額 IS NULL THEN 0 ELSE 計50金額 END) AS 計50金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計51金額 IS NULL THEN 0 ELSE 計51金額 END) AS 計51金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計52金額 IS NULL THEN 0 ELSE 計52金額 END) AS 計52金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計53金額 IS NULL THEN 0 ELSE 計53金額 END) AS 計53金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計54金額 IS NULL THEN 0 ELSE 計54金額 END) AS 計54金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計55金額 IS NULL THEN 0 ELSE 計55金額 END) AS 計55金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計56金額 IS NULL THEN 0 ELSE 計56金額 END) AS 計56金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計57金額 IS NULL THEN 0 ELSE 計57金額 END) AS 計57金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計58金額 IS NULL THEN 0 ELSE 計58金額 END) AS 計58金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計59金額 IS NULL THEN 0 ELSE 計59金額 END) AS 計59金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計60金額 IS NULL THEN 0 ELSE 計60金額 END) AS 計60金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計61金額 IS NULL THEN 0 ELSE 計61金額 END) AS 計61金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計62金額 IS NULL THEN 0 ELSE 計62金額 END) AS 計62金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計63金額 IS NULL THEN 0 ELSE 計63金額 END) AS 計63金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計64金額 IS NULL THEN 0 ELSE 計64金額 END) AS 計64金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計65金額 IS NULL THEN 0 ELSE 計65金額 END) AS 計65金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計66金額 IS NULL THEN 0 ELSE 計66金額 END) AS 計66金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計67金額 IS NULL THEN 0 ELSE 計67金額 END) AS 計67金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計68金額 IS NULL THEN 0 ELSE 計68金額 END) AS 計68金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計69金額 IS NULL THEN 0 ELSE 計69金額 END) AS 計69金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計70金額 IS NULL THEN 0 ELSE 計70金額 END) AS 計70金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計71金額 IS NULL THEN 0 ELSE 計71金額 END) AS 計71金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計72金額 IS NULL THEN 0 ELSE 計72金額 END) AS 計72金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計73金額 IS NULL THEN 0 ELSE 計73金額 END) AS 計73金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計74金額 IS NULL THEN 0 ELSE 計74金額 END) AS 計74金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計75金額 IS NULL THEN 0 ELSE 計75金額 END) AS 計75金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計76金額 IS NULL THEN 0 ELSE 計76金額 END) AS 計76金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計77金額 IS NULL THEN 0 ELSE 計77金額 END) AS 計77金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計78金額 IS NULL THEN 0 ELSE 計78金額 END) AS 計78金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計79金額 IS NULL THEN 0 ELSE 計79金額 END) AS 計79金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計80金額 IS NULL THEN 0 ELSE 計80金額 END) AS 計80金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計81金額 IS NULL THEN 0 ELSE 計81金額 END) AS 計81金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計82金額 IS NULL THEN 0 ELSE 計82金額 END) AS 計82金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計83金額 IS NULL THEN 0 ELSE 計83金額 END) AS 計83金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計84金額 IS NULL THEN 0 ELSE 計84金額 END) AS 計84金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計85金額 IS NULL THEN 0 ELSE 計85金額 END) AS 計85金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計86金額 IS NULL THEN 0 ELSE 計86金額 END) AS 計86金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計87金額 IS NULL THEN 0 ELSE 計87金額 END) AS 計87金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計88金額 IS NULL THEN 0 ELSE 計88金額 END) AS 計88金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計89金額 IS NULL THEN 0 ELSE 計89金額 END) AS 計89金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計90金額 IS NULL THEN 0 ELSE 計90金額 END) AS 計90金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計91金額 IS NULL THEN 0 ELSE 計91金額 END) AS 計91金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計92金額 IS NULL THEN 0 ELSE 計92金額 END) AS 計92金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計93金額 IS NULL THEN 0 ELSE 計93金額 END) AS 計93金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計94金額 IS NULL THEN 0 ELSE 計94金額 END) AS 計94金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計95金額 IS NULL THEN 0 ELSE 計95金額 END) AS 計95金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計96金額 IS NULL THEN 0 ELSE 計96金額 END) AS 計96金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計97金額 IS NULL THEN 0 ELSE 計97金額 END) AS 計97金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計98金額 IS NULL THEN 0 ELSE 計98金額 END) AS 計98金額 "
	agstrSql = agstrSql & "            , SUM(CASE WHEN 計99金額 IS NULL THEN 0 ELSE 計99金額 END) AS 計99金額 "
	agstrSql = agstrSql & "         FROM " & apstrUriageF_Sub
    '------日計---------A_日別売上F2----------
    agstrSql = agstrSql & "         LEFT JOIN " & apstrUriageF2_Sub
    agstrSql = agstrSql & "           ON " & apstrUriageF & ".企業CD = " & apstrUriageF2 & ".企業CD "
	agstrSql = agstrSql & "          AND " & apstrUriageF & ".店舗CD = " & apstrUriageF2 & ".店舗CD "
	If CLng(agintJyoken) = 3 Then
		agstrSql = agstrSql & "      AND " & apstrUriageF & ".売上日 = " & apstrUriageF2 & ".売上日 "
	Else
		agstrSql = agstrSql & "      AND " & apstrUriageF & ".売上年月 = " & apstrUriageF2 & ".売上年月 "
	End If
    '-----------------------------------------
	agstrSql = agstrSql & "         LEFT JOIN " & apstrUriageMF_Sub
	agstrSql = agstrSql & "           ON " & apstrUriageF & ".企業CD = " & apstrUriageMF & ".企業CD "
	agstrSql = agstrSql & "          AND " & apstrUriageF & ".店舗CD = " & apstrUriageMF & ".店舗CD "
	If CLng(agintJyoken) = 3 Then
		agstrSql = agstrSql & "      AND " & apstrUriageF & ".売上日 = " & apstrUriageMF & ".売上日 "
	Else
		agstrSql = agstrSql & "      AND " & apstrUriageF & ".売上年月 = " & apstrUriageMF & ".売上年月 "
	End If
    	agstrSql = agstrSql & "         LEFT JOIN " & apstrUriageMF2_Sub
	agstrSql = agstrSql & "           ON " & apstrUriageF & ".企業CD = " & apstrUriageMF2 & ".企業CD "
	agstrSql = agstrSql & "          AND " & apstrUriageF & ".店舗CD = " & apstrUriageMF2 & ".店舗CD "
	If CLng(agintJyoken) = 3 Then
		agstrSql = agstrSql & "      AND " & apstrUriageF & ".売上日 = " & apstrUriageMF2 & ".売上日 "
	Else
		agstrSql = agstrSql & "      AND " & apstrUriageF & ".売上年月 = " & apstrUriageMF2 & ".売上年月 "
	End If
    agstrSql = agstrSql & "        INNER JOIN " & xTenpoMSQL
	agstrSql = agstrSql & "           ON " & apstrUriageF & ".企業CD = M_店舗.企業CD "
	agstrSql = agstrSql & "          AND " & apstrUriageF & ".店舗CD = M_店舗.店舗CD "
	agstrSql = agstrSql & "        WHERE " & apstrUriageF & ".企業CD = " & aplngSelKigyoCd
	agstrSql = agstrSql &                apstrWhereDateU
	agstrSql = agstrSql & "        GROUP BY " & apstrUriageF & ".企業CD "
	agstrSql = agstrSql & "                ," & apstrUriageF & ".店舗CD "
	'  日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
	If (agintJyoken = 3) And (agstrDateF = agstrDateT) Then
		agstrSql = agstrSql & "            ," & apstrUriageF & ".売上日 "
	End If
	agstrSql = agstrSql & "      ) AS WA_売上F "
	agstrSql = agstrSql & "    ON " & apstrUriageF & ".企業CD = WA_売上F.企業CD "
	agstrSql = agstrSql & "   AND " & apstrUriageF & ".店舗CD = WA_売上F.店舗CD "
	'  日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
	If (agintJyoken = 3) And (agstrDateF = agstrDateT) Then
		agstrSql = agstrSql & "AND " & apstrUriageF & ".売上日 = WA_売上F.売上日 "
	End If
	'◇ 昇順 ◇
	agstrSql = agstrSql & "ORDER BY " & apstrUriageF & ".店舗CD"

    If agintRuikeiFlg = 1 Then
	    '◆ SQL文作成（累計） ◆
        '◇ 更新項目 ◇
        agstrSql2 = "UPDATE SVA_売上日報 SET "
        agstrSql2 = agstrSql2 & " SVA_売上日報.R総売上 = 更新対象.R総売上 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R割引件数 = 更新対象.R割引件数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R割引金額 = 更新対象.R割引金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R値引件数 = 更新対象.R値引件数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R値引金額 = 更新対象.R値引金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R販促券件数 = 更新対象.R販促券件数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R販促券金額 = 更新対象.R販促券金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.Rｻｰﾋﾞｽ料 = 更新対象.Rｻｰﾋﾞｽ料 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R純売上 = 更新対象.R純売上 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R外税対象売上 = 更新対象.R外税対象売上 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R外税対象売上_標準税率分 = 更新対象.R外税対象売上_標準税率分 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R外税対象売上_軽減税率分 = 更新対象.R外税対象売上_軽減税率分 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R内税対象売上 = 更新対象.R内税対象売上 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R内税対象売上_標準税率分 = 更新対象.R内税対象売上_標準税率分 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R内税対象売上_軽減税率分 = 更新対象.R内税対象売上_軽減税率分 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R非課税対象売上 = 更新対象.R非課税対象売上 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R消費税 = 更新対象.R消費税 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R消費税_標準税率分 = 更新対象.R消費税_標準税率分 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R消費税_軽減税率分 = 更新対象.R消費税_軽減税率分 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R内税消費税 = 更新対象.R内税消費税 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R内税消費税_標準税率分 = 更新対象.R内税消費税_標準税率分 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R内税消費税_軽減税率分 = 更新対象.R内税消費税_軽減税率分 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R組数 = 更新対象.R組数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R客数 = 更新対象.R客数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R現金売上件数 = 更新対象.R現金売上件数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R現金売上金額 = 更新対象.R現金売上金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.Rｸﾚｼﾞｯﾄ売上件数 = 更新対象.Rｸﾚｼﾞｯﾄ売上件数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.Rｸﾚｼﾞｯﾄ売上金額 = 更新対象.Rｸﾚｼﾞｯﾄ売上金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R金券売上件数 = 更新対象.R金券売上件数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R金券売上金額 = 更新対象.R金券売上金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.Rｸｰﾎﾟﾝ売上釣銭あり件数 = 更新対象.Rｸｰﾎﾟﾝ売上釣銭あり件数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.Rｸｰﾎﾟﾝ売上釣銭あり金額 = 更新対象.Rｸｰﾎﾟﾝ売上釣銭あり金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.Rｸｰﾎﾟﾝ売上釣銭なし件数 = 更新対象.Rｸｰﾎﾟﾝ売上釣銭なし件数 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.Rｸｰﾎﾟﾝ売上釣銭なし金額 = 更新対象.Rｸｰﾎﾟﾝ売上釣銭なし金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R掛売売上件数 = 更新対象.R掛売売上件数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R掛売売上金額 = 更新対象.R掛売売上金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R端数値引件数 = 更新対象.R端数値引件数 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R端数値引金額 = 更新対象.R端数値引金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R戻し件数 = 更新対象.R戻し件数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R戻し金額 = 更新対象.R戻し金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R訂正件数 = 更新対象.R訂正件数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R訂正金額 = 更新対象.R訂正金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R準備金 = 更新対象.R準備金 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R入金件数 = 更新対象.R入金件数 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R入金金額 = 更新対象.R入金金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R出金件数 = 更新対象.R出金件数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R出金金額 = 更新対象.R出金金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R返金件数 = 更新対象.R返金件数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R返金金額 = 更新対象.R返金金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.Rﾚｼﾞ残高 = 更新対象.Rﾚｼﾞ残高 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R銀行入金額 = 更新対象.R銀行入金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R釣銭回収額 = 更新対象.R釣銭回収額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R過不足 = 更新対象.R過不足 "

        If agintJyoken = 3 Then
            agstrSql2 = agstrSql2 & ",SVA_売上日報.R仕入準備金 = 更新対象.R仕入準備金 "
            agstrSql2 = agstrSql2 & ",SVA_売上日報.R仕入金 = 更新対象.R仕入金 "
            agstrSql2 = agstrSql2 & ",SVA_売上日報.R繰越準備金 = 更新対象.R繰越準備金 "
            agstrSql2 = agstrSql2 & ",SVA_売上日報.R入金後過不足 = 更新対象.R入金後過不足 "
        Else
            agstrSql2 = agstrSql2 & ",SVA_売上日報.R仕入準備金 = NULL "
            agstrSql2 = agstrSql2 & ",SVA_売上日報.R仕入金 = NULL "
            agstrSql2 = agstrSql2 & ",SVA_売上日報.R繰越準備金 = NULL "
            agstrSql2 = agstrSql2 & ",SVA_売上日報.R入金後過不足 = NULL "
        End If

        agstrSql2 = agstrSql2 & ",SVA_売上日報.R値引後売上 = 更新対象.R値引後売上 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R合計 = 更新対象.R合計 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.Rｸｰﾎﾟﾝ差額 = 更新対象.Rｸｰﾎﾟﾝ差額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R理論残高 = 更新対象.R理論残高 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R有効日数 = 更新対象.R有効日数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R客数予算 = 更新対象.R客数予算 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R売上予算 = 更新対象.R売上予算 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R実労働時間 = 更新対象.R実労働時間 " 

        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計0回数 = 更新対象.R計0回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計0金額 = 更新対象.R計0金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計1回数 = 更新対象.R計1回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計1金額 = 更新対象.R計1金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計2回数 = 更新対象.R計2回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計2金額 = 更新対象.R計2金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計3回数 = 更新対象.R計3回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計3金額 = 更新対象.R計3金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計4回数 = 更新対象.R計4回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計4金額 = 更新対象.R計4金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計5回数 = 更新対象.R計5回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計5金額 = 更新対象.R計5金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計6回数 = 更新対象.R計6回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計6金額 = 更新対象.R計6金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計7回数 = 更新対象.R計7回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計7金額 = 更新対象.R計7金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計8回数 = 更新対象.R計8回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計8金額 = 更新対象.R計8金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計9回数 = 更新対象.R計9回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計9金額 = 更新対象.R計9金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計10回数 = 更新対象.R計10回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計10金額 = 更新対象.R計10金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計11回数 = 更新対象.R計11回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計11金額 = 更新対象.R計11金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計12回数 = 更新対象.R計12回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計12金額 = 更新対象.R計12金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計13回数 = 更新対象.R計13回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計13金額 = 更新対象.R計13金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計14回数 = 更新対象.R計14回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計14金額 = 更新対象.R計14金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計15回数 = 更新対象.R計15回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計15金額 = 更新対象.R計15金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計16回数 = 更新対象.R計16回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計16金額 = 更新対象.R計16金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計17回数 = 更新対象.R計17回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計17金額 = 更新対象.R計17金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計18回数 = 更新対象.R計18回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計18金額 = 更新対象.R計18金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計19回数 = 更新対象.R計19回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計19金額 = 更新対象.R計19金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計20回数 = 更新対象.R計20回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計20金額 = 更新対象.R計20金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計21回数 = 更新対象.R計21回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計21金額 = 更新対象.R計21金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計22回数 = 更新対象.R計22回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計22金額 = 更新対象.R計22金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計23回数 = 更新対象.R計23回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計23金額 = 更新対象.R計23金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計24回数 = 更新対象.R計24回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計24金額 = 更新対象.R計24金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計25回数 = 更新対象.R計25回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計25金額 = 更新対象.R計25金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計26回数 = 更新対象.R計26回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計26金額 = 更新対象.R計26金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計27回数 = 更新対象.R計27回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計27金額 = 更新対象.R計27金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計28回数 = 更新対象.R計28回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計28金額 = 更新対象.R計28金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計29回数 = 更新対象.R計29回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計29金額 = 更新対象.R計29金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計30回数 = 更新対象.R計30回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計30金額 = 更新対象.R計30金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計31回数 = 更新対象.R計31回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計31金額 = 更新対象.R計31金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計32回数 = 更新対象.R計32回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計32金額 = 更新対象.R計32金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計33回数 = 更新対象.R計33回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計33金額 = 更新対象.R計33金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計34回数 = 更新対象.R計34回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計34金額 = 更新対象.R計34金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計35回数 = 更新対象.R計35回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計35金額 = 更新対象.R計35金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計36回数 = 更新対象.R計36回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計36金額 = 更新対象.R計36金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計37回数 = 更新対象.R計37回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計37金額 = 更新対象.R計37金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計38回数 = 更新対象.R計38回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計38金額 = 更新対象.R計38金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計39回数 = 更新対象.R計39回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計39金額 = 更新対象.R計39金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計40回数 = 更新対象.R計40回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計40金額 = 更新対象.R計40金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計41回数 = 更新対象.R計41回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計41金額 = 更新対象.R計41金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計42回数 = 更新対象.R計42回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計42金額 = 更新対象.R計42金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計43回数 = 更新対象.R計43回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計43金額 = 更新対象.R計43金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計44回数 = 更新対象.R計44回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計44金額 = 更新対象.R計44金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計45回数 = 更新対象.R計45回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計45金額 = 更新対象.R計45金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計46回数 = 更新対象.R計46回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計46金額 = 更新対象.R計46金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計47回数 = 更新対象.R計47回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計47金額 = 更新対象.R計47金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計48回数 = 更新対象.R計48回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計48金額 = 更新対象.R計48金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計49回数 = 更新対象.R計49回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計49金額 = 更新対象.R計49金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計50回数 = 更新対象.R計50回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計50金額 = 更新対象.R計50金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計51回数 = 更新対象.R計51回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計51金額 = 更新対象.R計51金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計52回数 = 更新対象.R計52回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計52金額 = 更新対象.R計52金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計53回数 = 更新対象.R計53回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計53金額 = 更新対象.R計53金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計54回数 = 更新対象.R計54回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計54金額 = 更新対象.R計54金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計55回数 = 更新対象.R計55回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計55金額 = 更新対象.R計55金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計56回数 = 更新対象.R計56回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計56金額 = 更新対象.R計56金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計57回数 = 更新対象.R計57回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計57金額 = 更新対象.R計57金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計58回数 = 更新対象.R計58回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計58金額 = 更新対象.R計58金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計59回数 = 更新対象.R計59回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計59金額 = 更新対象.R計59金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計60回数 = 更新対象.R計60回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計60金額 = 更新対象.R計60金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計61回数 = 更新対象.R計61回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計61金額 = 更新対象.R計61金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計62回数 = 更新対象.R計62回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計62金額 = 更新対象.R計62金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計63回数 = 更新対象.R計63回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計63金額 = 更新対象.R計63金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計64回数 = 更新対象.R計64回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計64金額 = 更新対象.R計64金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計65回数 = 更新対象.R計65回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計65金額 = 更新対象.R計65金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計66回数 = 更新対象.R計66回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計66金額 = 更新対象.R計66金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計67回数 = 更新対象.R計67回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計67金額 = 更新対象.R計67金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計68回数 = 更新対象.R計68回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計68金額 = 更新対象.R計68金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計69回数 = 更新対象.R計69回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計69金額 = 更新対象.R計69金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計70回数 = 更新対象.R計70回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計70金額 = 更新対象.R計70金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計71回数 = 更新対象.R計71回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計71金額 = 更新対象.R計71金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計72回数 = 更新対象.R計72回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計72金額 = 更新対象.R計72金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計73回数 = 更新対象.R計73回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計73金額 = 更新対象.R計73金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計74回数 = 更新対象.R計74回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計74金額 = 更新対象.R計74金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計75回数 = 更新対象.R計75回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計75金額 = 更新対象.R計75金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計76回数 = 更新対象.R計76回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計76金額 = 更新対象.R計76金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計77回数 = 更新対象.R計77回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計77金額 = 更新対象.R計77金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計78回数 = 更新対象.R計78回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計78金額 = 更新対象.R計78金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計79回数 = 更新対象.R計79回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計79金額 = 更新対象.R計79金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計80回数 = 更新対象.R計80回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計80金額 = 更新対象.R計80金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計81回数 = 更新対象.R計81回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計81金額 = 更新対象.R計81金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計82回数 = 更新対象.R計82回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計82金額 = 更新対象.R計82金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計83回数 = 更新対象.R計83回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計83金額 = 更新対象.R計83金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計84回数 = 更新対象.R計84回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計84金額 = 更新対象.R計84金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計85回数 = 更新対象.R計85回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計85金額 = 更新対象.R計85金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計86回数 = 更新対象.R計86回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計86金額 = 更新対象.R計86金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計87回数 = 更新対象.R計87回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計87金額 = 更新対象.R計87金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計88回数 = 更新対象.R計88回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計88金額 = 更新対象.R計88金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計89回数 = 更新対象.R計89回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計89金額 = 更新対象.R計89金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計90回数 = 更新対象.R計90回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計90金額 = 更新対象.R計90金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計91回数 = 更新対象.R計91回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計91金額 = 更新対象.R計91金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計92回数 = 更新対象.R計92回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計92金額 = 更新対象.R計92金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計93回数 = 更新対象.R計93回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計93金額 = 更新対象.R計93金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計94回数 = 更新対象.R計94回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計94金額 = 更新対象.R計94金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計95回数 = 更新対象.R計95回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計95金額 = 更新対象.R計95金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計96回数 = 更新対象.R計96回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計96金額 = 更新対象.R計96金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計97回数 = 更新対象.R計97回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計97金額 = 更新対象.R計97金額 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計98回数 = 更新対象.R計98回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計98金額 = 更新対象.R計98金額 " 
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計99回数 = 更新対象.R計99回数 "
        agstrSql2 = agstrSql2 & ",SVA_売上日報.R計99金額 = 更新対象.R計99金額 "

        agstrSql2 = agstrSql2 & ",SVA_売上日報.R値割引税 = 更新対象.R値割引税 " 

	    agstrSql2 = agstrSql2 & ",SVA_売上日報.Rﾊﾝﾃﾞｨﾒﾆｭｰ取消件数 = 更新対象.Rﾊﾝﾃﾞｨﾒﾆｭｰ取消件数 "
	    agstrSql2 = agstrSql2 & ",SVA_売上日報.Rﾊﾝﾃﾞｨﾒﾆｭｰ取消金額 = 更新対象.Rﾊﾝﾃﾞｨﾒﾆｭｰ取消金額 "
	    agstrSql2 = agstrSql2 & ",SVA_売上日報.R会計前一括取消件数 = 更新対象.R会計前一括取消件数 "
	    agstrSql2 = agstrSql2 & ",SVA_売上日報.R会計前一括取消金額 = 更新対象.R会計前一括取消金額 " 
    
        agstrSql2 = agstrSql2 & "FROM SVA_売上日報 INNER JOIN "

        agstrSql2 = agstrSql2 & "(SELECT DISTINCT "

        '◇ SELECT項目 ◇
        agstrSql2 = agstrSql2 & "'" & SESSION.SessionID & "' AS SESSIONID"
        agstrSql2 = agstrSql2 & ",'" & pNow & "' AS 作成日時"
        agstrSql2 = agstrSql2 & "," & apstrUriageF & ".企業CD "
        agstrSql2 = agstrSql2 & "," & apstrUriageF & ".店舗CD "

        agstrSql2 = agstrSql2 & " , WA_R売上F.R総売上 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R割引件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R割引金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R値引件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R値引金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R販促券件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R販促券金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.Rｻｰﾋﾞｽ料 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R純売上 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R外税対象売上 "
	    agstrSql2 = agstrSql2 & " , ISNULL(WA_R売上F.R外税対象売上_標準税率分,0) AS R外税対象売上_標準税率分 "
	    agstrSql2 = agstrSql2 & " , ISNULL(WA_R売上F.R外税対象売上_軽減税率分,0) AS R外税対象売上_軽減税率分 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R内税対象売上 "
	    agstrSql2 = agstrSql2 & " , ISNULL(WA_R売上F.R内税対象売上_標準税率分,0) AS R内税対象売上_標準税率分 "
	    agstrSql2 = agstrSql2 & " , ISNULL(WA_R売上F.R内税対象売上_軽減税率分,0) AS R内税対象売上_軽減税率分 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R非課税対象売上 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R消費税 "
	    agstrSql2 = agstrSql2 & " , ISNULL(WA_R売上F.R消費税_標準税率分,0) AS R消費税_標準税率分 "
	    agstrSql2 = agstrSql2 & " , ISNULL(WA_R売上F.R消費税_軽減税率分,0) AS R消費税_軽減税率分 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R内税消費税 "
	    agstrSql2 = agstrSql2 & " , ISNULL(WA_R売上F.R内税消費税_標準税率分,0) AS R内税消費税_標準税率分 "
	    agstrSql2 = agstrSql2 & " , ISNULL(WA_R売上F.R内税消費税_軽減税率分,0) AS R内税消費税_軽減税率分 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R組数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R客数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R現金売上件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R現金売上金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.Rｸﾚｼﾞｯﾄ売上件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.Rｸﾚｼﾞｯﾄ売上金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R金券売上件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R金券売上金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭あり件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭あり金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭なし件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭なし金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R掛売売上件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R掛売売上金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R端数値引件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R端数値引金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R戻し件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R戻し金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R訂正件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R訂正金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R準備金 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R入金件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R入金金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R出金件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R出金金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R返金件数 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R返金金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.Rﾚｼﾞ残高 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R銀行入金額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R釣銭回収額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R過不足 "

        If agintJyoken = 3 Then
	        agstrSql2 = agstrSql2 & " , " & apstrSQL3
        End If

	    agstrSql2 = agstrSql2 & " , WA_R売上F.R値引後売上 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R合計 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.Rｸｰﾎﾟﾝ差額 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R理論残高 "
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R有効日数 "
	    agstrSql2 = agstrSql2 & " , 0 AS R客数予算 "
	    agstrSql2 = agstrSql2 & " , 0 AS R売上予算 "
	    agstrSql2 = agstrSql2 & " , 0 AS R実労働時間 "

	    agstrSql2 = agstrSql2 & " , R計0回数 "
	    agstrSql2 = agstrSql2 & " , R計0金額 "
	    agstrSql2 = agstrSql2 & " , R計1回数 "
	    agstrSql2 = agstrSql2 & " , R計1金額 "
	    agstrSql2 = agstrSql2 & " , R計2回数 "
	    agstrSql2 = agstrSql2 & " , R計2金額 "
	    agstrSql2 = agstrSql2 & " , R計3回数 "
	    agstrSql2 = agstrSql2 & " , R計3金額 "
	    agstrSql2 = agstrSql2 & " , R計4回数 "
	    agstrSql2 = agstrSql2 & " , R計4金額 "
	    agstrSql2 = agstrSql2 & " , R計5回数 "
	    agstrSql2 = agstrSql2 & " , R計5金額 "
	    agstrSql2 = agstrSql2 & " , R計6回数 "
	    agstrSql2 = agstrSql2 & " , R計6金額 "
	    agstrSql2 = agstrSql2 & " , R計7回数 "
	    agstrSql2 = agstrSql2 & " , R計7金額 "
	    agstrSql2 = agstrSql2 & " , R計8回数 "
	    agstrSql2 = agstrSql2 & " , R計8金額 "
	    agstrSql2 = agstrSql2 & " , R計9回数 "
	    agstrSql2 = agstrSql2 & " , R計9金額 "
	    agstrSql2 = agstrSql2 & " , R計10回数 "
	    agstrSql2 = agstrSql2 & " , R計10金額 "
	    agstrSql2 = agstrSql2 & " , R計11回数 "
	    agstrSql2 = agstrSql2 & " , R計11金額 "
	    agstrSql2 = agstrSql2 & " , R計12回数 "
	    agstrSql2 = agstrSql2 & " , R計12金額 "
	    agstrSql2 = agstrSql2 & " , R計13回数 "
	    agstrSql2 = agstrSql2 & " , R計13金額 "
	    agstrSql2 = agstrSql2 & " , R計14回数 "
	    agstrSql2 = agstrSql2 & " , R計14金額 "
	    agstrSql2 = agstrSql2 & " , R計15回数 "
	    agstrSql2 = agstrSql2 & " , R計15金額 "
	    agstrSql2 = agstrSql2 & " , R計16回数 "
	    agstrSql2 = agstrSql2 & " , R計16金額 "
	    agstrSql2 = agstrSql2 & " , R計17回数 "
	    agstrSql2 = agstrSql2 & " , R計17金額 "
	    agstrSql2 = agstrSql2 & " , R計18回数 "
	    agstrSql2 = agstrSql2 & " , R計18金額 "
	    agstrSql2 = agstrSql2 & " , R計19回数 "
	    agstrSql2 = agstrSql2 & " , R計19金額 "
	    agstrSql2 = agstrSql2 & " , R計20回数 "
	    agstrSql2 = agstrSql2 & " , R計20金額 "
	    agstrSql2 = agstrSql2 & " , R計21回数 "
	    agstrSql2 = agstrSql2 & " , R計21金額 "
	    agstrSql2 = agstrSql2 & " , R計22回数 "
	    agstrSql2 = agstrSql2 & " , R計22金額 "
	    agstrSql2 = agstrSql2 & " , R計23回数 "
	    agstrSql2 = agstrSql2 & " , R計23金額 "
	    agstrSql2 = agstrSql2 & " , R計24回数 "
	    agstrSql2 = agstrSql2 & " , R計24金額 "
	    agstrSql2 = agstrSql2 & " , R計25回数 "
	    agstrSql2 = agstrSql2 & " , R計25金額 "
	    agstrSql2 = agstrSql2 & " , R計26回数 "
	    agstrSql2 = agstrSql2 & " , R計26金額 "
	    agstrSql2 = agstrSql2 & " , R計27回数 "
	    agstrSql2 = agstrSql2 & " , R計27金額 "
	    agstrSql2 = agstrSql2 & " , R計28回数 "
	    agstrSql2 = agstrSql2 & " , R計28金額 "
	    agstrSql2 = agstrSql2 & " , R計29回数 "
	    agstrSql2 = agstrSql2 & " , R計29金額 "
	    agstrSql2 = agstrSql2 & " , R計30回数 "
	    agstrSql2 = agstrSql2 & " , R計30金額 "
	    agstrSql2 = agstrSql2 & " , R計31回数 "
	    agstrSql2 = agstrSql2 & " , R計31金額 "
	    agstrSql2 = agstrSql2 & " , R計32回数 "
	    agstrSql2 = agstrSql2 & " , R計32金額 "
	    agstrSql2 = agstrSql2 & " , R計33回数 "
	    agstrSql2 = agstrSql2 & " , R計33金額 "
	    agstrSql2 = agstrSql2 & " , R計34回数 "
	    agstrSql2 = agstrSql2 & " , R計34金額 "
	    agstrSql2 = agstrSql2 & " , R計35回数 "
	    agstrSql2 = agstrSql2 & " , R計35金額 "
	    agstrSql2 = agstrSql2 & " , R計36回数 "
	    agstrSql2 = agstrSql2 & " , R計36金額 "
	    agstrSql2 = agstrSql2 & " , R計37回数 "
	    agstrSql2 = agstrSql2 & " , R計37金額 "
	    agstrSql2 = agstrSql2 & " , R計38回数 "
	    agstrSql2 = agstrSql2 & " , R計38金額 "
	    agstrSql2 = agstrSql2 & " , R計39回数 "
	    agstrSql2 = agstrSql2 & " , R計39金額 "
	    agstrSql2 = agstrSql2 & " , R計40回数 "
	    agstrSql2 = agstrSql2 & " , R計40金額 "
	    agstrSql2 = agstrSql2 & " , R計41回数 "
	    agstrSql2 = agstrSql2 & " , R計41金額 "
	    agstrSql2 = agstrSql2 & " , R計42回数 "
	    agstrSql2 = agstrSql2 & " , R計42金額 "
	    agstrSql2 = agstrSql2 & " , R計43回数 "
	    agstrSql2 = agstrSql2 & " , R計43金額 "
	    agstrSql2 = agstrSql2 & " , R計44回数 "
	    agstrSql2 = agstrSql2 & " , R計44金額 "
	    agstrSql2 = agstrSql2 & " , R計45回数 "
	    agstrSql2 = agstrSql2 & " , R計45金額 "
	    agstrSql2 = agstrSql2 & " , R計46回数 "
	    agstrSql2 = agstrSql2 & " , R計46金額 "
	    agstrSql2 = agstrSql2 & " , R計47回数 "
	    agstrSql2 = agstrSql2 & " , R計47金額 "
	    agstrSql2 = agstrSql2 & " , R計48回数 "
	    agstrSql2 = agstrSql2 & " , R計48金額 "
	    agstrSql2 = agstrSql2 & " , R計49回数 "
	    agstrSql2 = agstrSql2 & " , R計49金額 "
	    agstrSql2 = agstrSql2 & " , R計50回数 "
	    agstrSql2 = agstrSql2 & " , R計50金額 "
	    agstrSql2 = agstrSql2 & " , R計51回数 "
	    agstrSql2 = agstrSql2 & " , R計51金額 "
	    agstrSql2 = agstrSql2 & " , R計52回数 "
	    agstrSql2 = agstrSql2 & " , R計52金額 "
	    agstrSql2 = agstrSql2 & " , R計53回数 "
	    agstrSql2 = agstrSql2 & " , R計53金額 "
	    agstrSql2 = agstrSql2 & " , R計54回数 "
	    agstrSql2 = agstrSql2 & " , R計54金額 "
	    agstrSql2 = agstrSql2 & " , R計55回数 "
	    agstrSql2 = agstrSql2 & " , R計55金額 "
	    agstrSql2 = agstrSql2 & " , R計56回数 "
	    agstrSql2 = agstrSql2 & " , R計56金額 "
	    agstrSql2 = agstrSql2 & " , R計57回数 "
	    agstrSql2 = agstrSql2 & " , R計57金額 "
	    agstrSql2 = agstrSql2 & " , R計58回数 "
	    agstrSql2 = agstrSql2 & " , R計58金額 "
	    agstrSql2 = agstrSql2 & " , R計59回数 "
	    agstrSql2 = agstrSql2 & " , R計59金額 "
	    agstrSql2 = agstrSql2 & " , R計60回数 "
	    agstrSql2 = agstrSql2 & " , R計60金額 "
	    agstrSql2 = agstrSql2 & " , R計61回数 "
	    agstrSql2 = agstrSql2 & " , R計61金額 "
	    agstrSql2 = agstrSql2 & " , R計62回数 "
	    agstrSql2 = agstrSql2 & " , R計62金額 "
	    agstrSql2 = agstrSql2 & " , R計63回数 "
	    agstrSql2 = agstrSql2 & " , R計63金額 "
	    agstrSql2 = agstrSql2 & " , R計64回数 "
	    agstrSql2 = agstrSql2 & " , R計64金額 "
	    agstrSql2 = agstrSql2 & " , R計65回数 "
	    agstrSql2 = agstrSql2 & " , R計65金額 "
	    agstrSql2 = agstrSql2 & " , R計66回数 "
	    agstrSql2 = agstrSql2 & " , R計66金額 "
	    agstrSql2 = agstrSql2 & " , R計67回数 "
	    agstrSql2 = agstrSql2 & " , R計67金額 "
	    agstrSql2 = agstrSql2 & " , R計68回数 "
	    agstrSql2 = agstrSql2 & " , R計68金額 "
	    agstrSql2 = agstrSql2 & " , R計69回数 "
	    agstrSql2 = agstrSql2 & " , R計69金額 "
	    agstrSql2 = agstrSql2 & " , R計70回数 "
	    agstrSql2 = agstrSql2 & " , R計70金額 "
	    agstrSql2 = agstrSql2 & " , R計71回数 "
	    agstrSql2 = agstrSql2 & " , R計71金額 "
	    agstrSql2 = agstrSql2 & " , R計72回数 "
	    agstrSql2 = agstrSql2 & " , R計72金額 "
	    agstrSql2 = agstrSql2 & " , R計73回数 "
	    agstrSql2 = agstrSql2 & " , R計73金額 "
	    agstrSql2 = agstrSql2 & " , R計74回数 "
	    agstrSql2 = agstrSql2 & " , R計74金額 "
	    agstrSql2 = agstrSql2 & " , R計75回数 "
	    agstrSql2 = agstrSql2 & " , R計75金額 "
	    agstrSql2 = agstrSql2 & " , R計76回数 "
	    agstrSql2 = agstrSql2 & " , R計76金額 "
	    agstrSql2 = agstrSql2 & " , R計77回数 "
	    agstrSql2 = agstrSql2 & " , R計77金額 "
	    agstrSql2 = agstrSql2 & " , R計78回数 "
	    agstrSql2 = agstrSql2 & " , R計78金額 "
	    agstrSql2 = agstrSql2 & " , R計79回数 "
	    agstrSql2 = agstrSql2 & " , R計79金額 "
	    agstrSql2 = agstrSql2 & " , R計80回数 "
	    agstrSql2 = agstrSql2 & " , R計80金額 "
	    agstrSql2 = agstrSql2 & " , R計81回数 "
	    agstrSql2 = agstrSql2 & " , R計81金額 "
	    agstrSql2 = agstrSql2 & " , R計82回数 "
	    agstrSql2 = agstrSql2 & " , R計82金額 "
	    agstrSql2 = agstrSql2 & " , R計83回数 "
	    agstrSql2 = agstrSql2 & " , R計83金額 "
	    agstrSql2 = agstrSql2 & " , R計84回数 "
	    agstrSql2 = agstrSql2 & " , R計84金額 "
	    agstrSql2 = agstrSql2 & " , R計85回数 "
	    agstrSql2 = agstrSql2 & " , R計85金額 "
	    agstrSql2 = agstrSql2 & " , R計86回数 "
	    agstrSql2 = agstrSql2 & " , R計86金額 "
	    agstrSql2 = agstrSql2 & " , R計87回数 "
	    agstrSql2 = agstrSql2 & " , R計87金額 "
	    agstrSql2 = agstrSql2 & " , R計88回数 "
	    agstrSql2 = agstrSql2 & " , R計88金額 "
	    agstrSql2 = agstrSql2 & " , R計89回数 "
	    agstrSql2 = agstrSql2 & " , R計89金額 "
	    agstrSql2 = agstrSql2 & " , R計90回数 "
	    agstrSql2 = agstrSql2 & " , R計90金額 "
	    agstrSql2 = agstrSql2 & " , R計91回数 "
	    agstrSql2 = agstrSql2 & " , R計91金額 "
	    agstrSql2 = agstrSql2 & " , R計92回数 "
	    agstrSql2 = agstrSql2 & " , R計92金額 "
	    agstrSql2 = agstrSql2 & " , R計93回数 "
	    agstrSql2 = agstrSql2 & " , R計93金額 "
	    agstrSql2 = agstrSql2 & " , R計94回数 "
	    agstrSql2 = agstrSql2 & " , R計94金額 "
	    agstrSql2 = agstrSql2 & " , R計95回数 "
	    agstrSql2 = agstrSql2 & " , R計95金額 "
	    agstrSql2 = agstrSql2 & " , R計96回数 "
	    agstrSql2 = agstrSql2 & " , R計96金額 "
	    agstrSql2 = agstrSql2 & " , R計97回数 "
	    agstrSql2 = agstrSql2 & " , R計97金額 "
	    agstrSql2 = agstrSql2 & " , R計98回数 "
	    agstrSql2 = agstrSql2 & " , R計98金額 "
	    agstrSql2 = agstrSql2 & " , R計99回数 "
	    agstrSql2 = agstrSql2 & " , R計99金額 "

	    agstrSql2 = agstrSql2 & " , WA_R売上F.R値割引税 "

	    agstrSql2 = agstrSql2 & " , WA_R売上F.Rﾊﾝﾃﾞｨﾒﾆｭｰ取消件数 " 'WA_R売上F.Rﾊﾝﾃﾞｨﾒﾆｭｰ取消件数
	    agstrSql2 = agstrSql2 & " , WA_R売上F.Rﾊﾝﾃﾞｨﾒﾆｭｰ取消金額 " 'WA_R売上F.Rﾊﾝﾃﾞｨﾒﾆｭｰ取消金額
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R会計前一括取消件数 " 'WA_R売上F.R会計前一括取消件数
	    agstrSql2 = agstrSql2 & " , WA_R売上F.R会計前一括取消金額 "  'WA_R売上F.R会計前一括取消金額

        '◇ 抽出ファイル ◇
	    '売上ファイル
	    agstrSql2 = agstrSql2 & "  FROM " & apstrUriageF_Sub
	    '店舗マスタ
	    agstrSql2 = agstrSql2 & " INNER JOIN " & xTenpoMSQL
	    agstrSql2 = agstrSql2 & "    ON " & apstrUriageF & ".企業CD = M_店舗.企業CD " 
	    agstrSql2 = agstrSql2 & "   AND " & apstrUriageF & ".店舗CD = M_店舗.店舗CD "

    	    '○ 売上ファイル ○
	    agstrSql2 = agstrSql2 & "  LEFT JOIN "
	    agstrSql2 = agstrSql2 & "      (SELECT " & apstrUriageF & ".企業CD "
	    agstrSql2 = agstrSql2 & "            , " & apstrUriageF & ".店舗CD "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".総売上) AS R総売上 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".値割引税) AS R値割引税 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".割引件数) AS R割引件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".割引金額) AS R割引金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".値引件数) AS R値引件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".値引金額) AS R値引金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".販促券件数) AS R販促券件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".販促券金額) AS R販促券金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".ｻｰﾋﾞｽ料) AS Rｻｰﾋﾞｽ料 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".純売上) AS R純売上 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".外税対象売上) AS R外税対象売上 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".外税対象売上_標準税率分) AS R外税対象売上_標準税率分 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".外税対象売上_軽減税率分) AS R外税対象売上_軽減税率分 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".内税対象売上) AS R内税対象売上 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".内税対象売上_標準税率分) AS R内税対象売上_標準税率分 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".内税対象売上_軽減税率分) AS R内税対象売上_軽減税率分 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".非課税対象売上) AS R非課税対象売上 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".消費税) AS R消費税 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".消費税_標準税率分) AS R消費税_標準税率分 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".消費税_軽減税率分) AS R消費税_軽減税率分 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".内税消費税) AS R内税消費税 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".内税消費税_標準税率分) AS R内税消費税_標準税率分 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".内税消費税_軽減税率分) AS R内税消費税_軽減税率分 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".組数) AS R組数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".客数) AS R客数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".現金売上件数) AS R現金売上件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".現金売上金額) AS R現金売上金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".ｸﾚｼﾞｯﾄ売上件数) AS Rｸﾚｼﾞｯﾄ売上件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".ｸﾚｼﾞｯﾄ売上金額) AS Rｸﾚｼﾞｯﾄ売上金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".金券売上件数) AS R金券売上件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".金券売上金額) AS R金券売上金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭あり件数) AS Rｸｰﾎﾟﾝ売上釣銭あり件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭あり金額) AS Rｸｰﾎﾟﾝ売上釣銭あり金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭なし件数) AS Rｸｰﾎﾟﾝ売上釣銭なし件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭なし金額) AS Rｸｰﾎﾟﾝ売上釣銭なし金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".掛売売上件数) AS R掛売売上件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".掛売売上金額) AS R掛売売上金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".端数値引件数) AS R端数値引件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".端数値引金額) AS R端数値引金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".戻し件数) AS R戻し件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".戻し金額) AS R戻し金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".訂正件数) AS R訂正件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".訂正金額) AS R訂正金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF2 & ".ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数) AS Rﾊﾝﾃﾞｨﾒﾆｭｰ取消件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF2 & ".ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額) AS Rﾊﾝﾃﾞｨﾒﾆｭｰ取消金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF2 & ".会計前一括取消件数) AS R会計前一括取消件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF2 & ".会計前一括取消金額) AS R会計前一括取消金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".準備金) AS R準備金 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".入金件数) AS R入金件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".入金金額) AS R入金金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".出金件数) AS R出金件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".出金金額) AS R出金金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".返金件数) AS R返金件数 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".返金金額) AS R返金金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".ﾚｼﾞ残高) AS Rﾚｼﾞ残高 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".銀行入金額) AS R銀行入金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".釣銭回収額) AS R釣銭回収額 "
	    agstrSql2 = agstrSql2 & "            , SUM(" & apstrUriageF & ".過不足) AS R過不足 "
	    agstrSql2 = agstrSql2 & "            , (CASE WHEN " & apintHasuuKbn & " = 0 "
	    agstrSql2 = agstrSql2 & "                    THEN SUM([総売上]-[割引金額]-[値引金額]-[販促券金額]) "
	    agstrSql2 = agstrSql2 & "                    ELSE SUM([総売上]-[割引金額]-[値引金額]-[販促券金額]-[端数値引金額]) END) AS R値引後売上 "
	    'Rev 13.9.3 edit 合計は端数値引は加味しない（純売上に既に加味されているので）
	    'agstrSql2 = agstrSql2 & "            , (CASE WHEN " & apintHasuuKbn & " = 0 "
	    '                                          --- ▼ 値割引税は合計に含まない ---
	    'agstrSql2 = agstrSql2 & "                    THEN SUM([純売上]+[消費税]) "
	    'agstrSql2 = agstrSql2 & "                    ELSE SUM([純売上]+[消費税]-[端数値引金額]) END) AS R合計 "
	    '                                          --- ▲ ---
	    agstrSql2 = agstrSql2 & "            , SUM([純売上]+[消費税]) AS R合計 "

	    agstrSql2 = agstrSql2 & "            , 0 AS Rｸｰﾎﾟﾝ差額 "
	    agstrSql2 = agstrSql2 & "            , SUM([準備金]+[現金売上金額]+[入金金額]-[出金金額]-[返金金額]) AS R理論残高 "
	    If (agintJyoken = 3) Then
	    '日指定
		    agstrSql2 = agstrSql2 & "        , SUM(" & apstrUriageF & ".仕入準備金) AS R仕入準備金 "
		    agstrSql2 = agstrSql2 & "        , SUM(" & apstrUriageF & ".仕入金) AS R仕入金 "
		    agstrSql2 = agstrSql2 & "        , SUM(" & apstrUriageF & ".繰越準備金) AS R繰越準備金 "
		    agstrSql2 = agstrSql2 & "        , SUM(" & apstrUriageF & ".入金後過不足) AS R入金後過不足 "
		    agstrSql2 = agstrSql2 & "        , COUNT(" & apstrUriageF & ".企業CD) AS R有効日数 "
	    Else
	    '月・年指定
		    agstrSql2 = agstrSql2 & "        , SUM(" & apstrUriageF & ".売上件数) AS R有効日数 "
	    End If
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計0回数  IS NULL THEN 0 ELSE 計0回数  END) AS R計0回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計1回数  IS NULL THEN 0 ELSE 計1回数  END) AS R計1回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計2回数  IS NULL THEN 0 ELSE 計2回数  END) AS R計2回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計3回数  IS NULL THEN 0 ELSE 計3回数  END) AS R計3回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計4回数  IS NULL THEN 0 ELSE 計4回数  END) AS R計4回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計5回数  IS NULL THEN 0 ELSE 計5回数  END) AS R計5回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計6回数  IS NULL THEN 0 ELSE 計6回数  END) AS R計6回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計7回数  IS NULL THEN 0 ELSE 計7回数  END) AS R計7回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計8回数  IS NULL THEN 0 ELSE 計8回数  END) AS R計8回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計9回数  IS NULL THEN 0 ELSE 計9回数  END) AS R計9回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計10回数 IS NULL THEN 0 ELSE 計10回数 END) AS R計10回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計11回数 IS NULL THEN 0 ELSE 計11回数 END) AS R計11回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計12回数 IS NULL THEN 0 ELSE 計12回数 END) AS R計12回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計13回数 IS NULL THEN 0 ELSE 計13回数 END) AS R計13回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計14回数 IS NULL THEN 0 ELSE 計14回数 END) AS R計14回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計15回数 IS NULL THEN 0 ELSE 計15回数 END) AS R計15回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計16回数 IS NULL THEN 0 ELSE 計16回数 END) AS R計16回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計17回数 IS NULL THEN 0 ELSE 計17回数 END) AS R計17回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計18回数 IS NULL THEN 0 ELSE 計18回数 END) AS R計18回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計19回数 IS NULL THEN 0 ELSE 計19回数 END) AS R計19回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計20回数 IS NULL THEN 0 ELSE 計20回数 END) AS R計20回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計21回数 IS NULL THEN 0 ELSE 計21回数 END) AS R計21回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計22回数 IS NULL THEN 0 ELSE 計22回数 END) AS R計22回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計23回数 IS NULL THEN 0 ELSE 計23回数 END) AS R計23回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計24回数 IS NULL THEN 0 ELSE 計24回数 END) AS R計24回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計25回数 IS NULL THEN 0 ELSE 計25回数 END) AS R計25回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計26回数 IS NULL THEN 0 ELSE 計26回数 END) AS R計26回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計27回数 IS NULL THEN 0 ELSE 計27回数 END) AS R計27回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計28回数 IS NULL THEN 0 ELSE 計28回数 END) AS R計28回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計29回数 IS NULL THEN 0 ELSE 計29回数 END) AS R計29回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計30回数 IS NULL THEN 0 ELSE 計30回数 END) AS R計30回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計31回数 IS NULL THEN 0 ELSE 計31回数 END) AS R計31回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計32回数 IS NULL THEN 0 ELSE 計32回数 END) AS R計32回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計33回数 IS NULL THEN 0 ELSE 計33回数 END) AS R計33回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計34回数 IS NULL THEN 0 ELSE 計34回数 END) AS R計34回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計35回数 IS NULL THEN 0 ELSE 計35回数 END) AS R計35回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計36回数 IS NULL THEN 0 ELSE 計36回数 END) AS R計36回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計37回数 IS NULL THEN 0 ELSE 計37回数 END) AS R計37回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計38回数 IS NULL THEN 0 ELSE 計38回数 END) AS R計38回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計39回数 IS NULL THEN 0 ELSE 計39回数 END) AS R計39回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計40回数 IS NULL THEN 0 ELSE 計40回数 END) AS R計40回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計41回数 IS NULL THEN 0 ELSE 計41回数 END) AS R計41回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計42回数 IS NULL THEN 0 ELSE 計42回数 END) AS R計42回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計43回数 IS NULL THEN 0 ELSE 計43回数 END) AS R計43回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計44回数 IS NULL THEN 0 ELSE 計44回数 END) AS R計44回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計45回数 IS NULL THEN 0 ELSE 計45回数 END) AS R計45回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計46回数 IS NULL THEN 0 ELSE 計46回数 END) AS R計46回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計47回数 IS NULL THEN 0 ELSE 計47回数 END) AS R計47回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計48回数 IS NULL THEN 0 ELSE 計48回数 END) AS R計48回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計49回数 IS NULL THEN 0 ELSE 計49回数 END) AS R計49回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計50回数 IS NULL THEN 0 ELSE 計50回数 END) AS R計50回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計51回数 IS NULL THEN 0 ELSE 計51回数 END) AS R計51回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計52回数 IS NULL THEN 0 ELSE 計52回数 END) AS R計52回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計53回数 IS NULL THEN 0 ELSE 計53回数 END) AS R計53回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計54回数 IS NULL THEN 0 ELSE 計54回数 END) AS R計54回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計55回数 IS NULL THEN 0 ELSE 計55回数 END) AS R計55回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計56回数 IS NULL THEN 0 ELSE 計56回数 END) AS R計56回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計57回数 IS NULL THEN 0 ELSE 計57回数 END) AS R計57回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計58回数 IS NULL THEN 0 ELSE 計58回数 END) AS R計58回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計59回数 IS NULL THEN 0 ELSE 計59回数 END) AS R計59回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計60回数 IS NULL THEN 0 ELSE 計60回数 END) AS R計60回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計61回数 IS NULL THEN 0 ELSE 計61回数 END) AS R計61回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計62回数 IS NULL THEN 0 ELSE 計62回数 END) AS R計62回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計63回数 IS NULL THEN 0 ELSE 計63回数 END) AS R計63回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計64回数 IS NULL THEN 0 ELSE 計64回数 END) AS R計64回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計65回数 IS NULL THEN 0 ELSE 計65回数 END) AS R計65回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計66回数 IS NULL THEN 0 ELSE 計66回数 END) AS R計66回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計67回数 IS NULL THEN 0 ELSE 計67回数 END) AS R計67回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計68回数 IS NULL THEN 0 ELSE 計68回数 END) AS R計68回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計69回数 IS NULL THEN 0 ELSE 計69回数 END) AS R計69回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計70回数 IS NULL THEN 0 ELSE 計70回数 END) AS R計70回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計71回数 IS NULL THEN 0 ELSE 計71回数 END) AS R計71回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計72回数 IS NULL THEN 0 ELSE 計72回数 END) AS R計72回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計73回数 IS NULL THEN 0 ELSE 計73回数 END) AS R計73回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計74回数 IS NULL THEN 0 ELSE 計74回数 END) AS R計74回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計75回数 IS NULL THEN 0 ELSE 計75回数 END) AS R計75回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計76回数 IS NULL THEN 0 ELSE 計76回数 END) AS R計76回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計77回数 IS NULL THEN 0 ELSE 計77回数 END) AS R計77回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計78回数 IS NULL THEN 0 ELSE 計78回数 END) AS R計78回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計79回数 IS NULL THEN 0 ELSE 計79回数 END) AS R計79回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計80回数 IS NULL THEN 0 ELSE 計80回数 END) AS R計80回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計81回数 IS NULL THEN 0 ELSE 計81回数 END) AS R計81回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計82回数 IS NULL THEN 0 ELSE 計82回数 END) AS R計82回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計83回数 IS NULL THEN 0 ELSE 計83回数 END) AS R計83回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計84回数 IS NULL THEN 0 ELSE 計84回数 END) AS R計84回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計85回数 IS NULL THEN 0 ELSE 計85回数 END) AS R計85回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計86回数 IS NULL THEN 0 ELSE 計86回数 END) AS R計86回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計87回数 IS NULL THEN 0 ELSE 計87回数 END) AS R計87回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計88回数 IS NULL THEN 0 ELSE 計88回数 END) AS R計88回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計89回数 IS NULL THEN 0 ELSE 計89回数 END) AS R計89回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計90回数 IS NULL THEN 0 ELSE 計90回数 END) AS R計90回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計91回数 IS NULL THEN 0 ELSE 計91回数 END) AS R計91回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計92回数 IS NULL THEN 0 ELSE 計92回数 END) AS R計92回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計93回数 IS NULL THEN 0 ELSE 計93回数 END) AS R計93回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計94回数 IS NULL THEN 0 ELSE 計94回数 END) AS R計94回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計95回数 IS NULL THEN 0 ELSE 計95回数 END) AS R計95回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計96回数 IS NULL THEN 0 ELSE 計96回数 END) AS R計96回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計97回数 IS NULL THEN 0 ELSE 計97回数 END) AS R計97回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計98回数 IS NULL THEN 0 ELSE 計98回数 END) AS R計98回数 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計99回数 IS NULL THEN 0 ELSE 計99回数 END) AS R計99回数 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計0金額  IS NULL THEN 0 ELSE 計0金額  END) AS R計0金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計1金額  IS NULL THEN 0 ELSE 計1金額  END) AS R計1金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計2金額  IS NULL THEN 0 ELSE 計2金額  END) AS R計2金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計3金額  IS NULL THEN 0 ELSE 計3金額  END) AS R計3金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計4金額  IS NULL THEN 0 ELSE 計4金額  END) AS R計4金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計5金額  IS NULL THEN 0 ELSE 計5金額  END) AS R計5金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計6金額  IS NULL THEN 0 ELSE 計6金額  END) AS R計6金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計7金額  IS NULL THEN 0 ELSE 計7金額  END) AS R計7金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計8金額  IS NULL THEN 0 ELSE 計8金額  END) AS R計8金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計9金額  IS NULL THEN 0 ELSE 計9金額  END) AS R計9金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計10金額 IS NULL THEN 0 ELSE 計10金額 END) AS R計10金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計11金額 IS NULL THEN 0 ELSE 計11金額 END) AS R計11金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計12金額 IS NULL THEN 0 ELSE 計12金額 END) AS R計12金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計13金額 IS NULL THEN 0 ELSE 計13金額 END) AS R計13金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計14金額 IS NULL THEN 0 ELSE 計14金額 END) AS R計14金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計15金額 IS NULL THEN 0 ELSE 計15金額 END) AS R計15金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計16金額 IS NULL THEN 0 ELSE 計16金額 END) AS R計16金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計17金額 IS NULL THEN 0 ELSE 計17金額 END) AS R計17金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計18金額 IS NULL THEN 0 ELSE 計18金額 END) AS R計18金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計19金額 IS NULL THEN 0 ELSE 計19金額 END) AS R計19金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計20金額 IS NULL THEN 0 ELSE 計20金額 END) AS R計20金額 "
	    agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計21金額 IS NULL THEN 0 ELSE 計21金額 END) AS R計21金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計22金額 IS NULL THEN 0 ELSE 計22金額 END) AS R計22金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計23金額 IS NULL THEN 0 ELSE 計23金額 END) AS R計23金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計24金額 IS NULL THEN 0 ELSE 計24金額 END) AS R計24金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計25金額 IS NULL THEN 0 ELSE 計25金額 END) AS R計25金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計26金額 IS NULL THEN 0 ELSE 計26金額 END) AS R計26金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計27金額 IS NULL THEN 0 ELSE 計27金額 END) AS R計27金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計28金額 IS NULL THEN 0 ELSE 計28金額 END) AS R計28金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計29金額 IS NULL THEN 0 ELSE 計29金額 END) AS R計29金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計30金額 IS NULL THEN 0 ELSE 計30金額 END) AS R計30金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計31金額 IS NULL THEN 0 ELSE 計31金額 END) AS R計31金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計32金額 IS NULL THEN 0 ELSE 計32金額 END) AS R計32金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計33金額 IS NULL THEN 0 ELSE 計33金額 END) AS R計33金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計34金額 IS NULL THEN 0 ELSE 計34金額 END) AS R計34金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計35金額 IS NULL THEN 0 ELSE 計35金額 END) AS R計35金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計36金額 IS NULL THEN 0 ELSE 計36金額 END) AS R計36金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計37金額 IS NULL THEN 0 ELSE 計37金額 END) AS R計37金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計38金額 IS NULL THEN 0 ELSE 計38金額 END) AS R計38金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計39金額 IS NULL THEN 0 ELSE 計39金額 END) AS R計39金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計40金額 IS NULL THEN 0 ELSE 計40金額 END) AS R計40金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計41金額 IS NULL THEN 0 ELSE 計41金額 END) AS R計41金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計42金額 IS NULL THEN 0 ELSE 計42金額 END) AS R計42金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計43金額 IS NULL THEN 0 ELSE 計43金額 END) AS R計43金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計44金額 IS NULL THEN 0 ELSE 計44金額 END) AS R計44金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計45金額 IS NULL THEN 0 ELSE 計45金額 END) AS R計45金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計46金額 IS NULL THEN 0 ELSE 計46金額 END) AS R計46金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計47金額 IS NULL THEN 0 ELSE 計47金額 END) AS R計47金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計48金額 IS NULL THEN 0 ELSE 計48金額 END) AS R計48金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計49金額 IS NULL THEN 0 ELSE 計49金額 END) AS R計49金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計50金額 IS NULL THEN 0 ELSE 計50金額 END) AS R計50金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計51金額 IS NULL THEN 0 ELSE 計51金額 END) AS R計51金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計52金額 IS NULL THEN 0 ELSE 計52金額 END) AS R計52金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計53金額 IS NULL THEN 0 ELSE 計53金額 END) AS R計53金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計54金額 IS NULL THEN 0 ELSE 計54金額 END) AS R計54金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計55金額 IS NULL THEN 0 ELSE 計55金額 END) AS R計55金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計56金額 IS NULL THEN 0 ELSE 計56金額 END) AS R計56金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計57金額 IS NULL THEN 0 ELSE 計57金額 END) AS R計57金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計58金額 IS NULL THEN 0 ELSE 計58金額 END) AS R計58金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計59金額 IS NULL THEN 0 ELSE 計59金額 END) AS R計59金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計60金額 IS NULL THEN 0 ELSE 計60金額 END) AS R計60金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計61金額 IS NULL THEN 0 ELSE 計61金額 END) AS R計61金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計62金額 IS NULL THEN 0 ELSE 計62金額 END) AS R計62金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計63金額 IS NULL THEN 0 ELSE 計63金額 END) AS R計63金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計64金額 IS NULL THEN 0 ELSE 計64金額 END) AS R計64金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計65金額 IS NULL THEN 0 ELSE 計65金額 END) AS R計65金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計66金額 IS NULL THEN 0 ELSE 計66金額 END) AS R計66金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計67金額 IS NULL THEN 0 ELSE 計67金額 END) AS R計67金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計68金額 IS NULL THEN 0 ELSE 計68金額 END) AS R計68金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計69金額 IS NULL THEN 0 ELSE 計69金額 END) AS R計69金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計70金額 IS NULL THEN 0 ELSE 計70金額 END) AS R計70金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計71金額 IS NULL THEN 0 ELSE 計71金額 END) AS R計71金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計72金額 IS NULL THEN 0 ELSE 計72金額 END) AS R計72金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計73金額 IS NULL THEN 0 ELSE 計73金額 END) AS R計73金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計74金額 IS NULL THEN 0 ELSE 計74金額 END) AS R計74金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計75金額 IS NULL THEN 0 ELSE 計75金額 END) AS R計75金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計76金額 IS NULL THEN 0 ELSE 計76金額 END) AS R計76金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計77金額 IS NULL THEN 0 ELSE 計77金額 END) AS R計77金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計78金額 IS NULL THEN 0 ELSE 計78金額 END) AS R計78金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計79金額 IS NULL THEN 0 ELSE 計79金額 END) AS R計79金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計80金額 IS NULL THEN 0 ELSE 計80金額 END) AS R計80金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計81金額 IS NULL THEN 0 ELSE 計81金額 END) AS R計81金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計82金額 IS NULL THEN 0 ELSE 計82金額 END) AS R計82金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計83金額 IS NULL THEN 0 ELSE 計83金額 END) AS R計83金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計84金額 IS NULL THEN 0 ELSE 計84金額 END) AS R計84金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計85金額 IS NULL THEN 0 ELSE 計85金額 END) AS R計85金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計86金額 IS NULL THEN 0 ELSE 計86金額 END) AS R計86金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計87金額 IS NULL THEN 0 ELSE 計87金額 END) AS R計87金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計88金額 IS NULL THEN 0 ELSE 計88金額 END) AS R計88金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計89金額 IS NULL THEN 0 ELSE 計89金額 END) AS R計89金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計90金額 IS NULL THEN 0 ELSE 計90金額 END) AS R計90金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計91金額 IS NULL THEN 0 ELSE 計91金額 END) AS R計91金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計92金額 IS NULL THEN 0 ELSE 計92金額 END) AS R計92金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計93金額 IS NULL THEN 0 ELSE 計93金額 END) AS R計93金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計94金額 IS NULL THEN 0 ELSE 計94金額 END) AS R計94金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計95金額 IS NULL THEN 0 ELSE 計95金額 END) AS R計95金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計96金額 IS NULL THEN 0 ELSE 計96金額 END) AS R計96金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計97金額 IS NULL THEN 0 ELSE 計97金額 END) AS R計97金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計98金額 IS NULL THEN 0 ELSE 計98金額 END) AS R計98金額 "
		agstrSql2 = agstrSql2 & "            , SUM(CASE WHEN 計99金額 IS NULL THEN 0 ELSE 計99金額 END) AS R計99金額 "
	    agstrSql2 = agstrSql2 & "         FROM " & apstrUriageF_Sub
	    '------累計---------A_日別売上F2----------
	    agstrSql2 = agstrSql2 & "         LEFT JOIN " & apstrUriageF2_Sub
	    agstrSql2 = agstrSql2 & "           ON " & apstrUriageF & ".企業CD = " & apstrUriageF2 & ".企業CD "
	    agstrSql2 = agstrSql2 & "          AND " & apstrUriageF & ".店舗CD = " & apstrUriageF2 & ".店舗CD "
	    If CLng(agintJyoken) = 3 Then
	        agstrSql2 = agstrSql2 & "      AND " & apstrUriageF & ".売上日 = " & apstrUriageF2 & ".売上日 "
	    Else
	        agstrSql2 = agstrSql2 & "      AND " & apstrUriageF & ".売上年月 = " & apstrUriageF2 & ".売上年月 "
	    End If
	    '-----------------------------------------
	    agstrSql2 = agstrSql2 & "         LEFT JOIN " & apstrUriageMF_Sub
	    agstrSql2 = agstrSql2 & "           ON " & apstrUriageF & ".企業CD = " & apstrUriageMF & ".企業CD "
	    agstrSql2 = agstrSql2 & "          AND " & apstrUriageF & ".店舗CD = " & apstrUriageMF & ".店舗CD "
	    If CLng(agintJyoken) = 3 Then
		    agstrSql2 = agstrSql2 & "      AND " & apstrUriageF & ".売上日 = " & apstrUriageMF & ".売上日 "
	    Else
		    agstrSql2 = agstrSql2 & "      AND " & apstrUriageF & ".売上年月 = " & apstrUriageMF & ".売上年月 "
	    End If
    	agstrSql2 = agstrSql2 & "         LEFT JOIN " & apstrUriageMF2_Sub
	    agstrSql2 = agstrSql2 & "           ON " & apstrUriageF2 & ".企業CD = " & apstrUriageMF2 & ".企業CD "
	    agstrSql2 = agstrSql2 & "          AND " & apstrUriageF2 & ".店舗CD = " & apstrUriageMF2 & ".店舗CD "
	    If CLng(agintJyoken) = 3 Then
		    agstrSql2 = agstrSql2 & "      AND " & apstrUriageF2 & ".売上日 = " & apstrUriageMF2 & ".売上日 "
	    Else
		    agstrSql2 = agstrSql2 & "      AND " & apstrUriageF2 & ".売上年月 = " & apstrUriageMF2 & ".売上年月 "
	    End If
	    If agintJyoken = 3 Then
		    agstrSql2 = agstrSql2 & "    INNER JOIN " & xTenpoMSQL
		    agstrSql2 = agstrSql2 & "       ON A_日別売上F.企業CD = M_店舗.企業CD "
		    agstrSql2 = agstrSql2 & "      AND A_日別売上F.店舗CD = M_店舗.店舗CD "
	    End If
	    agstrSql2 = agstrSql2 & "        WHERE " & apstrUriageF & ".企業CD = " & aplngSelKigyoCd
	    agstrSql2 = agstrSql2 &                apstrWhereDateRU
	    agstrSql2 = agstrSql2 & "        GROUP BY " & apstrUriageF & ".企業CD "
	    agstrSql2 = agstrSql2 & "               , " & apstrUriageF & ".店舗CD "
	    agstrSql2 = agstrSql2 & "      ) AS WA_R売上F "
	    agstrSql2 = agstrSql2 & "    ON " & apstrUriageF & ".企業CD = WA_R売上F.企業CD "
	    agstrSql2 = agstrSql2 & "   AND " & apstrUriageF & ".店舗CD = WA_R売上F.店舗CD) AS 更新対象 "
        agstrSql2 = agstrSql2 & "   ON SVA_売上日報.SESSIONID = 更新対象.SESSIONID "
        agstrSql2 = agstrSql2 & "  AND SVA_売上日報.作成日時  = 更新対象.作成日時 "
        agstrSql2 = agstrSql2 & "  AND SVA_売上日報.企業CD    = 更新対象.企業CD "
        agstrSql2 = agstrSql2 & "  AND SVA_売上日報.店舗CD    = 更新対象.店舗CD "

        '◇WHERE句◇
        agstrSql2 = agstrSql2 & "WHERE "
        agstrSql2 = agstrSql2 & "     SVA_売上日報.SESSIONID = 更新対象.SESSIONID"
        agstrSql2 = agstrSql2 & " AND SVA_売上日報.作成日時  = 更新対象.作成日時"
        agstrSql2 = agstrSql2 & " AND SVA_売上日報.企業CD    = 更新対象.企業CD "
        agstrSql2 = agstrSql2 & " AND SVA_売上日報.店舗CD    = 更新対象.店舗CD "
    End If

End Sub
%>

<%
Function afUpdateYosanJitudou(vNow)
'************************************************************************
'*  関数名　　: Function afUpdateYosanJitudou() 
'*  機能概要　: 売上予算ファイルと実働時間ファイルの値をワークに登録
'*  引数　　　: vNow : ワーク作成日時
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　: レスポンス改善のため、asMakeSQL()の売上予算ファイル・実働時間ファイル登録処理を移動
'*  更新履歴　: Rev 13.2.15 新規作成 by 神田
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*            : Rev 17.8.28  No.17_041 絞り込み条件に 企業CD を追加 by 松尾
'************************************************************************
Dim xSql
Dim xCnt
Dim apstrYosanF
Dim apstrJitudoF
Dim apstrYosanF_Sub
Dim apstrJitudoF_Sub
Dim apstrUriNM
Dim apstrDateNM
Dim apstrUriagebiF
Dim apstrUriagebiT
Dim apstrRuikeibiF
Dim apstrRuikeibiT
Dim xResultCode

	afUpdateYosanJitudou = False


	'◆ 使用するファイル名・フィールド名・対象日付・累計日付を取得 ◆
	Select Case agintJyoken
	Case 1
	'年指定の場合
		apstrYosanF   = "A_月別売上予算F"
		apstrJitudoF  = "B_月別実働時間F"
		apstrYosanF_Sub  = cfGetJissekiDataSubQuery("A_月別売上予算F", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
		apstrJitudoF_Sub = cfGetJissekiDataSubQuery("B_月別実働時間F", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
		apstrUriNM     = "売上年度"
		apstrDateNM    = "年度"
		apstrUriagebiF = agstrDateF
		apstrUriagebiT = agstrDateT
		apstrRuikeibiF = agstrDateF
		apstrRuikeibiT = agstrDateT

	Case 2
    '月指定の場合
		apstrYosanF   = "A_月別売上予算F"
		apstrJitudoF  = "B_月別実働時間F"
		apstrYosanF_Sub   = cfGetJissekiDataSubQuery("A_月別売上予算F", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
		apstrJitudoF_Sub  = cfGetJissekiDataSubQuery("B_月別実働時間F", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
		apstrUriNM     = "売上年月"
		apstrDateNM    = "年月"
		apstrUriagebiF = agstrDateF
		apstrUriagebiT = agstrDateT
		apstrRuikeibiF = agstrRuikeiDateF
		apstrRuikeibiT = agstrRuikeiDateT

	Case 3
	'日指定の場合
		apstrYosanF   = "A_日別売上予算F"
		apstrJitudoF  = "VA_日別実働時間"
		apstrYosanF_Sub   = cfGetJissekiDataSubQuery("A_日別売上予算F", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
		apstrJitudoF_Sub  = cfGetJissekiDataSubQuery("VA_日別実働時間", agstrDateF, agstrDateT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, aplngSelKigyoCd, Request("selTenpo"), "", False)
		apstrUriNM     = "売上日"
		apstrDateNM    = "年月日"
		apstrUriagebiF = agstrDateF
		apstrUriagebiT = agstrDateT
		apstrRuikeibiF = agstrRuikeiDateF
		apstrRuikeibiT = agstrRuikeiDateT
	End Select

	'◆ 日付の条件文 ◆
	'予算F
	apstrWhereDateY  = " AND " & apstrYosanF  & "." & apstrUriNM  & " BETWEEN '" & apstrUriagebiF & "' AND '" & apstrUriagebiT & "' "
	'実働F
	apstrWhereDateJ  = " AND " & apstrJitudoF & "." & apstrDateNM & " BETWEEN '" & apstrUriagebiF & "' AND '" & apstrUriagebiT & "' "
	'予算F(累計)
	apstrWhereDateRY = " AND " & apstrYosanF  & "." & apstrUriNM  & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "
	'実働F(累計)
	apstrWhereDateRJ = " AND " & apstrJitudoF & "." & apstrDateNM & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "

	'◆ SQL文 ◆
	xSql = ""
	xSql = xSql & " UPDATE SVA_売上日報 "
	xSql = xSql & "    SET 客数予算   = ISNULL(WA_売上予算F.客数予算, 0) "
	xSql = xSql & "      , 売上予算   = ISNULL(WA_売上予算F.売上予算, 0) "
	xSql = xSql & "      , 実労働時間 = ISNULL(WB_実働時間F.実労働時間, 0) "
	'  累計を抽出
	If agintRuikeiFlg = 1 Then
		xSql = xSql & "  , R客数予算   = ISNULL(WA_R売上予算F.R客数予算, 0) "
		xSql = xSql & "  , R売上予算   = ISNULL(WA_R売上予算F.R売上予算, 0) "
		xSql = xSql & "  , R実労働時間 = ISNULL(WB_R実働時間F.R実労働時間, 0) "
	End If
	xSql = xSql & "   FROM SVA_売上日報 "
	'○ 売上予算ファイル ○
	xSql = xSql & "  LEFT JOIN " 
	xSql = xSql & "      (SELECT " & apstrYosanF & ".企業CD "
	xSql = xSql & "            , " & apstrYosanF & ".店舗CD "
	xSql = xSql & "            , SUM(" & apstrYosanF & ".客数) AS 客数予算 "
	xSql = xSql & "            , SUM(" & apstrYosanF & ".金額) AS 売上予算 "
	xSql = xSql & "         FROM " & apstrYosanF_Sub
	xSql = xSql & "        WHERE " & apstrYosanF & ".企業CD = " & aplngSelKigyoCd
	xSql = xSql &               apstrWhereDateY
	xSql = xSql & "        GROUP BY " & apstrYosanF & ".企業CD "
	xSql = xSql & "               , " & apstrYosanF & ".店舗CD "
	xSql = xSql & "      ) AS WA_売上予算F "
	xSql = xSql & "    ON SVA_売上日報.企業CD = WA_売上予算F.企業CD "
	xSql = xSql & "   AND SVA_売上日報.店舗CD = WA_売上予算F.店舗CD "
	'○ 実働時間ファイル ○
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "      (SELECT " & apstrJitudoF & ".企業CD "
	xSql = xSql & "            , " & apstrJitudoF & ".店舗CD "
	xSql = xSql & "            , SUM(" & apstrJitudoF & ".実労働時間) AS 実労働時間 "
	xSql = xSql & "         FROM " & apstrJitudoF_Sub
	xSql = xSql & "        WHERE " & apstrJitudoF & ".企業CD = " & aplngSelKigyoCd
	xSql = xSql &                apstrWhereDateJ
	xSql = xSql & "        GROUP BY " & apstrJitudoF & ".企業CD "
	xSql = xSql & "               , " & apstrJitudoF & ".店舗CD "
	xSql = xSql & "      ) AS WB_実働時間F " 
	xSql = xSql & "    ON SVA_売上日報.企業CD = WB_実働時間F.企業CD "
	xSql = xSql & "   AND SVA_売上日報.店舗CD = WB_実働時間F.店舗CD "
	'  累計を抽出
	If agintRuikeiFlg = 1 Then
		'○ 売上予算ファイル ○
		xSql = xSql & "  LEFT JOIN "
		xSql = xSql & "      (SELECT " & apstrYosanF & ".企業CD "
		xSql = xSql & "            , " & apstrYosanF & ".店舗CD "
		xSql = xSql & "            , SUM(" & apstrYosanF & ".客数) AS R客数予算 "
		xSql = xSql & "            , SUM(" & apstrYosanF & ".金額) AS R売上予算 "
		xSql = xSql & "         FROM " & apstrYosanF_Sub
		xSql = xSql & "        WHERE " & apstrYosanF & ".企業CD = " & aplngSelKigyoCd
		xSql = xSql &                apstrWhereDateRY
		xSql = xSql & "        GROUP BY " & apstrYosanF & ".企業CD "
		xSql = xSql & "               , " & apstrYosanF & ".店舗CD "
		xSql = xSql & "      ) AS WA_R売上予算F " 
		xSql = xSql & "    ON SVA_売上日報.企業CD = WA_R売上予算F.企業CD "
		xSql = xSql & "   AND SVA_売上日報.店舗CD = WA_R売上予算F.店舗CD "
		'○ 実働時間ファイル ○
		xSql = xSql & "  LEFT JOIN "
		xSql = xSql & "      (SELECT " & apstrJitudoF & ".企業CD "
		xSql = xSql & "            , " & apstrJitudoF & ".店舗CD "
		xSql = xSql & "            , SUM(" & apstrJitudoF & ".実労働時間) AS R実労働時間 "
		xSql = xSql & "         FROM " & apstrJitudoF_Sub
		xSql = xSql & "        WHERE " & apstrJitudoF & ".企業CD = " & aplngSelKigyoCd
		xSql = xSql &                apstrWhereDateRJ
		xSql = xSql & "        GROUP BY " & apstrJitudoF & ".企業CD," & apstrJitudoF & ".店舗CD "
		xSql = xSql & "      ) AS WB_R実働時間F "
		xSql = xSql & "    ON SVA_売上日報.企業CD = WB_R実働時間F.企業CD "
		xSql = xSql & "   AND SVA_売上日報.店舗CD = WB_R実働時間F.店舗CD "
	End If
	'○ WHERE ○
	xSql = xSql & "  WHERE SVA_売上日報.SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "    AND SVA_売上日報.作成日時  = '" & vNow & "'"
    xSql = xSql & "    AND SVA_売上日報.企業CD    = " & aplngSelKigyoCd

    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afUpdateYosanJitudou(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		Exit function
    End Select

	afUpdateYosanJitudou = True

End Function
%>

<%
function afTotalSQL(pNow)
'************************************************************************
'*  関数名　　: afTotalSQL() 
'*  版数　　　: 001
'*  機能概要　: 総合計計算
'*  引数　　　: pNow:作成日時
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*            : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'************************************************************************
Dim xResultCode
Dim xResultCnt
	
	afTotalSQL = false

	'┌───────────────┐
	'│　◆◆◆　総　合　計　◆◆◆　│
	'└───────────────┘
	agstrSql2 = "INSERT INTO SVA_売上日報 " 
	agstrSql2 = agstrSql2 & "(SESSIONID,作成日時,FCKEY,企業CD,店舗CD,天候,店舗名称,席数,坪数,総売上,割引件数, " 
	agstrSql2 = agstrSql2 & " 割引金額,値引件数,値引金額,販促券件数,販促券金額,ｻｰﾋﾞｽ料,純売上,外税対象売上,外税対象売上_標準税率分,外税対象売上_軽減税率分, " 
	agstrSql2 = agstrSql2 & " 内税対象売上,内税対象売上_標準税率分,内税対象売上_軽減税率分,非課税対象売上,消費税,消費税_標準税率分,消費税_軽減税率分, " 
	agstrSql2 = agstrSql2 & " 内税消費税,内税消費税_標準税率分,内税消費税_軽減税率分,組数,客数,現金売上件数,現金売上金額,ｸﾚｼﾞｯﾄ売上件数,ｸﾚｼﾞｯﾄ売上金額, " 
	agstrSql2 = agstrSql2 & " 金券売上件数,金券売上金額,ｸｰﾎﾟﾝ売上釣銭あり件数,ｸｰﾎﾟﾝ売上釣銭あり金額,ｸｰﾎﾟﾝ売上釣銭なし件数, " 
	agstrSql2 = agstrSql2 & " ｸｰﾎﾟﾝ売上釣銭なし金額,掛売売上件数,掛売売上金額,端数値引件数,端数値引金額, " 
	agstrSql2 = agstrSql2 & " 戻し件数,戻し金額,訂正件数,訂正金額,準備金,入金件数,入金金額,出金件数,出金金額, " 
	agstrSql2 = agstrSql2 & " 返金件数,返金金額,ﾚｼﾞ残高,銀行入金額,釣銭回収額,過不足,仕入準備金,仕入金, " 
	agstrSql2 = agstrSql2 & " 繰越準備金,入金後過不足,金種10000,金種5000,金種2000,金種1000,金種500,金種100, " 
	agstrSql2 = agstrSql2 & " 金種50,金種10,金種5,金種1,値引後売上,合計,ｸｰﾎﾟﾝ差額,理論残高,有効日数, " 
	agstrSql2 = agstrSql2 & " 客数予算,売上予算,実労働時間,R総売上,R割引件数,R割引金額,R値引件数,R値引金額, " 
	agstrSql2 = agstrSql2 & " R販促券件数,R販促券金額,Rｻｰﾋﾞｽ料,R純売上,R外税対象売上,R外税対象売上_標準税率分,R外税対象売上_軽減税率分, " 
	agstrSql2 = agstrSql2 & " R内税対象売上,R内税対象売上_標準税率分,R内税対象売上_軽減税率分,R非課税対象売上,R消費税,R消費税_標準税率分,R消費税_軽減税率分, " 
	agstrSql2 = agstrSql2 & " R内税消費税,R内税消費税_標準税率分,R内税消費税_軽減税率分,R組数,R客数,R現金売上件数,R現金売上金額,Rｸﾚｼﾞｯﾄ売上件数,Rｸﾚｼﾞｯﾄ売上金額, " 
	agstrSql2 = agstrSql2 & " R金券売上件数,R金券売上金額,Rｸｰﾎﾟﾝ売上釣銭あり件数,Rｸｰﾎﾟﾝ売上釣銭あり金額,Rｸｰﾎﾟﾝ売上釣銭なし件数, " 
	agstrSql2 = agstrSql2 & " Rｸｰﾎﾟﾝ売上釣銭なし金額,R掛売売上件数,R掛売売上金額,R端数値引件数, " 
	agstrSql2 = agstrSql2 & " R端数値引金額,R戻し件数,R戻し金額,R訂正件数,R訂正金額,R準備金,R入金件数, " 
	agstrSql2 = agstrSql2 & " R入金金額,R出金件数,R出金金額,R返金件数,R返金金額,Rﾚｼﾞ残高,R銀行入金額, " 
	agstrSql2 = agstrSql2 & " R釣銭回収額,R過不足,R仕入準備金,R仕入金,R繰越準備金,R入金後過不足,R値引後売上, " 
	agstrSql2 = agstrSql2 & " R合計,Rｸｰﾎﾟﾝ差額,R理論残高,R有効日数,R客数予算,R売上予算,R実労働時間,支払1CD, " 
	agstrSql2 = agstrSql2 & " 支払1項目名,支払2CD,支払2項目名,計0回数,計0金額,計1回数,計1金額,計2回数,計2金額,計3回数, " 
	agstrSql2 = agstrSql2 & " 計3金額,計4回数,計4金額,計5回数,計5金額,計6回数,計6金額,計7回数,計7金額, " 
	agstrSql2 = agstrSql2 & " 計8回数,計8金額,計9回数,計9金額,計10回数,計10金額,計11回数,計11金額, " 
	agstrSql2 = agstrSql2 & " 計12回数,計12金額,計13回数,計13金額,計14回数,計14金額,計15回数,計15金額, " 
	agstrSql2 = agstrSql2 & " 計16回数,計16金額,計17回数,計17金額,計18回数,計18金額,計19回数,計19金額, " 
	agstrSql2 = agstrSql2 & " 計20回数,計20金額,計21回数,計21金額,R計0回数,R計0金額,R計1回数,R計1金額,R計2回数,R計2金額, " 
	agstrSql2 = agstrSql2 & " R計3回数,R計3金額,R計4回数,R計4金額,R計5回数,R計5金額,R計6回数,R計6金額, " 
	agstrSql2 = agstrSql2 & " R計7回数,R計7金額,R計8回数,R計8金額,R計9回数,R計9金額,R計10回数,R計10金額, " 
	agstrSql2 = agstrSql2 & " R計11回数,R計11金額,R計12回数,R計12金額,R計13回数,R計13金額,R計14回数, " 
	agstrSql2 = agstrSql2 & " R計14金額,R計15回数,R計15金額,R計16回数,R計16金額,R計17回数,R計17金額, " 
	agstrSql2 = agstrSql2 & " R計18回数,R計18金額,R計19回数,R計19金額,R計20回数,R計20金額,R計21回数, " 
	agstrSql2 = agstrSql2 & " R計21金額,表示区分,総合計表示区分,その他回数,その他金額,Rその他回数,Rその他金額, " 
	agstrSql2 = agstrSql2 & " 支払1回数,支払1金額,支払2回数,支払2金額,R支払1回数,R支払1金額,R支払2回数,R支払2金額, "
	agstrSql2 = agstrSql2 & " 対象期間,対象日FROM,対象日TO,累計対象日FROM,累計対象日TO,検索条件,累計ﾌﾗｸﾞ, " 
	agstrSql2 = agstrSql2 & " 値割引税,R値割引税, "
    agstrSql2 = agstrSql2 & " ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数, ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額, 会計前一括取消件数, 会計前一括取消金額, "
    agstrSql2 = agstrSql2 & " Rﾊﾝﾃﾞｨﾒﾆｭｰ取消件数, Rﾊﾝﾃﾞｨﾒﾆｭｰ取消金額, R会計前一括取消件数, R会計前一括取消金額, "
	agstrSql2 = agstrSql2 & " 注釈ﾌﾗｸﾞ "
	agstrSql2 = agstrSql2 & ") " 

	agstrSql2 = agstrSql2 & "SELECT DISTINCT '" & SESSION.SessionID & "','" & pNow & "'," 
	agstrSql2 = agstrSql2 & "'99999999999999' AS FCKEY," 
	'通常版の場合は企業CDを出力
	'if trim(apFcOwnerKigyoCd)="" then
	'	agstrSql2 = agstrSql2 & aplngSelKigyoCd & " AS 企業CD," 
	'else
		agstrSql2 = agstrSql2 & "99999999 AS 企業CD," 
	'end if
	agstrSql2 = agstrSql2 & "99999 AS 店舗CD,"
	agstrSql2 = agstrSql2 & "9 AS 天候,"
	agstrSql2 = agstrSql2 & "'総合計' AS 店舗名称,0 AS 席数,0 AS 坪数,"

	agstrSql2 = agstrSql2 & "SUM(総売上) AS 総売上," 
	agstrSql2 = agstrSql2 & "SUM(割引件数) AS 割引件数,SUM(割引金額) AS 割引金額," 
	agstrSql2 = agstrSql2 & "SUM(値引件数) AS 値引件数,SUM(値引金額) AS 値引金額," 
	agstrSql2 = agstrSql2 & "SUM(販促券件数) AS 販促券件数,SUM(販促券金額) AS 販促券金額," 
	agstrSql2 = agstrSql2 & "SUM(ｻｰﾋﾞｽ料) AS ｻｰﾋﾞｽ料,SUM(純売上) AS 純売上," 
	agstrSql2 = agstrSql2 & "SUM(外税対象売上) AS 外税対象売上, " 
	agstrSql2 = agstrSql2 & "SUM(外税対象売上_標準税率分) AS 外税対象売上_標準税率分," 
	agstrSql2 = agstrSql2 & "SUM(外税対象売上_軽減税率分) AS 外税対象売上_軽減税率分," 
	agstrSql2 = agstrSql2 & "SUM(内税対象売上) AS 内税対象売上," 
	agstrSql2 = agstrSql2 & "SUM(内税対象売上_標準税率分) AS 内税対象売上_標準税率分," 
	agstrSql2 = agstrSql2 & "SUM(内税対象売上_軽減税率分) AS 内税対象売上_軽減税率分," 
	agstrSql2 = agstrSql2 & "SUM(非課税対象売上) AS 非課税対象売上," 
	agstrSql2 = agstrSql2 & "SUM(消費税) AS 消費税, " 
	agstrSql2 = agstrSql2 & "SUM(消費税_標準税率分) AS 消費税_標準税率分, " 
	agstrSql2 = agstrSql2 & "SUM(消費税_軽減税率分) AS 消費税_軽減税率分, " 
	agstrSql2 = agstrSql2 & "SUM(内税消費税) AS 内税消費税," 
	agstrSql2 = agstrSql2 & "SUM(内税消費税_標準税率分) AS 内税消費税_標準税率分," 
	agstrSql2 = agstrSql2 & "SUM(内税消費税_軽減税率分) AS 内税消費税_軽減税率分," 
	agstrSql2 = agstrSql2 & "SUM(組数) AS 組数,SUM(客数) AS 客数," 
	agstrSql2 = agstrSql2 & "SUM(現金売上件数) AS 現金売上件数,SUM(現金売上金額) AS 現金売上金額," 
	agstrSql2 = agstrSql2 & "SUM(ｸﾚｼﾞｯﾄ売上件数) AS ｸﾚｼﾞｯﾄ売上件数,SUM(ｸﾚｼﾞｯﾄ売上金額) AS ｸﾚｼﾞｯﾄ売上金額," 
	agstrSql2 = agstrSql2 & "SUM(金券売上件数) AS 金券売上件数,SUM(金券売上金額) AS 金券売上金額," 
	agstrSql2 = agstrSql2 & "SUM(ｸｰﾎﾟﾝ売上釣銭あり件数) AS ｸｰﾎﾟﾝ売上釣銭あり件数," 
	agstrSql2 = agstrSql2 & "SUM(ｸｰﾎﾟﾝ売上釣銭あり金額) AS ｸｰﾎﾟﾝ売上釣銭あり金額," 
	agstrSql2 = agstrSql2 & "SUM(ｸｰﾎﾟﾝ売上釣銭なし件数) AS ｸｰﾎﾟﾝ売上釣銭なし件数," 
	agstrSql2 = agstrSql2 & "SUM(ｸｰﾎﾟﾝ売上釣銭なし金額) AS ｸｰﾎﾟﾝ売上釣銭なし金額," 
	agstrSql2 = agstrSql2 & "SUM(掛売売上件数) AS 掛売売上件数,SUM(掛売売上金額) AS 掛売売上金額," 
	agstrSql2 = agstrSql2 & "SUM(端数値引件数) AS 端数値引件数,SUM(端数値引金額) AS 端数値引金額," 
	agstrSql2 = agstrSql2 & "SUM(戻し件数) AS 戻し件数,SUM(戻し金額) AS 戻し金額," 
	agstrSql2 = agstrSql2 & "SUM(訂正件数) AS 訂正件数,SUM(訂正金額) AS 訂正金額," 
	agstrSql2 = agstrSql2 & "SUM(準備金) AS 準備金," 
	agstrSql2 = agstrSql2 & "SUM(入金件数) AS 入金件数,SUM(入金金額) AS 入金金額," 
	agstrSql2 = agstrSql2 & "SUM(出金件数) AS 出金件数,SUM(出金金額) AS 出金金額," 
	agstrSql2 = agstrSql2 & "SUM(返金件数) AS 返金件数,SUM(返金金額) AS 返金金額," 
	agstrSql2 = agstrSql2 & "SUM(ﾚｼﾞ残高) AS ﾚｼﾞ残高,SUM(銀行入金額) AS 銀行入金額," 
	agstrSql2 = agstrSql2 & "SUM(釣銭回収額) AS 釣銭回収額,SUM(過不足) AS 過不足," 
    agstrSql2 = agstrSql2 & "SUM(仕入準備金) AS 仕入準備金,SUM(仕入金) AS 仕入金,"
    agstrSql2 = agstrSql2 & "SUM(繰越準備金) AS 繰越準備金,SUM(入金後過不足) AS 入金後過不足,"
	agstrSql2 = agstrSql2 & "SUM(金種10000) AS 金種10000,SUM(金種5000) AS 金種5000," 
	agstrSql2 = agstrSql2 & "SUM(金種2000) AS 金種2000,SUM(金種1000) AS 金種1000," 
	agstrSql2 = agstrSql2 & "SUM(金種500) AS 金種500,SUM(金種100) AS 金種100," 
	agstrSql2 = agstrSql2 & "SUM(金種50) AS 金種50,SUM(金種10) AS 金種10," 
	agstrSql2 = agstrSql2 & "SUM(金種5) AS 金種5,SUM(金種1) AS 金種1," 
	agstrSql2 = agstrSql2 & "SUM(値引後売上) AS 値引後売上,SUM(合計) AS 合計,SUM(ｸｰﾎﾟﾝ差額) AS ｸｰﾎﾟﾝ差額," 
	agstrSql2 = agstrSql2 & "SUM(理論残高) AS 理論残高,SUM(有効日数) AS 有効日数,SUM(客数予算) AS 客数予算," 
	agstrSql2 = agstrSql2 & "SUM(売上予算) AS 売上予算,SUM(実労働時間) AS 実労働時間,"

	agstrSql2 = agstrSql2 & "SUM(R総売上) AS R総売上," 
	agstrSql2 = agstrSql2 & "SUM(R割引件数) AS R割引件数,SUM(R割引金額) AS R割引金額," 
	agstrSql2 = agstrSql2 & "SUM(R値引件数) AS R値引件数,SUM(R値引金額) AS R値引金額," 
	agstrSql2 = agstrSql2 & "SUM(R販促券件数) AS R販促券件数,SUM(R販促券金額) AS R販促券金額," 
	agstrSql2 = agstrSql2 & "SUM(Rｻｰﾋﾞｽ料) AS Rｻｰﾋﾞｽ料,SUM(R純売上) AS R純売上," 
	agstrSql2 = agstrSql2 & "SUM(R外税対象売上) AS R外税対象売上," 
	agstrSql2 = agstrSql2 & "SUM(R外税対象売上_標準税率分) AS R外税対象売上_標準税率分," 
	agstrSql2 = agstrSql2 & "SUM(R外税対象売上_軽減税率分) AS R外税対象売上_軽減税率分," 
	agstrSql2 = agstrSql2 & "SUM(R内税対象売上) AS R内税対象売上," 
	agstrSql2 = agstrSql2 & "SUM(R内税対象売上_標準税率分) AS R内税対象売上_標準税率分," 
	agstrSql2 = agstrSql2 & "SUM(R内税対象売上_軽減税率分) AS R内税対象売上_軽減税率分," 
	agstrSql2 = agstrSql2 & "SUM(R非課税対象売上) AS R非課税対象売上," 
	agstrSql2 = agstrSql2 & "SUM(R消費税) AS R消費税," 
	agstrSql2 = agstrSql2 & "SUM(R消費税_標準税率分) AS R消費税_標準税率分," 
	agstrSql2 = agstrSql2 & "SUM(R消費税_軽減税率分) AS R消費税_軽減税率分," 
	agstrSql2 = agstrSql2 & "SUM(R内税消費税) AS R内税消費税," 
	agstrSql2 = agstrSql2 & "SUM(R内税消費税_標準税率分) AS R内税消費税_標準税率分," 
	agstrSql2 = agstrSql2 & "SUM(R内税消費税_軽減税率分) AS R内税消費税_軽減税率分," 
	agstrSql2 = agstrSql2 & "SUM(R組数) AS R組数,SUM(R客数) AS R客数," 
	agstrSql2 = agstrSql2 & "SUM(R現金売上件数) AS R現金売上件数,SUM(R現金売上金額) AS R現金売上金額," 
	agstrSql2 = agstrSql2 & "SUM(Rｸﾚｼﾞｯﾄ売上件数) AS Rｸﾚｼﾞｯﾄ売上件数,SUM(Rｸﾚｼﾞｯﾄ売上金額) AS Rｸﾚｼﾞｯﾄ売上金額," 
	agstrSql2 = agstrSql2 & "SUM(R金券売上件数) AS R金券売上件数,SUM(R金券売上金額) AS R金券売上金額," 
	agstrSql2 = agstrSql2 & "SUM(Rｸｰﾎﾟﾝ売上釣銭あり件数) AS Rｸｰﾎﾟﾝ売上釣銭あり件数," 
	agstrSql2 = agstrSql2 & "SUM(Rｸｰﾎﾟﾝ売上釣銭あり金額) AS Rｸｰﾎﾟﾝ売上釣銭あり金額," 
	agstrSql2 = agstrSql2 & "SUM(Rｸｰﾎﾟﾝ売上釣銭なし件数) AS Rｸｰﾎﾟﾝ売上釣銭なし件数," 
	agstrSql2 = agstrSql2 & "SUM(Rｸｰﾎﾟﾝ売上釣銭なし金額) AS Rｸｰﾎﾟﾝ売上釣銭なし金額," 
	agstrSql2 = agstrSql2 & "SUM(R掛売売上件数) AS R掛売売上件数,SUM(R掛売売上金額) AS R掛売売上金額," 
	agstrSql2 = agstrSql2 & "SUM(R端数値引件数) AS R端数値引件数,SUM(R端数値引金額) AS R端数値引金額," 
	agstrSql2 = agstrSql2 & "SUM(R戻し件数) AS R戻し件数,SUM(R戻し金額) AS R戻し金額," 
	agstrSql2 = agstrSql2 & "SUM(R訂正件数) AS R訂正件数,SUM(R訂正金額) AS R訂正金額," 
	agstrSql2 = agstrSql2 & "SUM(R準備金) AS R準備金," 
	agstrSql2 = agstrSql2 & "SUM(R入金件数) AS R入金件数,SUM(R入金金額) AS R入金金額," 
	agstrSql2 = agstrSql2 & "SUM(R出金件数) AS R出金件数,SUM(R出金金額) AS R出金金額," 
	agstrSql2 = agstrSql2 & "SUM(R返金件数) AS R返金件数,SUM(R返金金額) AS R返金金額," 
	agstrSql2 = agstrSql2 & "SUM(Rﾚｼﾞ残高) AS Rﾚｼﾞ残高,SUM(R銀行入金額) AS R銀行入金額," 
	agstrSql2 = agstrSql2 & "SUM(R釣銭回収額) AS R釣銭回収額,SUM(R過不足) AS R過不足," 
    agstrSql2 = agstrSql2 & "SUM(仕入準備金) AS R仕入準備金,SUM(仕入金) AS R仕入金,"
    agstrSql2 = agstrSql2 & "SUM(繰越準備金) AS R繰越準備金,SUM(入金後過不足) AS R入金後過不足,"
	agstrSql2 = agstrSql2 & "SUM(R値引後売上) AS R値引後売上,SUM(R合計) AS R合計,SUM(Rｸｰﾎﾟﾝ差額) AS Rｸｰﾎﾟﾝ差額," 
	agstrSql2 = agstrSql2 & "SUM(R理論残高) AS R理論残高,SUM(R有効日数) AS R有効日数,SUM(R客数予算) AS R客数予算," 
	agstrSql2 = agstrSql2 & "SUM(R売上予算) AS R売上予算,SUM(R実労働時間) AS R実労働時間,"

	'売上区分マスタの支払項目が1:企業1本で、且つ通常版の場合は項目名を出力
	if agintUrikbnFlg = 1 and trim(apFcOwnerKigyoCd)="" then
		agstrSql2 = agstrSql2 & "MIN(支払1CD) AS 支払1CD,MIN(支払1項目名) AS 支払1項目名,"
		agstrSql2 = agstrSql2 & "MIN(支払2CD) AS 支払2CD,MIN(支払2項目名) AS 支払2項目名,"
	else
		agstrSql2 = agstrSql2 & "NULL AS 支払1CD,'' AS 支払1項目名,NULL AS 支払2CD,'' AS 支払2項目名,"
	end if

	agstrSql2 = agstrSql2 & "SUM(計0回数) AS 計0回数,SUM(計0金額) AS 計0金額,"
	agstrSql2 = agstrSql2 & "SUM(計1回数) AS 計1回数,SUM(計1金額) AS 計1金額,"
	agstrSql2 = agstrSql2 & "SUM(計2回数) AS 計2回数,SUM(計2金額) AS 計2金額,"
	agstrSql2 = agstrSql2 & "SUM(計3回数) AS 計3回数,SUM(計3金額) AS 計3金額,"
	agstrSql2 = agstrSql2 & "SUM(計4回数) AS 計4回数,SUM(計4金額) AS 計4金額,"
	agstrSql2 = agstrSql2 & "SUM(計5回数) AS 計5回数,SUM(計5金額) AS 計5金額,"
	agstrSql2 = agstrSql2 & "SUM(計6回数) AS 計6回数,SUM(計6金額) AS 計6金額,"
	agstrSql2 = agstrSql2 & "SUM(計7回数) AS 計7回数,SUM(計7金額) AS 計7金額,"
	agstrSql2 = agstrSql2 & "SUM(計8回数) AS 計8回数,SUM(計8金額) AS 計8金額,"
	agstrSql2 = agstrSql2 & "SUM(計9回数) AS 計9回数,SUM(計9金額) AS 計9金額,"
	agstrSql2 = agstrSql2 & "SUM(計10回数) AS 計10回数,SUM(計10金額) AS 計10金額,"
	agstrSql2 = agstrSql2 & "SUM(計11回数) AS 計11回数,SUM(計11金額) AS 計11金額,"
	agstrSql2 = agstrSql2 & "SUM(計12回数) AS 計12回数,SUM(計12金額) AS 計12金額,"
	agstrSql2 = agstrSql2 & "SUM(計13回数) AS 計13回数,SUM(計13金額) AS 計13金額,"
	agstrSql2 = agstrSql2 & "SUM(計14回数) AS 計14回数,SUM(計14金額) AS 計14金額,"
	agstrSql2 = agstrSql2 & "SUM(計15回数) AS 計15回数,SUM(計15金額) AS 計15金額,"
	agstrSql2 = agstrSql2 & "SUM(計16回数) AS 計16回数,SUM(計16金額) AS 計16金額,"
	agstrSql2 = agstrSql2 & "SUM(計17回数) AS 計17回数,SUM(計17金額) AS 計17金額,"
	agstrSql2 = agstrSql2 & "SUM(計18回数) AS 計18回数,SUM(計18金額) AS 計18金額,"
	agstrSql2 = agstrSql2 & "SUM(計19回数) AS 計19回数,SUM(計19金額) AS 計19金額,"
	agstrSql2 = agstrSql2 & "SUM(計20回数) AS 計20回数,SUM(計20金額) AS 計20金額,"
	agstrSql2 = agstrSql2 & "SUM(計21回数) AS 計21回数,SUM(計21金額) AS 計21金額,"
	agstrSql2 = agstrSql2 & "SUM(R計0回数) AS R計0回数,SUM(R計0金額) AS R計0金額,"
	agstrSql2 = agstrSql2 & "SUM(R計1回数) AS R計1回数,SUM(R計1金額) AS R計1金額,"
	agstrSql2 = agstrSql2 & "SUM(R計2回数) AS R計2回数,SUM(R計2金額) AS R計2金額,"
	agstrSql2 = agstrSql2 & "SUM(R計3回数) AS R計3回数,SUM(R計3金額) AS R計3金額,"
	agstrSql2 = agstrSql2 & "SUM(R計4回数) AS R計4回数,SUM(R計4金額) AS R計4金額,"
	agstrSql2 = agstrSql2 & "SUM(R計5回数) AS R計5回数,SUM(R計5金額) AS R計5金額,"
	agstrSql2 = agstrSql2 & "SUM(R計6回数) AS R計6回数,SUM(R計6金額) AS R計6金額,"
	agstrSql2 = agstrSql2 & "SUM(R計7回数) AS R計7回数,SUM(R計7金額) AS R計7金額,"
	agstrSql2 = agstrSql2 & "SUM(R計8回数) AS R計8回数,SUM(R計8金額) AS R計8金額,"
	agstrSql2 = agstrSql2 & "SUM(R計9回数) AS R計9回数,SUM(R計9金額) AS R計9金額,"
	agstrSql2 = agstrSql2 & "SUM(R計10回数) AS R計10回数,SUM(R計10金額) AS R計10金額,"
	agstrSql2 = agstrSql2 & "SUM(R計11回数) AS R計11回数,SUM(R計11金額) AS R計11金額,"
	agstrSql2 = agstrSql2 & "SUM(R計12回数) AS R計12回数,SUM(R計12金額) AS R計12金額,"
	agstrSql2 = agstrSql2 & "SUM(R計13回数) AS R計13回数,SUM(R計13金額) AS R計13金額,"
	agstrSql2 = agstrSql2 & "SUM(R計14回数) AS R計14回数,SUM(R計14金額) AS R計14金額,"
	agstrSql2 = agstrSql2 & "SUM(R計15回数) AS R計15回数,SUM(R計15金額) AS R計15金額,"
	agstrSql2 = agstrSql2 & "SUM(R計16回数) AS R計16回数,SUM(R計16金額) AS R計16金額,"
	agstrSql2 = agstrSql2 & "SUM(R計17回数) AS R計17回数,SUM(R計17金額) AS R計17金額,"
	agstrSql2 = agstrSql2 & "SUM(R計18回数) AS R計18回数,SUM(R計18金額) AS R計18金額,"
	agstrSql2 = agstrSql2 & "SUM(R計19回数) AS R計19回数,SUM(R計19金額) AS R計19金額,"
	agstrSql2 = agstrSql2 & "SUM(R計20回数) AS R計20回数,SUM(R計20金額) AS R計20金額,"
	agstrSql2 = agstrSql2 & "SUM(R計21回数) AS R計21回数,SUM(R計21金額) AS R計21金額,"

	'売上区分マスタの支払項目が1:企業1本で、且つ通常版の場合は項目名を出力
	if agintUrikbnFlg = 1 and trim(apFcOwnerKigyoCd)="" then
		agstrSql2 = agstrSql2 & "2,1,"		'表示区分に2(支払項目1・2表示)、総合計表示区分に1をセット
		agstrSql2 = agstrSql2 & "SUM(その他回数)  AS その他回数, SUM(その他金額)  AS その他金額,"
		agstrSql2 = agstrSql2 & "SUM(Rその他回数) AS Rその他回数,SUM(Rその他金額) AS Rその他金額,"
		agstrSql2 = agstrSql2 & "SUM(支払1回数)  AS 支払1回数, SUM(支払1金額)  AS 支払1金額,"
		agstrSql2 = agstrSql2 & "SUM(支払2回数)  AS 支払2回数, SUM(支払2金額)  AS 支払2金額,"
		agstrSql2 = agstrSql2 & "SUM(R支払1回数) AS R支払1回数,SUM(R支払1金額) AS R支払1金額,"
		agstrSql2 = agstrSql2 & "SUM(R支払2回数) AS R支払2回数,SUM(R支払2金額) AS R支払2金額"
	else
		agstrSql2 = agstrSql2 & "0,1,"		'表示区分に0(支払項目1・2非表示)、総合計表示区分に1をセット
		agstrSql2 = agstrSql2 & "SUM(支払1回数) + SUM(支払2回数) + SUM(その他回数) AS その他回数,"
		agstrSql2 = agstrSql2 & "SUM(支払1金額) + SUM(支払2金額) + SUM(その他金額) AS その他金額,"
		agstrSql2 = agstrSql2 & "SUM(R支払1回数) + SUM(R支払2回数) + SUM(Rその他回数) AS Rその他回数,"
		agstrSql2 = agstrSql2 & "SUM(R支払1金額) + SUM(R支払2金額) + SUM(Rその他金額) AS Rその他金額,"
		agstrSql2 = agstrSql2 & "0 AS 支払1回数,0 AS 支払1金額,0 AS 支払2回数,0 AS 支払2金額,"
		agstrSql2 = agstrSql2 & "0 AS R支払1回数,0 AS R支払1金額,0 AS R支払2回数,0 AS R支払2金額"
	end if

	agstrSql2 = agstrSql2 & ",'" & agstrHeader & "' AS 対象期間 "
	agstrSql2 = agstrSql2 & ",'" & agstrDateF  & "' AS 対象日FROM "
	agstrSql2 = agstrSql2 & ",'" & agstrDateT  & "' AS 対象日TO "
	agstrSql2 = agstrSql2 & ",'" & agstrRuikeiDateF & "' AS 累計対象日FROM "
	agstrSql2 = agstrSql2 & ",'" & agstrRuikeiDateT & "' AS 累計対象日TO "
	agstrSql2 = agstrSql2 & ","  & agintJyoken & "  AS 検索条件 "
	agstrSql2 = agstrSql2 & ","  & agintRuikeiFlg   & " AS 累計ﾌﾗｸﾞ "
	agstrSql2 = agstrSql2 & ",SUM(値割引税) AS 値割引税,SUM(R値割引税) AS R値割引税, "
    agstrSql2 = agstrSql2 & "SUM(ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数) AS ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数,SUM(ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額) AS ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額,"  
    agstrSql2 = agstrSql2 & "SUM(会計前一括取消件数) AS 会計前一括取消件数,SUM(会計前一括取消金額) AS 会計前一括取消金額,"  
	agstrSql2 = agstrSql2 & "SUM(Rﾊﾝﾃﾞｨﾒﾆｭｰ取消件数) AS Rﾊﾝﾃﾞｨﾒﾆｭｰ取消件数,SUM(Rﾊﾝﾃﾞｨﾒﾆｭｰ取消金額) AS Rﾊﾝﾃﾞｨﾒﾆｭｰ取消金額," 
	agstrSql2 = agstrSql2 & "SUM(R会計前一括取消件数) AS R会計前一括取消件数,SUM(R会計前一括取消金額) AS R会計前一括取消金額 " 
	agstrSql2 = agstrSql2 & ","  & apintReducedtaxrateCommentFlg   & " AS 注釈ﾌﾗｸﾞ "

	agstrSql2 = agstrSql2 & "FROM SVA_売上日報 " 
	agstrSql2 = agstrSql2 & "WHERE SESSIONID = '" & SESSION.SessionID & "'"
	agstrSql2 = agstrSql2 & "  AND 作成日時 = '" & pNow & "'" 

    xResultCode = cfExecuteSql_CPT(agstrSql2, Nothing, xResultCnt, "afTotalSQL(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		Exit Function
    End Select
	
	afTotalSQL = True

end function
%>


<%
function afUpdWK(pNow)
'************************************************************************
'*  関数名　　: function afUpdWK(pNow) 
'*  版数　　　: 001
'*  機能概要　: WKの支払部分更新
'*  引数　　　: pNow:作成日時
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*            : Rev 19.8.2   No.19_019 売上日報支払内訳の名称の不具合の件 by tamura
'*            : Rev 21.6.14   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
Dim xSql
Dim xIdx
Dim apDefKbn()
Dim apDefKbnCnt
Dim apTenKbn()
Dim apTenKbnCnt
Dim xarrSelTenpoCd
Dim xTableName

Dim i
Dim xKai
Dim xKin
Dim xRKai
Dim xRKin
Dim xResultCode
Dim xResultCnt

	afUpdWK = false

	agintUrikbnFlg = 0		'売上区分マスタの支払項目判定フラグ(0:データなし,1:企業1本,2:店舗設定あり)
	
	Select Case apintScreenId
	Case 0
		xTableName = "MT_店舗選択表示"
	Case 1
		xTableName = "MT_店舗選択表示_See"
	Case 2
		xTableName = "MT_店舗選択表示_Sor"
	Case else
		xTableName = "MT_店舗選択表示_Svr"
	End Select

	'◆売上区分マスタデータの反映◆
	'企業全体分設定があるか検索
    xSql = "SELECT 売上区分CD,支払項目名,優先順位,企業CD,店舗CD,売上区分 FROM " 
	xSql = xSql & "(SELECT 売上区分CD,支払項目名,優先順位,企業CD,店舗CD,売上区分 FROM M_売上区分 WITH(NOLOCK) "
    xSql = xSql & "UNION "
    xSql = xSql & "SELECT 売上区分CD,支払項目名,優先順位,企業CD,店舗CD,売上区分 FROM M_売上区分2 WITH(NOLOCK)) M "
	xSql = xSql & "WHERE 企業CD = " & aplngSelKigyoCd & " AND 店舗CD = 0 AND 売上区分 = 6 "
	xSql = xSql & "ORDER BY 優先順位,売上区分CD"

	'検索データの取得

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, apDefKbnCnt, apDefKbn, "afUpdWK(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		If CLng(apDefKbnCnt)>2 then
			apDefKbnCnt = 2
		End If
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
		Exit Function
    End Select

	'店舗分設定があるか検索
    xSql = "SELECT 売上区分CD,支払項目名,優先順位,企業CD,店舗CD,売上区分 FROM " 
	xSql = xSql & "(SELECT 売上区分CD,支払項目名,優先順位,企業CD,店舗CD,売上区分 FROM M_売上区分 WITH(NOLOCK) "
	xSql = xSql & "UNION "
	xSql = xSql & "SELECT 売上区分CD,支払項目名,優先順位,企業CD,店舗CD,売上区分 FROM M_売上区分2 WITH(NOLOCK)) M "
	xSql = xSql & "WHERE 企業CD = " & aplngSelKigyoCd & " AND 店舗CD <> 0 AND 売上区分 = 6 "
	xSql = xSql & "ORDER BY 優先順位,売上区分CD"

	'検索データの取得
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, apTenKbnCnt, apTenKbn, "afUpdWK(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS	'データあり(店舗分)
		agintUrikbnFlg = 2		'売上区分マスタの支払項目判定フラグ(0:データなし,1:企業1本,2:店舗設定あり)
		If apstrTenpoID = "0" Then
    			xarrSelTenpoCd = split(apstrSelTenpoTxt,",")
		Else 
    			xarrSelTenpoCd = split(apstrTenpoID,",")
		End If
		for xIdx = 0 to UBound(xarrSelTenpoCd)
			xKai  = ""
			xKin  = ""
			xRKai = ""
			xRKin = ""
			'更に選択店舗データとマッチするマスタデータを検索
			xSql = "SELECT 売上区分CD,支払項目名,優先順位,M.企業CD,M.店舗CD,売上区分 FROM ( "
			xSql = xSql & "SELECT 売上区分CD,支払項目名,優先順位,企業CD,店舗CD,売上区分 FROM M_売上区分 WITH(NOLOCK) "
			xSql = xSql & "UNION "
			xSql = xSql & "SELECT 売上区分CD,支払項目名,優先順位,企業CD,店舗CD,売上区分 FROM M_売上区分2 WITH(NOLOCK)) M "
		If apstrTenpoID <> "0" Then
			xSql = xSql & " INNER JOIN ("
			xSql = xSql &   cfGetSelectedTenpoSubQuery(apintScreenId, Session("Wk_ComCD"), Session("LogonId"), 0, "", aplngSelKigyoCd, xarrSelTenpoCd(xIdx))
			xSql = xSql & " ) WK_選択店舗 "
			xSql = xSql & " ON "
			xSql = xSql & "     M.企業CD = WK_選択店舗.企業CD "
			xSql = xSql & " AND M.店舗CD = WK_選択店舗.店舗CD "
		End If
			xSql = xSql & " WHERE M.企業CD = " & aplngSelKigyoCd & " "
		If apstrTenpoID = "0" Then
			xSql = xSql & " AND M.店舗CD = " & xarrSelTenpoCd(xIdx)
		End If
			xSql = xSql & " AND 売上区分 = 6 "
			'店舗絞込み

			xSql = xSql & " ORDER BY 優先順位,売上区分CD"

			'検索データの取得
            xResultCode = cfSelectArrayData_CPT(xSql, Nothing, apTenKbnCnt, apTenKbn, "afUpdWK(crw.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS	'データあり(特定店舗分)
				xSql = "UPDATE SVA_売上日報 SET " 
				xSql = xSql & " 支払1CD = " & apTenKbn(0,0) 
				xSql = xSql & ",支払1項目名 = '" & apTenKbn(1,0) & "'"
				xSql = xSql & ",支払1回数 = 計" & apTenKbn(0,0) & "回数"
				xSql = xSql & ",支払1金額 = 計" & apTenKbn(0,0) & "金額"
				xSql = xSql & ",R支払1回数 = R計" & apTenKbn(0,0) & "回数"
				xSql = xSql & ",R支払1金額 = R計" & apTenKbn(0,0) & "金額"

				'集計対象の支払項目を文字列連結：下部のSQLにて使用
				select case CLng(apTenKbnCnt)	'支払項目のレコード数に応じてその他金額を求める
				case 1,2		'支払項目が1～2つの場合：2つまでは帳票表示可能なのでその他金額は0
					xKai  = "0"
					xKin  = "0"
					xRKai = "0"
					xRKin = "0"
				case else		'支払項目が3つ以上の場合
					for i=2 to apTenKbnCnt - 1
						xKai = xKai & "計" & apTenKbn(0,i) & "回数+"
						xKin = xKin & "計" & apTenKbn(0,i) & "金額+"
						xRKai = xRKai & "R計" & apTenKbn(0,i) & "回数+"
						xRKin = xRKin & "R計" & apTenKbn(0,i) & "金額+"
					next
					'文字列末尾の余計な符号をカット
					xKai = left(xKai,len(xKai) - 1)
					xKin = left(xKin,len(xKin) - 1)
					xRKai = left(xRKai,len(xRKai) - 1)
					xRKin = left(xRKin,len(xRKin) - 1)
				end select

				if CLng(apTenKbnCnt)=1 then
					'支払項目1つの場合：その他分はマスタの支払項目1番目以外全てとなる
					xSql = xSql & ",その他回数  = (" & xKai & ")"
					xSql = xSql & ",その他金額  = (" & xKin & ")"
					xSql = xSql & ",Rその他回数 = (" & xRKai & ")"
					xSql = xSql & ",Rその他金額 = (" & xRKin & ")"
					xSql = xSql & ",表示区分 = 1"
				else
					'支払項目2つの場合：その他分はマスタの支払項目1～2番目以外全てとなる
					xSql = xSql & ",支払2CD = " & apTenKbn(0,1) 
					xSql = xSql & ",支払2項目名 = '" & apTenKbn(1,1) & "'" 
					xSql = xSql & ",支払2回数 = 計" & apTenKbn(0,1) & "回数"
					xSql = xSql & ",支払2金額 = 計" & apTenKbn(0,1) & "金額"
					xSql = xSql & ",その他回数 = (" & xKai & ")"
					xSql = xSql & ",その他金額 = (" & xKin & ")"
					xSql = xSql & ",R支払2回数 = R計" & apTenKbn(0,1) & "回数"
					xSql = xSql & ",R支払2金額 = R計" & apTenKbn(0,1) & "金額"
					xSql = xSql & ",Rその他回数 = (" & xRKai & ")"
					xSql = xSql & ",Rその他金額 = (" & xRKin & ")"
					xSql = xSql & ",表示区分 = 2"
				end if
				xSql = xSql & " WHERE 企業CD = " & aplngSelKigyoCd 
				If apstrTenpoID = "0" Then
					xSql = xSql & " AND 店舗CD = " & xarrSelTenpoCd(xIdx)
				Else		
					xSql = xSql & "   AND 店舗CD =( SELECT 表示店舗CD FROM " & xTableName & " WHERE ﾛｸﾞｵﾝ企業CD = " &  Session("Wk_ComCD")
					xSql = xSql & "   AND 表示店舗区分 = 0 AND 表示企業CD = '" & aplngSelKigyoCd & "' AND 表示順 = '" & xarrSelTenpoCd(xIdx)  & "'  "
					if apintScreenId = 3 then
						xSql = xSql & " AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & Session("LogonId") & "' "
					end if
					xSql = xSql & " )  "
				End If
					xSql = xSql & "   AND 作成日時 = '" & pNow & "'" 
					xSql = xSql & "   AND SESSIONID = '" & SESSION.SessionID & "'"
               
            Case SQL_DATA_NONE	'特定店舗データなし⇒企業全体分を使用
				if CLng(apDefKbnCnt) <> 0 then
					xSql = "UPDATE SVA_売上日報 SET " 
					xSql = xSql & " 支払1CD = " & apDefKbn(0,0) 
					xSql = xSql & ",支払1項目名 = '" & apDefKbn(1,0) & "'"
					xSql = xSql & ",支払1回数 = 計" & apDefKbn(0,0) & "回数"
					xSql = xSql & ",支払1金額 = 計" & apDefKbn(0,0) & "金額"
					xSql = xSql & ",R支払1回数 = R計" & apDefKbn(0,0) & "回数"
					xSql = xSql & ",R支払1金額 = R計" & apDefKbn(0,0) & "金額"

					'集計対象の支払項目を文字列連結：下部のSQLにて使用
					select case CLng(apDefKbnCnt)	'支払項目のレコード数に応じてその他金額を求める
					case 1,2		'支払項目が1～2つの場合：2つまでは帳票表示可能なのでその他金額は0
						xKai  = "0"
						xKin  = "0"
						xRKai = "0"
						xRKin = "0"
					case else		'支払項目が3つ以上の場合
						for i=2 to apDefKbnCnt - 1
							xKai = xKai & "計" & apDefKbn(0,i) & "回数+"
							xKin = xKin & "計" & apDefKbn(0,i) & "金額+"
							xRKai = xRKai & "R計" & apDefKbn(0,i) & "回数+"
							xRKin = xRKin & "R計" & apDefKbn(0,i) & "金額+"
						next
						'文字列末尾の余計な符号をカット
						xKai = left(xKai,len(xKai) - 1)
						xKin = left(xKin,len(xKin) - 1)
						xRKai = left(xRKai,len(xRKai) - 1)
						xRKin = left(xRKin,len(xRKin) - 1)
					end select

					if CLng(apDefKbnCnt)=1 then
						'支払項目1つの場合：その他分は支払項目1の分以外全てとなる
						xSql = xSql & ",その他回数  = (" & xKai & ")"
						xSql = xSql & ",その他金額  = (" & xKin & ")"
						xSql = xSql & ",Rその他回数 = (" & xRKai & ")"
						xSql = xSql & ",Rその他金額 = (" & xRKin & ")"
						xSql = xSql & ",表示区分 = 1"
					else
						'支払項目2つの場合：その他分は支払項目1+2の分以外全てとなる
						xSql = xSql & ",支払2CD = " & apDefKbn(0,1) 
						xSql = xSql & ",支払2項目名 = '" & apDefKbn(1,1) & "'" 
						xSql = xSql & ",支払2回数 = 計" & apDefKbn(0,1) & "回数"
						xSql = xSql & ",支払2金額 = 計" & apDefKbn(0,1) & "金額"
						xSql = xSql & ",その他回数 = (" & xKai & ")"
						xSql = xSql & ",その他金額 = (" & xKin & ")"
						xSql = xSql & ",R支払2回数 = R計" & apDefKbn(0,1) & "回数"
						xSql = xSql & ",R支払2金額 = R計" & apDefKbn(0,1) & "金額"
						xSql = xSql & ",Rその他回数 = (" & xRKai & ")"
						xSql = xSql & ",Rその他金額 = (" & xRKin & ")"
						xSql = xSql & ",表示区分 = 2"
					end if

					xSql = xSql & " WHERE 企業CD = " & aplngSelKigyoCd 
					If apstrTenpoID = "0" Then
						xSql = xSql & " AND 店舗CD = " & xarrSelTenpoCd(xIdx)
					Else		
						xSql = xSql & "   AND 店舗CD =( SELECT 表示店舗CD FROM " & xTableName & " WHERE ﾛｸﾞｵﾝ企業CD = " &  Session("Wk_ComCD")
						xSql = xSql & "   AND 表示店舗区分 = 0 AND 表示企業CD = '" & aplngSelKigyoCd & "' AND 表示順 = '" & xarrSelTenpoCd(xIdx)  & "'  "
						if apintScreenId = 3 then
							xSql = xSql & " AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & Session("LogonId") & "' "
						end if
						xSql = xSql & " )  "
					End If
					xSql = xSql & "   AND 作成日時 = '" & pNow & "'" 
					xSql = xSql & "   AND SESSIONID = '" & SESSION.SessionID & "'"
				end if
            Case Else
                'SQL_NG
                Exit Function
            End Select

            xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afUpdWK(crw.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                Exit Function
            End Select
		next
    Case SQL_DATA_NONE		'データなし⇒企業全体分を使用
		if CLng(apDefKbnCnt) <> 0 then
			agintUrikbnFlg = 1		'売上区分マスタの支払項目判定フラグ(0:データなし,1:企業1本,2:店舗設定あり)

			xSql = "UPDATE SVA_売上日報 SET " 
			xSql = xSql & " 支払1CD = " & apDefKbn(0,0) 
			xSql = xSql & ",支払1項目名 = '" & apDefKbn(1,0) & "'"
			xSql = xSql & ",支払1回数 = 計" & apDefKbn(0,0) & "回数"
			xSql = xSql & ",支払1金額 = 計" & apDefKbn(0,0) & "金額"
			xSql = xSql & ",R支払1回数 = R計" & apDefKbn(0,0) & "回数"
			xSql = xSql & ",R支払1金額 = R計" & apDefKbn(0,0) & "金額"

			'集計対象の支払項目を文字列連結：下部のSQLにて使用
			select case CLng(apDefKbnCnt)	'支払項目のレコード数に応じてその他金額を求める
			case 1,2		'支払項目が1～2つの場合：2つまでは帳票表示可能なのでその他金額は0
				xKai  = "0"
				xKin  = "0"
				xRKai = "0"
				xRKin = "0"
			case else		'支払項目が3つ以上の場合
				for i=2 to apDefKbnCnt - 1
					xKai = xKai & "計" & apDefKbn(0,i) & "回数+"
					xKin = xKin & "計" & apDefKbn(0,i) & "金額+"
					xRKai = xRKai & "R計" & apDefKbn(0,i) & "回数+"
					xRKin = xRKin & "R計" & apDefKbn(0,i) & "金額+"
				next
				'文字列末尾の余計な符号をカット
				xKai = left(xKai,len(xKai) - 1)
				xKin = left(xKin,len(xKin) - 1)
				xRKai = left(xRKai,len(xRKai) - 1)
				xRKin = left(xRKin,len(xRKin) - 1)
			end select

			if CLng(apDefKbnCnt)=1 then
				'支払項目1つの場合：その他分は支払項目1の分以外全てとなる
				xSql = xSql & ",その他回数  = (" & xKai & ")"
				xSql = xSql & ",その他金額  = (" & xKin & ")"
				xSql = xSql & ",Rその他回数 = (" & xRKai & ")"
				xSql = xSql & ",Rその他金額 = (" & xRKin & ")"
				xSql = xSql & ",表示区分 = 1"
			else
				'支払項目2つの場合：その他分は支払項目1+2の分以外全てとなる
				xSql = xSql & ",支払2CD = " & apDefKbn(0,1) 
				xSql = xSql & ",支払2項目名 = '" & apDefKbn(1,1) & "'" 
				xSql = xSql & ",支払2回数 = 計" & apDefKbn(0,1) & "回数"
				xSql = xSql & ",支払2金額 = 計" & apDefKbn(0,1) & "金額"
				xSql = xSql & ",その他回数 = (" & xKai & ")"
				xSql = xSql & ",その他金額 = (" & xKin & ")"
				xSql = xSql & ",R支払2回数 = R計" & apDefKbn(0,1) & "回数"
				xSql = xSql & ",R支払2金額 = R計" & apDefKbn(0,1) & "金額"
				xSql = xSql & ",Rその他回数 = (" & xRKai & ")"
				xSql = xSql & ",Rその他金額 = (" & xRKin & ")"
				xSql = xSql & ",表示区分 = 2"
			end if
			xSql = xSql & " WHERE 企業CD = " & aplngSelKigyoCd
			xSql = xSql & "   AND 作成日時 = '" & pNow & "'" 
			xSql = xSql & "   AND SESSIONID = '" & SESSION.SessionID & "'"

            xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afUpdWK(crw.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                Exit Function
            End Select
		end if
    
    Case Else
        'SQL_NG
		Exit Function
    End Select
	
	afUpdWK = true
	
end function
%>

<%
Function afUpdTikectCredit(apstrNow)
'************************************************************************
'*  関数名　　: function afUpdTikectCredit
'*  版数　　　: 001
'*  機能概要　: 作成されたワークテーブルのチケット情報部分を更新
'*  引数　　　: apstrNow:作成日時
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
	Dim xSql
	Dim xWkTbl()
	Dim xWkCnt
	Dim xIdx
	Dim xJdx
	Dim xKdx
	Dim xintLoopCnt
	Dim xKigyoCd
	Dim xTenpoCd
	Dim xArrTicket()
    Dim xResultCode
    Dim xResultCnt

	afUpdTikectCredit = False

	' 既にSVA_売上日報に登録されたデータを取得
	xSql = "select 企業CD, 店舗CD from SVA_売上日報 "
	xSql = xSql & " where SESSIONID = '" & SESSION.SessionID & "' "
	xSql = xSql & " and 作成日時 = '" & apstrNow & "' "
	xSql = xSql & " order by 企業CD, 店舗CD "
		
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xWkCnt, xWkTbl, "afUpdTikectCredit(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
		Exit Function
    End Select

	' 取得した件数分処理
	For xIdx = 0 To xWkCnt - 1
		' 企業CD, 店舗CD, 処理件数に初期値を設定
		xKigyoCd = xWkTbl(0, xIdx)
		xTenpoCd = xWkTbl(1, xIdx)
		
		'配列にダミーデータ作成
		Erase xArrTicket
		Redim xArrTicket(4, 0)
		If Cstr(xTenpoCd) <> "99999" Then
			'通常ページ
			If aglngMeisaiHyouji = 0 Then

				'チケット優先の場合
				If Not(afUpdWK2(apstrNow, xKigyoCd, xTenpoCd, xArrTicket)) Then
					Exit Function
				End If
				If Not(afUpdWK3(apstrNow, xKigyoCd, xTenpoCd, xArrTicket)) Then
					Exit Function
				End If
			Else
				'クレジット優先の場合
				If Not(afUpdWK3(apstrNow, xKigyoCd, xTenpoCd, xArrTicket)) Then
					Exit Function
				End If
				If Not(afUpdWK2(apstrNow, xKigyoCd, xTenpoCd, xArrTicket)) Then
					Exit Function
				End If
			End If
			
			'取得したﾁｹｯﾄﾃﾞｰﾀ配列をﾜｰｸに登録(5件につき1レコード)、帳票の枠線表示のために最低でも2レコード登録する
			If UBound(xArrTicket,2) <> 0 Then
				xintLoopCnt = Fix((UBound(xArrTicket,2) - 1) / 5)
				If xintLoopCnt = 0 Then
					xintLoopCnt = 1
				End If
			Else
				xintLoopCnt = 1
			End If
			
			'ダミーデータ以外のデータがある場合のみ実行
			For xJdx = 0 To xintLoopCnt
				xSql = ""
				xSql = xSql & "INSERT INTO SVA_売上日報_ﾁｹｯﾄ ( "
				xSql = xSql & "       SESSIONID"
				xSql = xSql & "     , 作成日時"
				xSql = xSql & "     , 企業CD"
				xSql = xSql & "     , 店舗CD"
				xSql = xSql & "     , 連番"
				For xKdx = 1 To 5
					xSql = xSql & "     , ﾁｹｯﾄCD" & xKdx
					xSql = xSql & "     , ﾁｹｯﾄ名称" & xKdx
					xSql = xSql & "     , 件数" & xKdx
					xSql = xSql & "     , 金額" & xKdx
					xSql = xSql & "     , 売上区分" & xKdx
				Next
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       '" & Session.SessionID & "'"
				xSql = xSql & "     , '" & apstrNow & "'"
				xSql = xSql & "     ,  " & xKigyoCd
				xSql = xSql & "     ,  " & xTenpoCd
				xSql = xSql & "     ,  " & (xJdx + 1)
				For xKdx = 1 To 5
					If ((xJdx * 5) + xKdx) <= UBound(xArrTicket,2) Then
						'データが存在する場合
						xSql = xSql & "     ,  " & xArrTicket(0, ((xJdx * 5) + xKdx))
						xSql = xSql & "     , '" & xArrTicket(1, ((xJdx * 5) + xKdx)) & "'"
						xSql = xSql & "     ,  " & xArrTicket(2, ((xJdx * 5) + xKdx))
						xSql = xSql & "     ,  " & xArrTicket(3, ((xJdx * 5) + xKdx))
						xSql = xSql & "     ,  " & xArrTicket(4, ((xJdx * 5) + xKdx))
					Else
						'データが存在しない場合
						xSql = xSql & "     , Null"
						xSql = xSql & "     , Null"
						xSql = xSql & "     , Null"
						xSql = xSql & "     , Null"
						xSql = xSql & "     , Null"
					End If
				Next
				xSql = xSql & ")"
					
				'SQL実行
                xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afUpdTikectCredit(crw.asp)", SESSION("PROCID"), False)
                Select Case xResultCode
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
					Exit Function
                End Select					
			Next
			
		Else
			'総合計ページ
			If Not(afUpdWK4(apstrNow, xKigyoCd)) Then
				Exit Function
			End If
			
		End If
		
		
	Next

	afUpdTikectCredit = True
	Exit Function
End Function
%>

<%
function afUpdWK2(pNow, pKigyoCd, pTenpoCd, pArrData)
'************************************************************************
'*  関数名　　: function afUpdWK2() 
'*  版数　　　: 001
'*  機能概要　: WKの支払部分更新
'*  引数　　　: pNow:作成日時 pKigyoCd:対象企業CD, pTenpoCd:対象店舗CD pArrData:ﾁｹｯﾄﾃﾞｰﾀ配列
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xstrChicketF				'チケット売上ファイル
	Dim xstrWhereDateC				'SQL文の日付部分（チケットF）
	Dim xChicket()
	Dim xChicketCnt
    Dim xResultCode
	
	afUpdWK2 = False	
	'◆ 使用するファイル名・フィールド名・対象日付・累計日付を取得 ◆
	Select Case agintJyoken
		Case 1	'年指定の場合
			'xstrChicketF    = "A_月別ﾁｹｯﾄ売上F"
            xstrChicketF  = cfGetJissekiDataSubQuery("A_月別ﾁｹｯﾄ売上F", apstrUriagebiF, apstrUriagebiT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, pKigyoCd, Request("selTenpo"), "", False)
		    xstrWhereDateC  = " AND 売上年度 BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "' "
		Case 2	'月指定の場合
			'xstrChicketF    = "A_月別ﾁｹｯﾄ売上F"
            xstrChicketF  = cfGetJissekiDataSubQuery("A_月別ﾁｹｯﾄ売上F", apstrUriagebiF, apstrUriagebiT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, pKigyoCd, Request("selTenpo"), "", False)
		    xstrWhereDateC  = " AND 売上年月 BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "' "
		Case 3	'日指定の場合
			'xstrChicketF    = "A_日別ﾁｹｯﾄ売上F"
            xstrChicketF  = cfGetJissekiDataSubQuery("A_日別ﾁｹｯﾄ売上F", apstrUriagebiF, apstrUriagebiT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, pKigyoCd, Request("selTenpo"), "", False)
		    xstrWhereDateC  = " AND 売上日 BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "' "
	End Select	

	'売上支払明細ファイル
	xSql = "SELECT 企業CD,店舗CD,ﾁｹｯﾄCD,ﾁｹｯﾄ名称,"
	xSql = xSql & "SUM(件数) AS 件数,"
	xSql = xSql & "SUM(金額) AS 金額 "
	xSql = xSql & "FROM " & xstrChicketF & " "
	xSql = xSql & " where 企業CD = " & pKigyoCd
	xSql = xSql & " and 店舗CD = " & pTenpoCd
	xSql = xSql & " " & xstrWhereDateC & " " 
	xSql = xSql & "GROUP BY 企業CD,店舗CD,ﾁｹｯﾄCD,ﾁｹｯﾄ名称 " 
	xSql = xSql & "ORDER BY 企業CD,店舗CD,ﾁｹｯﾄCD "
	'検索データの取得
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xChicketCnt, xChicket, "afUpdWK2(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'データ無しの場合
		afUpdWK2 = True
		Exit Function
    Case Else
        'SQL_NG
		Exit Function
    End Select
	
	'取得データごとに配列に追加
	For xIdx = 0 To (xChicketCnt - 1)
		
		'配列確保
		Redim Preserve pArrData(4, (UBound(pArrData, 2) + 1))
		'確保した配列にデータ挿入
		pArrData(0, UBound(pArrData, 2)) = xChicket(2, xIdx)
		pArrData(1, UBound(pArrData, 2)) = xChicket(3, xIdx)
		pArrData(2, UBound(pArrData, 2)) = xChicket(4, xIdx)
		pArrData(3, UBound(pArrData, 2)) = xChicket(5, xIdx)
		pArrData(4, UBound(pArrData, 2)) = "2"
		
	Next
	
	'正常終了
	afUpdWK2 = True
	
End Function
%>

<%
Function afUpdWK3(pNow, pKigyoCd, pTenpoCd, pArrData)
'************************************************************************
'*  関数名　　: function afUpdWK3() 
'*  版数　　　: 001
'*  機能概要　: クレジット情報更新
'*  引数　　　: pNow:作成日時 pKigyoCd:対象企業CD, pTenpoCd:対象店舗CD pArrData:ﾁｹｯﾄﾃﾞｰﾀ配列
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*		　　　: Rev 12.1.31 NEC/日幸商事(No337)対応 by 高木
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*            : Rev 21.6.14   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
	Dim xSql
	Dim xIdx
	
	Dim apUriKbn()
	Dim apUriKbnCnt

    Dim xResultCode

'--- ▼ （Rev 12.1.31）
	'--- 売上支払明細F
	Dim xCreditShiharaiF
	Dim xCreditShiharaiF2
	Dim xCreditShiharai()
	Dim xCreditShiharaiCnt
	
	'--- 売上ｸﾚｼﾞｯﾄF
	Dim xCredit()
	Dim xCreditCnt
	Dim xCreditDataSql		'--- ｸﾚｼﾞｯﾄ売上取得SQL格納用
	Dim xCreditDataFlg		'--- ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀの有無（ﾃﾞｰﾀ　0:なし、1:あり）
	
	'--- 差分ﾃﾞｰﾀ
	DIm xSubtractData()		'--- ｸﾚｼﾞｯﾄ売上と売上支払明細(ｸﾚｼﾞｯﾄﾃﾞｰﾀ)の差分ﾃﾞｰﾀ
	DIm xSubtractDataCnt	'--- ｸﾚｼﾞｯﾄ売上と売上支払明細(ｸﾚｼﾞｯﾄﾃﾞｰﾀ)の差分ﾃﾞｰﾀ件数
	Dim xCompareFlg			'--- ｸﾚｼﾞｯﾄ売上と売上支払明細(ｸﾚｼﾞｯﾄﾃﾞｰﾀ)の差分の有無ﾌﾗｸﾞ（差分　0:なし、1:あり）
	
	Dim xWhereDate
	Dim xTableNm
	Dim xTableNm2
	Dim xDateColumn
'--- ▲ （Rev 12.1.31）


	afUpdWK3 = False

'--- ▼ （Rev 12.1.31）
	Select Case agintJyoken
	Case 1,2	'年度,月度
		xDateColumn		= "売上年月"
	Case 3		'日
		xDateColumn		= "売上日"
	End Select

	'--- ■①検索対象のｸﾚｼﾞｯﾄ売上Fのﾃﾞｰﾀ有無
	if Not(afGetCreditData(pKigyoCd, pTenpoCd, xDateColumn, xCreditDataSql, xCreditDataFlg)) then
		Exit Function
	End if

	if xCreditDataFlg = 1 then
	'--- ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀありの場合

		'--- ■②検索対象のｸﾚｼﾞｯﾄ売上と売上支払明細(ｸﾚｼﾞｯﾄﾃﾞｰﾀ)の差分の有無
		if Not(afCompareData(pKigyoCd, pTenpoCd, xDateColumn, xCreditDataSql, xSubtractDataCnt, xSubtractData, xCompareFlg)) then
			Exit Function
		End if
		
		'--- 企業、店舗、ｸﾚｼﾞｯﾄCD、ｸﾚｼﾞｯﾄ名、件数計、金額計のﾃﾞｰﾀを格納
		'--- ■③検索対象のｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀ取得
		if Not(afMakeCreditData(xDateColumn, xCreditDataSql, xCreditCnt, xCredit)) then
			Exit Function
		End if

		'--- ■③-1検索対象のｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀ取得
		if xCreditCnt > 0 then

			for xIdx = 0 to xCreditCnt - 1
				'配列確保
				Redim Preserve pArrData(4, (UBound(pArrData, 2) + 1))
				'確保した配列にデータ挿入
				pArrData(0, UBound(pArrData, 2)) = xCredit(2, xIdx)
				pArrData(1, UBound(pArrData, 2)) = xCredit(3, xIdx)
				pArrData(2, UBound(pArrData, 2)) = xCredit(4, xIdx)
				pArrData(3, UBound(pArrData, 2)) = xCredit(5, xIdx)
				pArrData(4, UBound(pArrData, 2)) = "1"
			next
		end if
		
		'--- ■④差分のありの場合、差分ﾃﾞｰﾀを登録用に変数格納
		if xCompareFlg = 1 then

			if xSubtractDataCnt > 0 then
				' 件数と金額が共に0の場合はこのクレジットの情報処理を行わない
				If CDbl(xSubtractData(2, 0)) > 0 or CDbl(xSubtractData(3, 0)) > 0 Then
						
					'配列確保
					Redim Preserve pArrData(4, (UBound(pArrData, 2) + 1))
					'確保した配列にデータ挿入
					pArrData(0, UBound(pArrData, 2)) = "999999999"
					pArrData(1, UBound(pArrData, 2)) = "その他"
					pArrData(2, UBound(pArrData, 2)) = xSubtractData(2, 0)
					pArrData(3, UBound(pArrData, 2)) = xSubtractData(3, 0)
					pArrData(4, UBound(pArrData, 2)) = "1"

				End If
			End If
		End If
		
	else
	'--- ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀなしの場合（既存の処理）
		
	'--- ▼ （Rev 12.1.31 修正）
	'--- 条件「支払項目名 <> ''」を削除、M_売上区分2の取得を追加
		' 処理対象の企業・店舗に対して売上区分の設定があるか調べる
		xSql = "select 企業CD, 店舗CD, 売上区分CD, 支払項目名 from M_売上区分 "
		xSql = xSql & " where 企業CD = " & pKigyoCd & " and 店舗CD = " & pTenpoCd
		xSql = xSql & " UNION"
		xSql = xSql & " select 企業CD, 店舗CD, 売上区分CD, 支払項目名 from M_売上区分2 "
		xSql = xSql & " where 企業CD = " & pKigyoCd & " and 店舗CD = " & pTenpoCd
		xSql = xSql & " order by 売上区分CD "
	'--- ▲ （Rev 12.1.31 修正）

        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, apUriKbnCnt, apUriKbn, "afUpdWK3(crw.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
			' 店舗単位での売上区分の設定があるか調べる
			xSql = "select 企業CD, 店舗CD, 売上区分CD, 支払項目名 from M_売上区分 "
			xSql = xSql & " where 企業CD = " & pKigyoCd & " and 店舗CD = " & pTenpoCd
			xSql = xSql & " and 売上区分 = 1"
			xSql = xSql & " UNION"
			xSql = xSql & " select 企業CD, 店舗CD, 売上区分CD, 支払項目名 from M_売上区分2 "
			xSql = xSql & " where 企業CD = " & pKigyoCd & " and 店舗CD = " & pTenpoCd
			xSql = xSql & " and 売上区分 = 1"
			xSql = xSql & " order by 売上区分CD "
            xResultCode = cfSelectArrayData_CPT(xSql, Nothing, apUriKbnCnt, apUriKbn, "afUpdWK3(crw.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
				' クレジットの情報はないので処理終了
				afUpdWK3 = True
				Exit Function
            Case Else
                'SQL_NG
				Exit Function
            End Select
        Case SQL_DATA_NONE
		    '--- ▼ （Rev 12.1.31 修正）
		    '--- 条件「支払項目名 <> ''」を削除、M_売上区分2の取得を追加
			' 企業単位での売上区分の設定があるか調べる
			xSql = "select 企業CD, 店舗CD, 売上区分CD, 支払項目名 from M_売上区分 "
			xSql = xSql & " where 企業CD = " & pKigyoCd & " and 店舗CD = 0 "
			xSql = xSql & " and 売上区分 = 1"
			xSql = xSql & " UNION"
			xSql = xSql & " select 企業CD, 店舗CD, 売上区分CD, 支払項目名 from M_売上区分2 "
			xSql = xSql & " where 企業CD = " & pKigyoCd & " and 店舗CD = 0 "
			xSql = xSql & " and 売上区分 = 1"
			xSql = xSql & " order by 売上区分CD "
		    '--- ▲ （Rev 12.1.31 修正）
            xResultCode = cfSelectArrayData_CPT(xSql, Nothing, apUriKbnCnt, apUriKbn, "afUpdWK3(crw.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
				' クレジットの情報はないので処理終了
				afUpdWK3 = True
				Exit Function
            Case Else
                'SQL_NG
				Exit Function
            End Select
        Case Else
            'SQL_NG
			Exit Function
        End Select

	'--- ▼ （Rev 12.1.31 修正）
		' 使用するテーブル、対象日付を設定
		Select Case agintJyoken
		Case 1		' 年が選択されている場合
			xTableNm	= "A_月別売上支払明細F"
			xTableNm2	= "A_月別売上支払明細F2"
	        apstrCreditShiharaiF  = cfGetJissekiDataSubQuery(xTableNm, apstrUriagebiF, apstrUriagebiT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, pKigyoCd, Request("selTenpo"), "", False)
	        apstrCreditShiharaiF2 = cfGetJissekiDataSubQuery(xTableNm2,apstrUriagebiF, apstrUriagebiT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, pKigyoCd, Request("selTenpo"), "", False)
				
			xWhereDate = " AND LEFT(" & xTableNm & ".売上年月, 4) BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "' "
		Case 2		' 月が選択されている場合
			xTableNm	= "A_月別売上支払明細F"
			xTableNm2	= "A_月別売上支払明細F2"
	        apstrCreditShiharaiF  = cfGetJissekiDataSubQuery(xTableNm, apstrUriagebiF, apstrUriagebiT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, pKigyoCd, Request("selTenpo"), "", False)
	        apstrCreditShiharaiF2 = cfGetJissekiDataSubQuery(xTableNm2,apstrUriagebiF, apstrUriagebiT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, pKigyoCd, Request("selTenpo"), "", False)
				
			xWhereDate = " AND " & xTableNm & ".売上年月 BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "' "
		Case 3		' 日が選択されている場合
			xTableNm	= "A_日別売上支払明細F"
			xTableNm2	= "A_日別売上支払明細F2"
	        apstrCreditShiharaiF  = cfGetJissekiDataSubQuery(xTableNm, apstrUriagebiF, apstrUriagebiT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, pKigyoCd, Request("selTenpo"), "", False)
	        apstrCreditShiharaiF2 = cfGetJissekiDataSubQuery(xTableNm2,apstrUriagebiF, apstrUriagebiT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, pKigyoCd, Request("selTenpo"), "", False)
				
			xWhereDate = " AND " & xTableNm & ".売上日 BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "' "
		End Select
	'--- ▲ （Rev 12.1.31 修正）

		For xIdx = 0 To apUriKbnCnt - 1

		'--- ▼ （Rev 12.1.31 修正）
			' 取得した売上区分(クレジット)分データを探して更新
			xSql = ""
			xSql = xSql & " SELECT"
			xSql = xSql & "		 " & xTableNm & ".企業CD"
			xSql = xSql & "		," & xTableNm & ".店舗CD "
			xSql = xSql & "		," & apUriKbn(2, xIdx) & " as ﾁｹｯﾄCD "
			if apUriKbn(3, xIdx) = "" then
				xSql = xSql & "		,'その他クレジット' as ﾁｹｯﾄ名称 "
			else
				xSql = xSql & "		,'" & apUriKbn(3, xIdx) & "' as ﾁｹｯﾄ名称 "
			end if
			xSql = xSql & "		,SUM(計" & apUriKbn(2, xIdx) & "回数) as 件数 "
			xSql = xSql & "		,SUM(計" & apUriKbn(2, xIdx) & "金額) as 金額 "
			xSql = xSql & " FROM"
			xSql = xSql & "		" & apstrCreditShiharaiF		'--- ﾃｰﾌﾞﾙ1
			xSql = xSql & "		LEFT JOIN"
			xSql = xSql & "		" & apstrCreditShiharaiF2		'--- ﾃｰﾌﾞﾙ2
			xSql = xSql & "		ON"
			xSql = xSql & "			" & xTableNm & ".企業CD = " & xTableNm2 & ".企業CD"
			xSql = xSql & "		AND " & xTableNm & ".店舗CD = " & xTableNm2 & ".店舗CD"
			xSql = xSql & "		AND " & xTableNm & "." & xDateColumn & " = " & xTableNm2 & "." & xDateColumn
			xSql = xSql & " WHERE"
			xSql = xSql & "			" & xTableNm & ".企業CD = " & pKigyoCd
			xSql = xSql & "		AND " & xTableNm & ".店舗CD = " & pTenpoCd
			xSql = xSql & xWhereDate
			xSql = xSql & " GROUP BY"
			xSql = xSql & "		 " & xTableNm & ".企業CD"
			xSql = xSql & "		," & xTableNm & ".店舗CD"
		'--- ▲ （Rev 12.1.31 修正）

            xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCreditShiharaiCnt, xCreditShiharai, "afUpdWK3(crw.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
				If Not(IsNull(xCreditShiharai(4, 0)) or IsNull(xCreditShiharai(5, 0))) Then
					' 件数と金額が共に0の場合はこのクレジットの情報処理を行わない
					If CLng(xCreditShiharai(4, 0)) <> 0 And CLng(xCreditShiharai(5, 0)) <> 0 Then
						
						'配列確保
						Redim Preserve pArrData(4, (UBound(pArrData, 2) + 1))
						'確保した配列にデータ挿入
						pArrData(0, UBound(pArrData, 2)) = xCreditShiharai(2, 0)
						pArrData(1, UBound(pArrData, 2)) = xCreditShiharai(3, 0)
						pArrData(2, UBound(pArrData, 2)) = xCreditShiharai(4, 0)
						pArrData(3, UBound(pArrData, 2)) = xCreditShiharai(5, 0)
						pArrData(4, UBound(pArrData, 2)) = "1"
    				End If
				End If
            Case SQL_DATA_NONE
				' 対象データ無しなので次のレコードへ
            Case Else
                'SQL_NG
				Exit Function
            End Select
			
		Next
		 
	end if
'--- ▲ （Rev 12.1.31）


	'正常終了
	afUpdWK3 = True
	
End Function
%>

<%
Function afGetCreditData(vKigyoCd, vTenpoCd, vDateColumn, ByRef rCreditDataSql, ByRef rCreditDataFlg)
'************************************************************************
'*  関数名　　: afGetCreditData() 
'*  機能概要　: ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀの有無
'*  引数　　　: vKigyoCd		：企業CD
'*		　　　: vTenpoCd		：店舗CD
'*		　　　: vDateColumn		：取得条件項目名（売上日・売上年月）
'*		　　　: rCreditDataSql	：ｸﾚｼﾞｯﾄ売上取得SQL格納用
'*		　　　: rCreditDataFlg	：ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀの有無
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.1.31 新規作成 by 高木
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
Dim xSql
Dim xarrTempTbl()
Dim xintTempCnt
Dim xCreditTable
Dim xDateColumn
Dim xResultCode
	
	afGetCreditData = False

	Select Case agintJyoken
	Case 1	'--- 年度
		xCreditTable	= afGetJissekiDataSubQuery("A_月別ｸﾚｼﾞｯﾄ売上F", "A3", vKigyoCd)
		xDateColumn		= "LEFT(A3." & vDateColumn & ", 4)"
	Case 2	'--- 月度
		xCreditTable	= afGetJissekiDataSubQuery("A_月別ｸﾚｼﾞｯﾄ売上F", "A3", vKigyoCd)
		xDateColumn		= "A3." & vDateColumn
	Case 3	'--- 日
		xCreditTable	= afGetJissekiDataSubQuery("A_日別ｸﾚｼﾞｯﾄ売上F", "A3", vKigyoCd)
		xDateColumn		= "A3." & vDateColumn
	End Select

	xSql = ""
	xSql = xSql & "     " & xCreditTable
	xSql = xSql & "		INNER JOIN"
	xSql = xSql & "     M_店舗"
	xSql = xSql & "		ON" 
	xSql = xSql & "			A3.企業CD = M_店舗.企業CD"
	xSql = xSql & "		AND A3.店舗CD = M_店舗.店舗CD"
    xSql = xSql & "		INNER JOIN ("
    xSql = xSql & cfGetSelectedTenpoSubQuery(apintScreenId, Session("Wk_ComCD"), Session("LogonId"), 0, apstrMasterStartDate, apstrselKigyoCd, apstrTenpoID)
    xSql = xSql & "		) WK_選択店舗 "
    xSql = xSql & "		ON "
    xSql = xSql & "			M_店舗.企業CD = WK_選択店舗.企業CD "
    xSql = xSql & "		AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & " WHERE"
	xSql = xSql & "			A3.企業CD = " & vKigyoCd
	xSql = xSql & "		AND A3.店舗CD = " & vTenpoCd
	xSql = xSql & "		AND " & xDateColumn & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
	
	
	'--- ｸﾚｼﾞｯﾄﾃﾞｰﾀ取得sql格納
	rCreditDataSql = xSql

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     'X'"
	xSql = xSql & " FROM"
	xSql = xSql & rCreditDataSql
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xintTempCnt, xarrTempTbl, "afGetCreditData(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
	    '--- SQL_SUCCESS
		rCreditDataFlg = 1
    Case SQL_DATA_NONE, SQL_DATA_DEL
		rCreditDataFlg = 0
    Case Else
        'SQL_NG
        Exit Function
    End Select
	
	'正常終了
	afGetCreditData = True
End Function
%>

<%
Function afGetJissekiDataSubQuery(ByVal vTableName, ByVal vAlias, ByVal vKigyoCd)
'************************************************************************
'*  関数名　　: afGetJissekiDataSubQuery
'*  機能概要　: 指定テーブルのサブクエリを返却する
'*  引数　　　: 無し
'*  戻り値　　: サブクエリ
'*  備考　　　:
'*  更新履歴　: Rev 12.1.31 新規作成 by 高木
'************************************************************************
Dim xSubQuery
	
	xSubQuery = cfGetJissekiDataSubQuery(xTableNm, apstrUriagebiF, apstrUriagebiT, Right(Trim(CStr(SESSION("PROCID"))), 1), Session("Wk_ComCd"), SESSION("LOGONID"), 0, vKigyoCd, Request("selTenpo"), "", False)

	if xSubQuery = vTableName or xSubQuery = "" then
		afGetJissekiDataSubQuery = vTableName & " " & vAlias
	else
		afGetJissekiDataSubQuery = left(xSubQuery,instrrev(xSubQuery,vTableName)-1) & vAlias
	end if

End Function
%>

<%
Function afCompareData(vKigyoCd, vTenpoCd, vDateColumn, vCreditDataSql, ByRef rSubtractDataCnt, ByRef rSubtractData(), ByRef rCompareFlg)
'************************************************************************
'*  関数名　　: afCompareData() 
'*  機能概要　: ｸﾚｼﾞｯﾄ売上と売上支払明細(ｸﾚｼﾞｯﾄﾃﾞｰﾀ)の比較処理(差分の有無)
'*  引数　　　: vKigyoCd		：企業CD
'*		　　　: vTenpoCd		：店舗CD
'*		　　　: vDateColumn		：取得条件項目名（売上日・売上年月）
'*		　　　: vCreditDataSql	：ｸﾚｼﾞｯﾄ売上取得SQL
'*		　　　: rSubtractDataCnt：差分ﾃﾞｰﾀ件数
'*		　　　: rSubtractData	：差分ﾃﾞｰﾀ
'*		　　　: rCompareFlg		：差分の有無ﾌﾗｸﾞ
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.1.31 新規作成 by 高木
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*            : Rev 21.6.14   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
Dim xSql
	
Dim xTempTable
Dim xTempTable2
Dim xDateColumn
Dim xResultCode
	
	afCompareData = False
	

	' 使用するテーブル、対象日付を設定
	Select Case agintJyoken
	Case 1		' 年が選択されている場合
		xTempTable  = afGetJissekiDataSubQuery("A_月別売上支払明細F", "A", vKigyoCd)
		xTempTable2 = afGetJissekiDataSubQuery("A_月別売上支払明細F2","A2",vKigyoCd)
		xDateColumn = "LEFT(A." & vDateColumn & ",4)"

	Case 2		' 月が選択されている場合
		xTempTable  = afGetJissekiDataSubQuery("A_月別売上支払明細F", "A", vKigyoCd)
		xTempTable2 = afGetJissekiDataSubQuery("A_月別売上支払明細F2","A2",vKigyoCd)
		xDateColumn = "A." & vDateColumn

	Case 3		' 日が選択されている場合
		xTempTable  = afGetJissekiDataSubQuery("A_日別売上支払明細F", "A", vKigyoCd)
		xTempTable2 = afGetJissekiDataSubQuery("A_日別売上支払明細F2","A2",vKigyoCd)
		xDateColumn = "A." & vDateColumn

	End Select

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "		*"
	xSql = xSql & " FROM"
	xSql = xSql & "		("
	xSql = xSql & "		SELECT"
	xSql = xSql & "			WK_POS集計.企業CD"
	xSql = xSql & "			,WK_POS集計.店舗CD"
	xSql = xSql & "			,SUM(WK_POS集計.回数) - SUM(WK_Credit集計.件数) 差分回数"
	xSql = xSql & "			,SUM(WK_POS集計.金額) - SUM(WK_Credit集計.金額) 差分金額"
	xSql = xSql & "		FROM"
	xSql = xSql & "			("
	'--- ①POS(売上支払内訳明細:ｸﾚｼﾞｯﾄ)の集計ﾃﾞｰﾀ取得
	xSql = xSql & "			SELECT"
	xSql = xSql & "				KAI.企業CD"
	xSql = xSql & "				,KAI.店舗CD"
	xSql = xSql & "				,ISNULL(SUM(KAI.計回数),0) 回数"
	xSql = xSql & "				,ISNULL(SUM(KIN.計金額),0) 金額"
	xSql = xSql & " 		FROM"
	xSql = xSql & "				("
	xSql = xSql & " 		        SELECT"
	xSql = xSql & " 		            ROW_NUMBER() OVER( "
	xSql = xSql & " 		                PARTITION BY"
	xSql = xSql & " 		                    KA.企業CD"
	xSql = xSql & " 		                    , KA.店舗CD"
	xSql = xSql & " 		                    , KA." & vDateColumn
	xSql = xSql & " 		                ORDER BY"
	xSql = xSql & " 		                    KA.企業CD"
	xSql = xSql & " 		            ) - 1 AS '区分CD'"
	xSql = xSql & " 		            , KA.企業CD"
	xSql = xSql & " 		            , KA.店舗CD"
	xSql = xSql & " 		            , KA." & vDateColumn
	xSql = xSql & " 		            , KA.計回数 "
	xSql = xSql & " 		        FROM"
	xSql = xSql & " 		            ( "
	xSql = xSql & " 		                SELECT"
	xSql = xSql & " 		                    A.企業CD"
	xSql = xSql & " 		                    , A.店舗CD"
	xSql = xSql & " 		                    , A." & vDateColumn
	xSql = xSql & " 		                    , A.計0回数"
	xSql = xSql & " 		                    , A.計1回数"
	xSql = xSql & " 		                    , A.計2回数"
	xSql = xSql & " 		                    , A.計3回数"
	xSql = xSql & " 		                    , A.計4回数"
	xSql = xSql & " 		                    , A.計5回数"
	xSql = xSql & " 		                    , A.計6回数"
	xSql = xSql & " 		                    , A.計7回数"
	xSql = xSql & " 		                    , A.計8回数"
	xSql = xSql & " 		                    , A.計9回数"
	xSql = xSql & " 		                    , A.計10回数"
	xSql = xSql & " 		                    , A.計11回数"
	xSql = xSql & " 		                    , A.計12回数"
	xSql = xSql & " 		                    , A.計13回数"
	xSql = xSql & " 		                    , A.計14回数"
	xSql = xSql & " 		                    , A.計15回数"
	xSql = xSql & " 		                    , A.計16回数"
	xSql = xSql & " 		                    , A.計17回数"
	xSql = xSql & " 		                    , A.計18回数"
	xSql = xSql & " 		                    , A.計19回数"
	xSql = xSql & " 		                    , A.計20回数"
	xSql = xSql & " 		                    , A.計21回数"
	xSql = xSql & " 		                    , A2.計22回数"
	xSql = xSql & " 		                    , A2.計23回数"
	xSql = xSql & " 		                    , A2.計24回数"
	xSql = xSql & " 		                    , A2.計25回数"
	xSql = xSql & " 		                    , A2.計26回数"
	xSql = xSql & " 		                    , A2.計27回数"
	xSql = xSql & " 		                    , A2.計28回数"
	xSql = xSql & " 		                    , A2.計29回数"
	xSql = xSql & " 		                    , A2.計30回数"
	xSql = xSql & " 		                    , A2.計31回数"
	xSql = xSql & " 		                    , A2.計32回数"
	xSql = xSql & " 		                    , A2.計33回数"
	xSql = xSql & " 		                    , A2.計34回数"
	xSql = xSql & " 		                    , A2.計35回数"
	xSql = xSql & " 		                    , A2.計36回数"
	xSql = xSql & " 		                    , A2.計37回数"
	xSql = xSql & " 		                    , A2.計38回数"
	xSql = xSql & " 		                    , A2.計39回数"
	xSql = xSql & " 		                    , A2.計40回数"
	xSql = xSql & " 		                    , A2.計41回数"
	xSql = xSql & " 		                    , A2.計42回数"
	xSql = xSql & " 		                    , A2.計43回数"
	xSql = xSql & " 		                    , A2.計44回数"
	xSql = xSql & " 		                    , A2.計45回数"
	xSql = xSql & " 		                    , A2.計46回数"
	xSql = xSql & " 		                    , A2.計47回数"
	xSql = xSql & " 		                    , A2.計48回数"
	xSql = xSql & " 		                    , A2.計49回数"
	xSql = xSql & " 		                    , A2.計50回数"
	xSql = xSql & " 		                    , A2.計51回数"
	xSql = xSql & " 		                    , A2.計52回数"
	xSql = xSql & " 		                    , A2.計53回数"
	xSql = xSql & " 		                    , A2.計54回数"
	xSql = xSql & " 		                    , A2.計55回数"
	xSql = xSql & " 		                    , A2.計56回数"
	xSql = xSql & " 		                    , A2.計57回数"
	xSql = xSql & " 		                    , A2.計58回数"
	xSql = xSql & " 		                    , A2.計59回数"
	xSql = xSql & " 		                    , A2.計60回数"
	xSql = xSql & " 		                    , A2.計61回数"
	xSql = xSql & " 		                    , A2.計62回数"
	xSql = xSql & " 		                    , A2.計63回数"
	xSql = xSql & " 		                    , A2.計64回数"
	xSql = xSql & " 		                    , A2.計65回数"
	xSql = xSql & " 		                    , A2.計66回数"
	xSql = xSql & " 		                    , A2.計67回数"
	xSql = xSql & " 		                    , A2.計68回数"
	xSql = xSql & " 		                    , A2.計69回数"
	xSql = xSql & " 		                    , A2.計70回数"
	xSql = xSql & " 		                    , A2.計71回数"
	xSql = xSql & " 		                    , A2.計72回数"
	xSql = xSql & " 		                    , A2.計73回数"
	xSql = xSql & " 		                    , A2.計74回数"
	xSql = xSql & " 		                    , A2.計75回数"
	xSql = xSql & " 		                    , A2.計76回数"
	xSql = xSql & " 		                    , A2.計77回数"
	xSql = xSql & " 		                    , A2.計78回数"
	xSql = xSql & " 		                    , A2.計79回数"
	xSql = xSql & " 		                    , A2.計80回数"
	xSql = xSql & " 		                    , A2.計81回数"
	xSql = xSql & " 		                    , A2.計82回数"
	xSql = xSql & " 		                    , A2.計83回数"
	xSql = xSql & " 		                    , A2.計84回数"
	xSql = xSql & " 		                    , A2.計85回数"
	xSql = xSql & " 		                    , A2.計86回数"
	xSql = xSql & " 		                    , A2.計87回数"
	xSql = xSql & " 		                    , A2.計88回数"
	xSql = xSql & " 		                    , A2.計89回数"
	xSql = xSql & " 		                    , A2.計90回数"
	xSql = xSql & " 		                    , A2.計91回数"
	xSql = xSql & " 		                    , A2.計92回数"
	xSql = xSql & " 		                    , A2.計93回数"
	xSql = xSql & " 		                    , A2.計94回数"
	xSql = xSql & " 		                    , A2.計95回数"
	xSql = xSql & " 		                    , A2.計96回数"
	xSql = xSql & " 		                    , A2.計97回数"
	xSql = xSql & " 		                    , A2.計98回数"
	xSql = xSql & " 		                    , A2.計99回数"
	xSql = xSql & " 		                FROM"
	xSql = xSql & " 		                    " & xTempTable
	xSql = xSql & " 		                    LEFT JOIN "
	xSql = xSql & " 		                    " & xTempTable2
	xSql = xSql & " 		                        ON A.企業CD = A2.企業CD "
	xSql = xSql & " 		                        AND A.店舗CD = A2.店舗CD "
	xSql = xSql & " 		                        AND A." & vDateColumn & " = A2." & vDateColumn
	xSql = xSql & " 		                WHERE"
    xSql = xSql & "	        					A.企業CD = " & vKigyoCd
    xSql = xSql & "	        				AND A.店舗CD IN ( " & vTenpoCd & ")"
	xSql = xSql & "							AND " & xDateColumn & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
	xSql = xSql & " 		            ) P UNPIVOT( "
	xSql = xSql & " 		                計回数 FOR COLNAME IN ( "
	xSql = xSql & " 		                      計0回数"
	xSql = xSql & " 		                    , 計1回数"
	xSql = xSql & " 		                    , 計2回数"
	xSql = xSql & " 		                    , 計3回数"
	xSql = xSql & " 		                    , 計4回数"
	xSql = xSql & " 		                    , 計5回数"
	xSql = xSql & " 		                    , 計6回数"
	xSql = xSql & " 		                    , 計7回数"
	xSql = xSql & " 		                    , 計8回数"
	xSql = xSql & " 		                    , 計9回数"
	xSql = xSql & " 		                    , 計10回数"
	xSql = xSql & " 		                    , 計11回数"
	xSql = xSql & " 		                    , 計12回数"
	xSql = xSql & " 		                    , 計13回数"
	xSql = xSql & " 		                    , 計14回数"
	xSql = xSql & " 		                    , 計15回数"
	xSql = xSql & " 		                    , 計16回数"
	xSql = xSql & " 		                    , 計17回数"
	xSql = xSql & " 		                    , 計18回数"
	xSql = xSql & " 		                    , 計19回数"
	xSql = xSql & " 		                    , 計20回数"
	xSql = xSql & " 		                    , 計21回数"
	xSql = xSql & " 		                    , 計22回数"
	xSql = xSql & " 		                    , 計23回数"
	xSql = xSql & " 		                    , 計24回数"
	xSql = xSql & " 		                    , 計25回数"
	xSql = xSql & " 		                    , 計26回数"
	xSql = xSql & " 		                    , 計27回数"
	xSql = xSql & " 		                    , 計28回数"
	xSql = xSql & " 		                    , 計29回数"
	xSql = xSql & " 		                    , 計30回数"
	xSql = xSql & " 		                    , 計31回数"
	xSql = xSql & " 		                    , 計32回数"
	xSql = xSql & " 		                    , 計33回数"
	xSql = xSql & " 		                    , 計34回数"
	xSql = xSql & " 		                    , 計35回数"
	xSql = xSql & " 		                    , 計36回数"
	xSql = xSql & " 		                    , 計37回数"
	xSql = xSql & " 		                    , 計38回数"
	xSql = xSql & " 		                    , 計39回数"
	xSql = xSql & " 		                    , 計40回数"
	xSql = xSql & " 		                    , 計41回数"
	xSql = xSql & " 		                    , 計42回数"
	xSql = xSql & " 		                    , 計43回数"
	xSql = xSql & " 		                    , 計44回数"
	xSql = xSql & " 		                    , 計45回数"
	xSql = xSql & " 		                    , 計46回数"
	xSql = xSql & " 		                    , 計47回数"
	xSql = xSql & " 		                    , 計48回数"
	xSql = xSql & " 		                    , 計49回数"
	xSql = xSql & " 		                    , 計50回数"
	xSql = xSql & " 		                    , 計51回数"
	xSql = xSql & " 		                    , 計52回数"
	xSql = xSql & " 		                    , 計53回数"
	xSql = xSql & " 		                    , 計54回数"
	xSql = xSql & " 		                    , 計55回数"
	xSql = xSql & " 		                    , 計56回数"
	xSql = xSql & " 		                    , 計57回数"
	xSql = xSql & " 		                    , 計58回数"
	xSql = xSql & " 		                    , 計59回数"
	xSql = xSql & " 		                    , 計60回数"
	xSql = xSql & " 		                    , 計61回数"
	xSql = xSql & " 		                    , 計62回数"
	xSql = xSql & " 		                    , 計63回数"
	xSql = xSql & " 		                    , 計64回数"
	xSql = xSql & " 		                    , 計65回数"
	xSql = xSql & " 		                    , 計66回数"
	xSql = xSql & " 		                    , 計67回数"
	xSql = xSql & " 		                    , 計68回数"
	xSql = xSql & " 		                    , 計69回数"
	xSql = xSql & " 		                    , 計70回数"
	xSql = xSql & " 		                    , 計71回数"
	xSql = xSql & " 		                    , 計72回数"
	xSql = xSql & " 		                    , 計73回数"
	xSql = xSql & " 		                    , 計74回数"
	xSql = xSql & " 		                    , 計75回数"
	xSql = xSql & " 		                    , 計76回数"
	xSql = xSql & " 		                    , 計77回数"
	xSql = xSql & " 		                    , 計78回数"
	xSql = xSql & " 		                    , 計79回数"
	xSql = xSql & " 		                    , 計80回数"
	xSql = xSql & " 		                    , 計81回数"
	xSql = xSql & " 		                    , 計82回数"
	xSql = xSql & " 		                    , 計83回数"
	xSql = xSql & " 		                    , 計84回数"
	xSql = xSql & " 		                    , 計85回数"
	xSql = xSql & " 		                    , 計86回数"
	xSql = xSql & " 		                    , 計87回数"
	xSql = xSql & " 		                    , 計88回数"
	xSql = xSql & " 		                    , 計89回数"
	xSql = xSql & " 		                    , 計90回数"
	xSql = xSql & " 		                    , 計91回数"
	xSql = xSql & " 		                    , 計92回数"
	xSql = xSql & " 		                    , 計93回数"
	xSql = xSql & " 		                    , 計94回数"
	xSql = xSql & " 		                    , 計95回数"
	xSql = xSql & " 		                    , 計96回数"
	xSql = xSql & " 		                    , 計97回数"
	xSql = xSql & " 		                    , 計98回数"
	xSql = xSql & " 		                    , 計99回数"
	xSql = xSql & " 		                )"
	xSql = xSql & " 		            ) AS KA"
	xSql = xSql & " 		    ) KAI "
	xSql = xSql & " 		    INNER JOIN ( "
	xSql = xSql & " 		        SELECT"
	xSql = xSql & " 		            ROW_NUMBER() OVER( "
	xSql = xSql & " 		                PARTITION BY"
	xSql = xSql & " 		                    KI.企業CD"
	xSql = xSql & " 		                    , KI.店舗CD"
	xSql = xSql & " 		                    , KI." & vDateColumn
	xSql = xSql & " 		                ORDER BY"
	xSql = xSql & " 		                    KI.企業CD"
	xSql = xSql & " 		            ) - 1 AS '区分CD'"
	xSql = xSql & " 		            , KI.企業CD"
	xSql = xSql & " 		            , KI.店舗CD"
	xSql = xSql & " 		            , KI." & vDateColumn
	xSql = xSql & " 		            , KI.計金額 "
	xSql = xSql & " 		        FROM"
	xSql = xSql & " 		            ( "
	xSql = xSql & " 		                SELECT"
	xSql = xSql & " 		                    A.企業CD"
	xSql = xSql & " 		                    , A.店舗CD"
	xSql = xSql & " 		                    , A." & vDateColumn
	xSql = xSql & " 		                    , A.計0金額"
	xSql = xSql & " 		                    , A.計1金額"
	xSql = xSql & " 		                    , A.計2金額"
	xSql = xSql & " 		                    , A.計3金額"
	xSql = xSql & " 		                    , A.計4金額"
	xSql = xSql & " 		                    , A.計5金額"
	xSql = xSql & " 		                    , A.計6金額"
	xSql = xSql & " 		                    , A.計7金額"
	xSql = xSql & " 		                    , A.計8金額"
	xSql = xSql & " 		                    , A.計9金額"
	xSql = xSql & " 		                    , A.計10金額"
	xSql = xSql & " 		                    , A.計11金額"
	xSql = xSql & " 		                    , A.計12金額"
	xSql = xSql & " 		                    , A.計13金額"
	xSql = xSql & " 		                    , A.計14金額"
	xSql = xSql & " 		                    , A.計15金額"
	xSql = xSql & " 		                    , A.計16金額"
	xSql = xSql & " 		                    , A.計17金額"
	xSql = xSql & " 		                    , A.計18金額"
	xSql = xSql & " 		                    , A.計19金額"
	xSql = xSql & " 		                    , A.計20金額"
	xSql = xSql & " 		                    , A.計21金額"
	xSql = xSql & " 		                    , A2.計22金額"
	xSql = xSql & " 		                    , A2.計23金額"
	xSql = xSql & " 		                    , A2.計24金額"
	xSql = xSql & " 		                    , A2.計25金額"
	xSql = xSql & " 		                    , A2.計26金額"
	xSql = xSql & " 		                    , A2.計27金額"
	xSql = xSql & " 		                    , A2.計28金額"
	xSql = xSql & " 		                    , A2.計29金額"
	xSql = xSql & " 		                    , A2.計30金額"
	xSql = xSql & " 		                    , A2.計31金額"
	xSql = xSql & " 		                    , A2.計32金額"
	xSql = xSql & " 		                    , A2.計33金額"
	xSql = xSql & " 		                    , A2.計34金額"
	xSql = xSql & " 		                    , A2.計35金額"
	xSql = xSql & " 		                    , A2.計36金額"
	xSql = xSql & " 		                    , A2.計37金額"
	xSql = xSql & " 		                    , A2.計38金額"
	xSql = xSql & " 		                    , A2.計39金額"
	xSql = xSql & " 		                    , A2.計40金額"
	xSql = xSql & " 		                    , A2.計41金額"
	xSql = xSql & " 		                    , A2.計42金額"
	xSql = xSql & " 		                    , A2.計43金額"
	xSql = xSql & " 		                    , A2.計44金額"
	xSql = xSql & " 		                    , A2.計45金額"
	xSql = xSql & " 		                    , A2.計46金額"
	xSql = xSql & " 		                    , A2.計47金額"
	xSql = xSql & " 		                    , A2.計48金額"
	xSql = xSql & " 		                    , A2.計49金額"
	xSql = xSql & " 		                    , A2.計50金額"
	xSql = xSql & " 		                    , A2.計51金額"
	xSql = xSql & " 		                    , A2.計52金額"
	xSql = xSql & " 		                    , A2.計53金額"
	xSql = xSql & " 		                    , A2.計54金額"
	xSql = xSql & " 		                    , A2.計55金額"
	xSql = xSql & " 		                    , A2.計56金額"
	xSql = xSql & " 		                    , A2.計57金額"
	xSql = xSql & " 		                    , A2.計58金額"
	xSql = xSql & " 		                    , A2.計59金額"
	xSql = xSql & " 		                    , A2.計60金額"
	xSql = xSql & " 		                    , A2.計61金額"
	xSql = xSql & " 		                    , A2.計62金額"
	xSql = xSql & " 		                    , A2.計63金額"
	xSql = xSql & " 		                    , A2.計64金額"
	xSql = xSql & " 		                    , A2.計65金額"
	xSql = xSql & " 		                    , A2.計66金額"
	xSql = xSql & " 		                    , A2.計67金額"
	xSql = xSql & " 		                    , A2.計68金額"
	xSql = xSql & " 		                    , A2.計69金額"
	xSql = xSql & " 		                    , A2.計70金額"
	xSql = xSql & " 		                    , A2.計71金額"
	xSql = xSql & " 		                    , A2.計72金額"
	xSql = xSql & " 		                    , A2.計73金額"
	xSql = xSql & " 		                    , A2.計74金額"
	xSql = xSql & " 		                    , A2.計75金額"
	xSql = xSql & " 		                    , A2.計76金額"
	xSql = xSql & " 		                    , A2.計77金額"
	xSql = xSql & " 		                    , A2.計78金額"
	xSql = xSql & " 		                    , A2.計79金額"
	xSql = xSql & " 		                    , A2.計80金額"
	xSql = xSql & " 		                    , A2.計81金額"
	xSql = xSql & " 		                    , A2.計82金額"
	xSql = xSql & " 		                    , A2.計83金額"
	xSql = xSql & " 		                    , A2.計84金額"
	xSql = xSql & " 		                    , A2.計85金額"
	xSql = xSql & " 		                    , A2.計86金額"
	xSql = xSql & " 		                    , A2.計87金額"
	xSql = xSql & " 		                    , A2.計88金額"
	xSql = xSql & " 		                    , A2.計89金額"
	xSql = xSql & " 		                    , A2.計90金額"
	xSql = xSql & " 		                    , A2.計91金額"
	xSql = xSql & " 		                    , A2.計92金額"
	xSql = xSql & " 		                    , A2.計93金額"
	xSql = xSql & " 		                    , A2.計94金額"
	xSql = xSql & " 		                    , A2.計95金額"
	xSql = xSql & " 		                    , A2.計96金額"
	xSql = xSql & " 		                    , A2.計97金額"
	xSql = xSql & " 		                    , A2.計98金額"
	xSql = xSql & " 		                    , A2.計99金額"
	xSql = xSql & " 		                FROM"
	xSql = xSql & " 		                    " & xTempTable
	xSql = xSql & " 		                    LEFT JOIN "
	xSql = xSql & " 		                    " & xTempTable2
	xSql = xSql & " 		                        ON A.企業CD = A2.企業CD "
	xSql = xSql & " 		                        AND A.店舗CD = A2.店舗CD "
	xSql = xSql & " 		                        AND A." & vDateColumn & " = A2." & vDateColumn
	xSql = xSql & " 		                WHERE"
    xSql = xSql & "	        					A.企業CD = " & vKigyoCd
    xSql = xSql & "	        				AND A.店舗CD IN ( " & vTenpoCd & ")"
	xSql = xSql & "							AND " & xDateColumn & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
	xSql = xSql & " 		            ) P UNPIVOT( "
	xSql = xSql & " 		                計金額 FOR COLNAME IN ( "
	xSql = xSql & " 		                      計0金額"
	xSql = xSql & " 		                    , 計1金額"
	xSql = xSql & " 		                    , 計2金額"
	xSql = xSql & " 		                    , 計3金額"
	xSql = xSql & " 		                    , 計4金額"
	xSql = xSql & " 		                    , 計5金額"
	xSql = xSql & " 		                    , 計6金額"
	xSql = xSql & " 		                    , 計7金額"
	xSql = xSql & " 		                    , 計8金額"
	xSql = xSql & " 		                    , 計9金額"
	xSql = xSql & " 		                    , 計10金額"
	xSql = xSql & " 		                    , 計11金額"
	xSql = xSql & " 		                    , 計12金額"
	xSql = xSql & " 		                    , 計13金額"
	xSql = xSql & " 		                    , 計14金額"
	xSql = xSql & " 		                    , 計15金額"
	xSql = xSql & " 		                    , 計16金額"
	xSql = xSql & " 		                    , 計17金額"
	xSql = xSql & " 		                    , 計18金額"
	xSql = xSql & " 		                    , 計19金額"
	xSql = xSql & " 		                    , 計20金額"
	xSql = xSql & " 		                    , 計21金額"
	xSql = xSql & " 		                    , 計22金額"
	xSql = xSql & " 		                    , 計23金額"
	xSql = xSql & " 		                    , 計24金額"
	xSql = xSql & " 		                    , 計25金額"
	xSql = xSql & " 		                    , 計26金額"
	xSql = xSql & " 		                    , 計27金額"
	xSql = xSql & " 		                    , 計28金額"
	xSql = xSql & " 		                    , 計29金額"
	xSql = xSql & " 		                    , 計30金額"
	xSql = xSql & " 		                    , 計31金額"
	xSql = xSql & " 		                    , 計32金額"
	xSql = xSql & " 		                    , 計33金額"
	xSql = xSql & " 		                    , 計34金額"
	xSql = xSql & " 		                    , 計35金額"
	xSql = xSql & " 		                    , 計36金額"
	xSql = xSql & " 		                    , 計37金額"
	xSql = xSql & " 		                    , 計38金額"
	xSql = xSql & " 		                    , 計39金額"
	xSql = xSql & " 		                    , 計40金額"
	xSql = xSql & " 		                    , 計41金額"
	xSql = xSql & " 		                    , 計42金額"
	xSql = xSql & " 		                    , 計43金額"
	xSql = xSql & " 		                    , 計44金額"
	xSql = xSql & " 		                    , 計45金額"
	xSql = xSql & " 		                    , 計46金額"
	xSql = xSql & " 		                    , 計47金額"
	xSql = xSql & " 		                    , 計48金額"
	xSql = xSql & " 		                    , 計49金額"
	xSql = xSql & " 		                    , 計50金額"
	xSql = xSql & " 		                    , 計51金額"
	xSql = xSql & " 		                    , 計52金額"
	xSql = xSql & " 		                    , 計53金額"
	xSql = xSql & " 		                    , 計54金額"
	xSql = xSql & " 		                    , 計55金額"
	xSql = xSql & " 		                    , 計56金額"
	xSql = xSql & " 		                    , 計57金額"
	xSql = xSql & " 		                    , 計58金額"
	xSql = xSql & " 		                    , 計59金額"
	xSql = xSql & " 		                    , 計60金額"
	xSql = xSql & " 		                    , 計61金額"
	xSql = xSql & " 		                    , 計62金額"
	xSql = xSql & " 		                    , 計63金額"
	xSql = xSql & " 		                    , 計64金額"
	xSql = xSql & " 		                    , 計65金額"
	xSql = xSql & " 		                    , 計66金額"
	xSql = xSql & " 		                    , 計67金額"
	xSql = xSql & " 		                    , 計68金額"
	xSql = xSql & " 		                    , 計69金額"
	xSql = xSql & " 		                    , 計70金額"
	xSql = xSql & " 		                    , 計71金額"
	xSql = xSql & " 		                    , 計72金額"
	xSql = xSql & " 		                    , 計73金額"
	xSql = xSql & " 		                    , 計74金額"
	xSql = xSql & " 		                    , 計75金額"
	xSql = xSql & " 		                    , 計76金額"
	xSql = xSql & " 		                    , 計77金額"
	xSql = xSql & " 		                    , 計78金額"
	xSql = xSql & " 		                    , 計79金額"
	xSql = xSql & " 		                    , 計80金額"
	xSql = xSql & " 		                    , 計81金額"
	xSql = xSql & " 		                    , 計82金額"
	xSql = xSql & " 		                    , 計83金額"
	xSql = xSql & " 		                    , 計84金額"
	xSql = xSql & " 		                    , 計85金額"
	xSql = xSql & " 		                    , 計86金額"
	xSql = xSql & " 		                    , 計87金額"
	xSql = xSql & " 		                    , 計88金額"
	xSql = xSql & " 		                    , 計89金額"
	xSql = xSql & " 		                    , 計90金額"
	xSql = xSql & " 		                    , 計91金額"
	xSql = xSql & " 		                    , 計92金額"
	xSql = xSql & " 		                    , 計93金額"
	xSql = xSql & " 		                    , 計94金額"
	xSql = xSql & " 		                    , 計95金額"
	xSql = xSql & " 		                    , 計96金額"
	xSql = xSql & " 		                    , 計97金額"
	xSql = xSql & " 		                    , 計98金額"
	xSql = xSql & " 		                    , 計99金額"
	xSql = xSql & " 		                )"
	xSql = xSql & " 		            ) AS KI"
	xSql = xSql & " 		    ) KIN "
	xSql = xSql & " 		        ON KAI.区分CD = KIN.区分CD "
	xSql = xSql & " 		        AND KAI.企業CD = KIN.企業CD "
	xSql = xSql & " 		        AND KAI.店舗CD = KIN.店舗CD "
	xSql = xSql & " 		        AND KAI." & vDateColumn & " = KIN." & vDateColumn
	xSql = xSql & " 		    LEFT JOIN ( "
	xSql = xSql & " 		        SELECT"
	xSql = xSql & " 		            M.企業CD"
	xSql = xSql & " 		            , M.店舗CD"
	xSql = xSql & " 		            , M.売上区分CD"
	xSql = xSql & " 		            , M.売上区分"
	xSql = xSql & " 		            , M.支払項目名 "
	xSql = xSql & " 		        FROM"
	xSql = xSql & " 		            M_売上区分 M "
	xSql = xSql & " 		        UNION "
	xSql = xSql & " 		        SELECT"
	xSql = xSql & " 		            M.企業CD"
	xSql = xSql & " 		            , M.店舗CD"
	xSql = xSql & " 		            , M.売上区分CD"
	xSql = xSql & " 		            , M.売上区分"
	xSql = xSql & " 		            , M.支払項目名 "
	xSql = xSql & " 		        FROM"
	xSql = xSql & " 		            M_売上区分2 M"
	xSql = xSql & " 		    ) M "
	xSql = xSql & " 		        ON KAI.企業CD = M.企業CD "
	xSql = xSql & " 		        AND KAI.店舗CD = M.店舗CD "
	xSql = xSql & " 		        AND KAI.区分CD = M.売上区分CD "
	xSql = xSql & " 		    LEFT JOIN ( "
	xSql = xSql & " 		        SELECT"
	xSql = xSql & " 		            M.企業CD"
	xSql = xSql & " 		            , M.店舗CD"
	xSql = xSql & " 		            , M.売上区分CD"
	xSql = xSql & " 		            , M.売上区分"
	xSql = xSql & " 		            , M.支払項目名 "
	xSql = xSql & " 		        FROM"
	xSql = xSql & " 		            M_売上区分 M "
	xSql = xSql & " 		        WHERE"
	xSql = xSql & " 		            M.店舗CD = 0 "
	xSql = xSql & " 		        UNION "
	xSql = xSql & " 		        SELECT"
	xSql = xSql & " 		            M.企業CD"
	xSql = xSql & " 		            , M.店舗CD"
	xSql = xSql & " 		            , M.売上区分CD"
	xSql = xSql & " 		            , M.売上区分"
	xSql = xSql & " 		            , M.支払項目名 "
	xSql = xSql & " 		        FROM"
	xSql = xSql & " 		            M_売上区分2 M "
	xSql = xSql & " 		        WHERE"
	xSql = xSql & " 		            M.店舗CD = 0"
	xSql = xSql & " 		    ) M0 "
	xSql = xSql & " 		        ON KAI.企業CD = M0.企業CD "
	xSql = xSql & " 		        AND KAI.区分CD = M0.売上区分CD "
	xSql = xSql & " 		        AND NOT EXISTS( "
	xSql = xSql & " 		            SELECT"
	xSql = xSql & " 		                M.企業CD"
	xSql = xSql & " 		                , M.店舗CD"
	xSql = xSql & " 		                , M.売上区分CD"
	xSql = xSql & " 		                , M.売上区分"
	xSql = xSql & " 		                , M.支払項目名 "
	xSql = xSql & " 		            FROM"
	xSql = xSql & " 		                M_売上区分 M "
	xSql = xSql & " 		            WHERE"
	xSql = xSql & " 		                M.企業CD = KAI.企業CD "
	xSql = xSql & " 		                AND M.店舗CD = KAI.店舗CD "
	xSql = xSql & " 		            UNION "
	xSql = xSql & " 		            SELECT"
	xSql = xSql & " 		                M.企業CD"
	xSql = xSql & " 		                , M.店舗CD"
	xSql = xSql & " 		                , M.売上区分CD"
	xSql = xSql & " 		                , M.売上区分"
	xSql = xSql & " 		                , M.支払項目名 "
	xSql = xSql & " 		            FROM"
	xSql = xSql & " 		                M_売上区分2 M "
	xSql = xSql & " 		            WHERE"
	xSql = xSql & " 		                M.企業CD = KAI.企業CD "
	xSql = xSql & " 		                AND M.店舗CD = KAI.店舗CD"
	xSql = xSql & " 		        ) "
	xSql = xSql & "			WHERE"
	xSql = xSql & "				ISNULL(M.売上区分, M0.売上区分) = 1"
	xSql = xSql & "			GROUP BY"
	xSql = xSql & "				KAI.企業CD"
	xSql = xSql & "				,KAI.店舗CD"
	xSql = xSql & "			) WK_POS集計"
	'--- ②ｸﾚｼﾞｯﾄ売上Fの集計ﾃﾞｰﾀ取得
	xSql = xSql & "			LEFT JOIN" 
	xSql = xSql & "			("
	xSql = xSql & "				SELECT"
	xSql = xSql & "					A3.企業CD"
	xSql = xSql & "					,A3.店舗CD"
	xSql = xSql & "					,SUM(ISNULL(件数,0) - ISNULL(ｷｬﾝｾﾙ件数,0)) AS 件数"
	xSql = xSql & "					,SUM(ISNULL(金額,0) - ISNULL(ｷｬﾝｾﾙ金額,0)) AS 金額"
	xSql = xSql & "				FROM"
			
	xSql = xSql & vCreditDataSql
			
	xSql = xSql & "				GROUP BY"
	xSql = xSql & "					A3.企業CD"
	xSql = xSql & "					,A3.店舗CD"
	xSql = xSql & "			) WK_Credit集計"
	xSql = xSql & "			ON WK_POS集計.企業CD = WK_Credit集計.企業CD "
	xSql = xSql & "			AND WK_POS集計.店舗CD = WK_Credit集計.店舗CD "
	'--- GROUP BY
	xSql = xSql & "		GROUP BY"
	xSql = xSql & "			WK_POS集計.企業CD"
	xSql = xSql & "			,WK_POS集計.店舗CD"
	xSql = xSql & "		) WK_差分"
	'--- WHERE
	xSql = xSql & " WHERE "
	xSql = xSql & "			0 <> WK_差分.差分回数"
	xSql = xSql & "		OR  0 <> WK_差分.差分金額"

			
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, rSubtractDataCnt, rSubtractData, "afCompareData(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
	'--- SQL_DATA_NONE, SQL_DATA_DEL
		rCompareFlg = 0
		rCompareFlg = 1
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
	    Exit Function
    End Select
	
	'正常終了
	afCompareData = True
	
End Function
%>

<%
Function afMakeCreditData(vDateColumn, vCreditDataSql, ByRef rCreditCnt, ByRef rCredit())
'************************************************************************
'*  関数名　　: afMakeCreditData() 
'*  機能概要　: ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀ取得
'*  引数　　　: vDateColumn		：取得条件項目名（売上日・売上年月）
'*		　　　: vCreditDataSql	：ｸﾚｼﾞｯﾄ売上取得SQL
'*		　　　: rCreditCnt		：ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀ件数格納用
'*		　　　: rCredit			：ｸﾚｼﾞｯﾄ売上ﾃﾞｰﾀ格納用
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.1.31 新規作成 by 高木
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
Dim xSql
	
	afMakeCreditData = False

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "		*"
	xSql = xSql & " FROM"
	xSql = xSql & "		("
	xSql = xSql & "			SELECT"
	xSql = xSql & "				WK_ｸﾚｼﾞｯﾄF.企業CD"
	xSql = xSql & "				,WK_ｸﾚｼﾞｯﾄF.店舗CD"
	xSql = xSql & "				,WK_ｸﾚｼﾞｯﾄF.ｸﾚｼﾞｯﾄ会社CD"
	xSql = xSql & "				,ISNULL(WK_ｸﾚｼﾞｯﾄF.ｸﾚｼﾞｯﾄ会社名称,'その他クレジット') 名称"
	xSql = xSql & "				,SUM(WK_ｸﾚｼﾞｯﾄF.件数) 件数"
	xSql = xSql & "				,SUM(WK_ｸﾚｼﾞｯﾄF.金額) 金額"
	xSql = xSql & "			FROM"
	xSql = xSql & "				( "
	xSql = xSql & "					SELECT"
	xSql = xSql & "						A3.企業CD"
	xSql = xSql & "						,A3.店舗CD"
	xSql = xSql & "						,A3." & vDateColumn
	xSql = xSql & "						,A3.ｸﾚｼﾞｯﾄ会社CD"
	xSql = xSql & "						,A3.ｸﾚｼﾞｯﾄ会社名称"
	xSql = xSql & "						,ISNULL(A3.件数,0) - ISNULL(A3.ｷｬﾝｾﾙ件数,0) AS 件数"
	xSql = xSql & "						,ISNULL(A3.金額,0) - ISNULL(A3.ｷｬﾝｾﾙ金額,0) AS 金額"
	xSql = xSql & "					FROM"
			
	xSql = xSql & vCreditDataSql
			
	xSql = xSql & "				) WK_ｸﾚｼﾞｯﾄF"
	'--- GROUP BY
	xSql = xSql & "			GROUP BY"
	xSql = xSql & "				WK_ｸﾚｼﾞｯﾄF.企業CD"
	xSql = xSql & "				,WK_ｸﾚｼﾞｯﾄF.店舗CD"
	xSql = xSql & "				,WK_ｸﾚｼﾞｯﾄF.ｸﾚｼﾞｯﾄ会社CD"
	xSql = xSql & "				,WK_ｸﾚｼﾞｯﾄF.ｸﾚｼﾞｯﾄ会社名称"
	xSql = xSql & "		) WK_CREDIT_TABLE"
	'--- WHERE
	xSql = xSql & " WHERE "
	xSql = xSql & "			0 < WK_CREDIT_TABLE.件数"
	xSql = xSql & "		OR	0 < WK_CREDIT_TABLE.金額"

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, rCreditCnt, rCredit, "afMakeCreditData(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
	'--- SQL_SUCCESS
    Case SQL_DATA_NONE, SQL_DATA_DEL
	'--- SQL_DATA_NONE, SQL_DATA_DEL
    Case Else
        'SQL_NG
	    Exit Function
    End Select

	'正常終了
	afMakeCreditData = True
	
End Function
%>

<%
Function afUpdWK4(pNow, pKigyoCd)
'************************************************************************
'*  関数名　　: function afUpdWK4() 
'*  版数　　　: 001
'*  機能概要　: 総合計ページ用チケット/クレジット情報更新
'*  引数　　　: pNow:作成日時 pKigyoCd:対象企業CD
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xintLoopCnt
	Dim xblnDataNoneFlg
	Dim apWkTbl()
	Dim apWkCnt
    Dim xResultCode
    Dim xResultCnt

	afUpdWK4 = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , Min(企業CD) As 企業CD"
	xSql = xSql & "     , Min(ﾁｹｯﾄCD) As ﾁｹｯﾄCD"
	xSql = xSql & "     , ﾁｹｯﾄ名称"
	xSql = xSql & "     , Sum(回数) As 回数"
	xSql = xSql & "     , Sum(金額) As 金額"
	xSql = xSql & "     , 売上区分"
	xSql = xSql & "  FROM ("
	For xIdx = 1 To 5
		If xIdx > 1 Then
			xSql = xSql & " UNION "
		End If
		xSql = xSql & "SELECT SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , ﾁｹｯﾄCD" & xIdx & " As ﾁｹｯﾄCD "
		xSql = xSql & "     , ﾁｹｯﾄ名称" & xIdx & " As ﾁｹｯﾄ名称"
		xSql = xSql & "     , 売上区分" & xIdx & " As 売上区分 "
		xSql = xSql & "     , Sum(件数" & xIdx & ") As 回数"
		xSql = xSql & "     , Sum(金額" & xIdx & ") As 金額 "
		xSql = xSql & "  FROM SVA_売上日報_ﾁｹｯﾄ"
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "   AND 作成日時  = '" & pNow & "'"
		If CLng(pKigyoCd) <> 99999999 Then
			xSql = xSql & "   AND 企業CD = " & pKigyoCd
		End If
		xSql = xSql & "   AND (売上区分" & xIdx & " = 1 Or 売上区分" & xIdx & " = 2) "
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , ﾁｹｯﾄCD" & xIdx
		xSql = xSql & "     , ﾁｹｯﾄ名称" & xIdx
		xSql = xSql & "     , 売上区分" & xIdx
	Next
	xSql = xSql & "       ) As TBL_ﾁｹｯﾄ中間 "
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       TBL_ﾁｹｯﾄ中間.SESSIONID"
	xSql = xSql & "     , TBL_ﾁｹｯﾄ中間.作成日時"
	xSql = xSql & "     , TBL_ﾁｹｯﾄ中間.ﾁｹｯﾄ名称"
	xSql = xSql & "     , TBL_ﾁｹｯﾄ中間.売上区分"
	If aglngMeisaiHyouji = 0 Then
		xSql = xSql & " ORDER BY TBL_ﾁｹｯﾄ中間.売上区分 Desc, ﾁｹｯﾄCD "
	Else
		xSql = xSql & " ORDER BY TBL_ﾁｹｯﾄ中間.売上区分, ﾁｹｯﾄCD "
	End If
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, apWkCnt, apWkTbl, "afUpdWK4(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		xblnDataNoneFlg = False
    Case SQL_DATA_NONE
		' 更新対象なし
		xblnDataNoneFlg = True
    Case Else
        'SQL_NG
		Exit Function
    End Select
	
	'ワークへの登録処理実行(5件につき1レコード)、帳票の枠線表示のため最低2レコードは登録
	If Not xblnDataNoneFlg Then
		xintLoopCnt = Fix(UBound(apWkTbl,2) / 5)
		If xintLoopCnt = 0 Then
			xintLoopCnt = 1
		End If
	Else
		xintLoopCnt = 1
	End If
	
	For xIdx = 0 To xintLoopCnt
		xSql = ""
		xSql = xSql & "INSERT INTO SVA_売上日報_ﾁｹｯﾄ ( "
		xSql = xSql & "       SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 連番"
		For xJdx = 1 To 5
			xSql = xSql & "     , ﾁｹｯﾄCD" & xJdx
			xSql = xSql & "     , ﾁｹｯﾄ名称" & xJdx
			xSql = xSql & "     , 件数" & xJdx
			xSql = xSql & "     , 金額" & xJdx
			xSql = xSql & "     , 売上区分" & xJdx
		Next
		xSql = xSql & ") VALUES ("
		xSql = xSql & "       '" & Session.SessionID & "'"
		xSql = xSql & "     , '" & pNow & "'"
		xSql = xSql & "     ,  " & pKigyoCd
		xSql = xSql & "     , 99999"
		xSql = xSql & "     ,  " & (xIdx + 1)
		For xJdx = 1 To 5
			If Not xblnDataNoneFlg Then
				If ((xIdx * 5) + xJdx - 1) <= UBound(apWkTbl,2) Then
					'データが存在する場合
					xSql = xSql & "     ,  " & apWkTbl(3, ((xIdx * 5) + xJdx - 1))
					xSql = xSql & "     , '" & apWkTbl(4, ((xIdx * 5) + xJdx - 1)) & "'"
					xSql = xSql & "     ,  " & apWkTbl(5, ((xIdx * 5) + xJdx - 1))
					xSql = xSql & "     ,  " & apWkTbl(6, ((xIdx * 5) + xJdx - 1))
					xSql = xSql & "     ,  " & apWkTbl(7, ((xIdx * 5) + xJdx - 1))
				Else
					'データが存在しない場合
					xSql = xSql & "     , Null"
					xSql = xSql & "     , Null"
					xSql = xSql & "     , Null"
					xSql = xSql & "     , Null"
					xSql = xSql & "     , Null"
				End If
			Else
				xSql = xSql & "     , Null"
				xSql = xSql & "     , Null"
				xSql = xSql & "     , Null"
				xSql = xSql & "     , Null"
				xSql = xSql & "     , Null"
			End If
		Next
		xSql = xSql & ")"
				
		'SQL実行
        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afUpdWK4(crw.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
			Exit Function
        End Select
				
	Next

	'正常終了
	afUpdWK4 = True
	
End Function
%>
<%
Function afUpdWK5()
'************************************************************************
'*  関数名　　: Function afUpdWK5() 
'*  版数　　　: 001
'*  機能概要　: 帳票出力用項目の更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*            : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx
    Dim xResultCode

	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoNM_R
	Dim xstrItemTenpoNM
	Dim xlngJskTenpoCnt
	Dim xarrJskTenpoTbl()	
	Dim xUriageKin			'表示金額
	Dim xUriageKinR			'表示金額
	
	afUpdWK5 = False
	'売上区分判定
	Select Case Cstr(apintUriage)
		Case "1"
			xUriageKin = "(純売上 + 消費税)"
			xUriageKinR = "(R純売上 + R消費税)"
		Case "2"
			xUriageKin = "純売上"
			xUriageKinR = "R純売上"
		Case "3"
'--- ▼ 値割引税は合計に含まない ---
''			xUriageKin = "(総売上 + 消費税+ 値割引税)"
''			xUriageKinR = "(R総売上 + R消費税+ R値割引税)"
			xUriageKin = "(総売上 + 消費税)"
			xUriageKinR = "(R総売上 + R消費税)"
'--- ▲ ---
		Case else
			xUriageKin = "総売上"
			xUriageKinR = "R総売上"
	End Select

	'----------------------------------------------
	'　残りの項目をUPDATE
	'----------------------------------------------	
	xSql = ""
	xSql = xSql & "UPDATE SVA_売上日報 set "
	xSql = xSql & " 組単価=case when 組数=0 then 0 else round(" & xUriageKin & "/組数,0) end "	
	xSql = xSql & ",客単価=case when 客数=0 then 0 else round(" & xUriageKin & "/客数,0) end "
	xSql = xSql & ",席回転率=case when 席数=0 then 0 else round(客数/席数/有効日数*100,0)/100 end "
	xSql = xSql & ",席単価=case when 席数=0 then 0 else round(" & xUriageKin & "/席数/有効日数,0) end "
	xSql = xSql & ",坪回転率=case when 坪数=0 then 0 else round(客数/坪数/有効日数*100,0)/100 end "
	xSql = xSql & ",坪単価=case when 坪数=0 then 0 else round(" & xUriageKin & "/坪数/有効日数,0) end "
	xSql = xSql & ",人時生産性=case when 実労働時間=0 then 0 else round(" & xUriageKin & "/実労働時間,0) end "
	xSql = xSql & ",人時接客数=case when 実労働時間=0 then 0 else round(客数/実労働時間*1000,0)/1000 end "
	xSql = xSql & ",売上予算比=case when 売上予算=0 then 0 else round(" & xUriageKin & "/売上予算*100*100,0)/100 end "
	xSql = xSql & ",客数予算比=case when 客数予算=0 then 0 else round(客数/客数予算*100*100,0)/100 end "
	xSql = xSql & ",実労働時間 = round(実労働時間*100,0)/100 "
	
	xSql = xSql & ",R総売上 = case when 累計ﾌﾗｸﾞ=0 then null else R総売上 end "
	xSql = xSql & ",R値割引税 = case when 累計ﾌﾗｸﾞ=0 then null else R値割引税 end "
	xSql = xSql & ",R割引件数 = case when 累計ﾌﾗｸﾞ=0 then null else R割引件数 end "
	xSql = xSql & ",R割引金額 = case when 累計ﾌﾗｸﾞ=0 then null else R割引金額 end "
	xSql = xSql & ",R値引件数 = case when 累計ﾌﾗｸﾞ=0 then null else R値引件数 end "
	xSql = xSql & ",R値引金額 = case when 累計ﾌﾗｸﾞ=0 then null else R値引金額 end "
	xSql = xSql & ",R販促券件数 = case when 累計ﾌﾗｸﾞ=0 then null else R販促券件数 end "
	xSql = xSql & ",R販促券金額 = case when 累計ﾌﾗｸﾞ=0 then null else R販促券金額 end "
	xSql = xSql & ",Rｻｰﾋﾞｽ料 = case when 累計ﾌﾗｸﾞ=0 then null else Rｻｰﾋﾞｽ料 end "
	xSql = xSql & ",R純売上 = case when 累計ﾌﾗｸﾞ=0 then null else R純売上 end "
	xSql = xSql & ",R外税対象売上 = case when 累計ﾌﾗｸﾞ=0 then null else R外税対象売上 end "
	xSql = xSql & ",R外税対象売上_標準税率分 = case when 累計ﾌﾗｸﾞ=0 then null else R外税対象売上_標準税率分 end "
	xSql = xSql & ",R外税対象売上_軽減税率分 = case when 累計ﾌﾗｸﾞ=0 then null else R外税対象売上_軽減税率分 end "
	xSql = xSql & ",R内税対象売上 = case when 累計ﾌﾗｸﾞ=0 then null else R内税対象売上 end "
	xSql = xSql & ",R内税対象売上_標準税率分 = case when 累計ﾌﾗｸﾞ=0 then null else R内税対象売上_標準税率分 end "
	xSql = xSql & ",R内税対象売上_軽減税率分 = case when 累計ﾌﾗｸﾞ=0 then null else R内税対象売上_軽減税率分 end "
	xSql = xSql & ",R非課税対象売上 = case when 累計ﾌﾗｸﾞ=0 then null else R非課税対象売上 end "
	xSql = xSql & ",R消費税 = case when 累計ﾌﾗｸﾞ=0 then null else R消費税 end "
	xSql = xSql & ",R消費税_標準税率分 = case when 累計ﾌﾗｸﾞ=0 then null else R消費税_標準税率分 end "
	xSql = xSql & ",R消費税_軽減税率分 = case when 累計ﾌﾗｸﾞ=0 then null else R消費税_軽減税率分 end "
	xSql = xSql & ",R内税消費税 = case when 累計ﾌﾗｸﾞ=0 then null else R内税消費税 end "
	xSql = xSql & ",R内税消費税_標準税率分 = case when 累計ﾌﾗｸﾞ=0 then null else R内税消費税_標準税率分 end "
	xSql = xSql & ",R内税消費税_軽減税率分 = case when 累計ﾌﾗｸﾞ=0 then null else R内税消費税_軽減税率分 end "
	xSql = xSql & ",R組数 = case when 累計ﾌﾗｸﾞ=0 then null else R組数 end "
	xSql = xSql & ",R客数 = case when 累計ﾌﾗｸﾞ=0 then null else R客数 end "
	xSql = xSql & ",R現金売上件数 = case when 累計ﾌﾗｸﾞ=0 then null else R現金売上件数 end "
	xSql = xSql & ",R現金売上金額 = case when 累計ﾌﾗｸﾞ=0 then null else R現金売上金額 end "
	xSql = xSql & ",Rｸﾚｼﾞｯﾄ売上件数 = case when 累計ﾌﾗｸﾞ=0 then null else Rｸﾚｼﾞｯﾄ売上件数 end "
	xSql = xSql & ",Rｸﾚｼﾞｯﾄ売上金額 = case when 累計ﾌﾗｸﾞ=0 then null else Rｸﾚｼﾞｯﾄ売上金額 end "
	xSql = xSql & ",R金券売上件数 = case when 累計ﾌﾗｸﾞ=0 then null else R金券売上件数 end "
	xSql = xSql & ",R金券売上金額 = case when 累計ﾌﾗｸﾞ=0 then null else R金券売上金額 end "
	xSql = xSql & ",Rｸｰﾎﾟﾝ売上釣銭あり件数 = case when 累計ﾌﾗｸﾞ=0 then null else Rｸｰﾎﾟﾝ売上釣銭あり件数 end "
	xSql = xSql & ",Rｸｰﾎﾟﾝ売上釣銭あり金額 = case when 累計ﾌﾗｸﾞ=0 then null else Rｸｰﾎﾟﾝ売上釣銭あり金額 end "
	xSql = xSql & ",Rｸｰﾎﾟﾝ売上釣銭なし件数 = case when 累計ﾌﾗｸﾞ=0 then null else Rｸｰﾎﾟﾝ売上釣銭なし件数 end "
	xSql = xSql & ",Rｸｰﾎﾟﾝ売上釣銭なし金額 = case when 累計ﾌﾗｸﾞ=0 then null else Rｸｰﾎﾟﾝ売上釣銭なし金額 end "
	xSql = xSql & ",R掛売売上件数 = case when 累計ﾌﾗｸﾞ=0 then null else R掛売売上件数 end "
	xSql = xSql & ",R掛売売上金額 = case when 累計ﾌﾗｸﾞ=0 then null else R掛売売上金額 end "
	xSql = xSql & ",R端数値引件数 = case when 累計ﾌﾗｸﾞ=0 then null else R端数値引件数 end "
	xSql = xSql & ",R端数値引金額 = case when 累計ﾌﾗｸﾞ=0 then null else R端数値引金額 end "
	xSql = xSql & ",R戻し件数 = case when 累計ﾌﾗｸﾞ=0 then null else R戻し件数 end "
	xSql = xSql & ",R戻し金額 = case when 累計ﾌﾗｸﾞ=0 then null else R戻し金額 end "
	xSql = xSql & ",R訂正件数 = case when 累計ﾌﾗｸﾞ=0 then null else R訂正件数 end "
	xSql = xSql & ",R訂正金額 = case when 累計ﾌﾗｸﾞ=0 then null else R訂正金額 end "
	xSql = xSql & ",R準備金 = case when 累計ﾌﾗｸﾞ=0 then null else R準備金 end "
	xSql = xSql & ",R入金件数 = case when 累計ﾌﾗｸﾞ=0 then null else R入金件数 end "
	xSql = xSql & ",R入金金額 = case when 累計ﾌﾗｸﾞ=0 then null else R入金金額 end "
	xSql = xSql & ",R出金件数 = case when 累計ﾌﾗｸﾞ=0 then null else R出金件数 end "
	xSql = xSql & ",R出金金額 = case when 累計ﾌﾗｸﾞ=0 then null else R出金金額 end "
	xSql = xSql & ",R返金件数 = case when 累計ﾌﾗｸﾞ=0 then null else R返金件数 end "
	xSql = xSql & ",R返金金額 = case when 累計ﾌﾗｸﾞ=0 then null else R返金金額 end "
	xSql = xSql & ",Rﾚｼﾞ残高 = case when 累計ﾌﾗｸﾞ=0 then null else Rﾚｼﾞ残高 end "
	xSql = xSql & ",R銀行入金額 = case when 累計ﾌﾗｸﾞ=0 then null else R銀行入金額 end "
	xSql = xSql & ",R釣銭回収額 = case when 累計ﾌﾗｸﾞ=0 then null else R釣銭回収額 end "
	xSql = xSql & ",R過不足 = case when 累計ﾌﾗｸﾞ=0 then null else R過不足 end "
	xSql = xSql & ",R仕入準備金 = case when 累計ﾌﾗｸﾞ=0 then null else R仕入準備金 end "
	xSql = xSql & ",R仕入金 = case when 累計ﾌﾗｸﾞ=0 then null else R仕入金 end "
	xSql = xSql & ",R繰越準備金 = case when 累計ﾌﾗｸﾞ=0 then null else R繰越準備金 end "
	xSql = xSql & ",R入金後過不足 = case when 累計ﾌﾗｸﾞ=0 then null else R入金後過不足 end "
	xSql = xSql & ",R値引後売上 = case when 累計ﾌﾗｸﾞ=0 then null else R値引後売上 end "
	xSql = xSql & ",R合計 = case when 累計ﾌﾗｸﾞ=0 then null else R合計 end "
	xSql = xSql & ",R理論残高 = case when 累計ﾌﾗｸﾞ=0 then null else R理論残高 end "
	xSql = xSql & ",R有効日数 = case when 累計ﾌﾗｸﾞ=0 then null else R有効日数 end "
	xSql = xSql & ",R客数予算 = case when 累計ﾌﾗｸﾞ=0 then null else R客数予算 end "
	xSql = xSql & ",R売上予算 = case when 累計ﾌﾗｸﾞ=0 then null else R売上予算 end "
	xSql = xSql & ",R実労働時間 = case when 累計ﾌﾗｸﾞ=0 then null else round(R実労働時間*100,0)/100 end "
	xSql = xSql & ",R組単価 = case when 累計ﾌﾗｸﾞ=0 then null else case when R組数=0 then 0 else round(" & xUriageKinR & "/R組数,0) end end "
	xSql = xSql & ",R客単価 = case when 累計ﾌﾗｸﾞ=0 then null else case when R客数=0 then 0 else round(" & xUriageKinR & "/R客数,0) end end "
	xSql = xSql & ",R席回転率 = case when 累計ﾌﾗｸﾞ=0 then null else case when 席数=0 then 0 else round(R客数/席数/R有効日数*100,0)/100 end end "
	xSql = xSql & ",R席単価 = case when 累計ﾌﾗｸﾞ=0 then null else case when 席数=0 then 0 else round(" & xUriageKinR & "/席数/R有効日数,0) end end "
	xSql = xSql & ",R坪回転率 = case when 累計ﾌﾗｸﾞ=0 then null else case when 坪数=0 then 0 else round(R客数/坪数/R有効日数*100,0)/100 end end "
	xSql = xSql & ",R坪単価 = case when 累計ﾌﾗｸﾞ=0 then null else case when 坪数=0 then 0 else round(" & xUriageKinR & "/坪数/R有効日数,0) end end"
	xSql = xSql & ",R人時生産性 = case when 累計ﾌﾗｸﾞ=0 then null else case when R実労働時間=0 then 0 else round(" & xUriageKinR & "/R実労働時間,0) end end "
	xSql = xSql & ",R人時接客数 = case when 累計ﾌﾗｸﾞ=0 then null else case when R実労働時間=0 then 0 else round(R客数/R実労働時間*1000,0)/1000 end end "
	xSql = xSql & ",R売上予算比 = case when 累計ﾌﾗｸﾞ=0 then null else case when R売上予算=0 then 0 else round(" & xUriageKinR & "/R売上予算*100*100,0)/100 end end "
	xSql = xSql & ",R客数予算比 = case when 累計ﾌﾗｸﾞ=0 then null else case when R客数予算=0 then 0 else round(R客数/R客数予算*100*100,0)/100 end end "
	xSql = xSql & ",R支払1回数 = case when 累計ﾌﾗｸﾞ=0 then null else R支払1回数 end "
	xSql = xSql & ",R支払1金額 = case when 累計ﾌﾗｸﾞ=0 then null else R支払1金額 end "
	xSql = xSql & ",R支払2回数 = case when 累計ﾌﾗｸﾞ=0 then null else R支払2回数 end "
	xSql = xSql & ",R支払2金額 = case when 累計ﾌﾗｸﾞ=0 then null else R支払2金額 end "
	xSql = xSql & ",Rその他回数 = case when 累計ﾌﾗｸﾞ=0 then null else Rその他回数 end "
	xSql = xSql & ",Rその他金額 = case when 累計ﾌﾗｸﾞ=0 then null else Rその他金額 end "
	
	xSql = xSql & ",対象期間=case when 検索条件=3 and 対象日FROM=対象日TO  and 企業CD <> '99999999' and 店舗CD <> '99999'"
	xSql = xSql & "		then case 天候 "
	xSql = xSql & "			when 0 then 対象期間 + '　　天候：未入力'"
	xSql = xSql & "			when 1 then 対象期間 + '　　天候：晴'"
	xSql = xSql & "			when 2 then 対象期間 + '　　天候：曇'"
	xSql = xSql & "			when 3 then 対象期間 + '　　天候：雨'"
	xSql = xSql & "			when 4 then 対象期間 + '　　天候：雪'"
	xSql = xSql & "			else 対象期間 + '　　天候：その他' end"
	'xSql = xSql & "			else 対象期間 end"
	xSql = xSql & "	else 対象期間 end"
	
	xSql = xSql & ",ｸｰﾎﾟﾝ差額= 合計-( 現金売上金額+ ｸﾚｼﾞｯﾄ売上金額+ 金券売上金額+ ｸｰﾎﾟﾝ売上釣銭あり金額+ ｸｰﾎﾟﾝ売上釣銭なし金額+ 掛売売上金額+ 支払1金額+ 支払2金額+ その他金額)"
	xSql = xSql & ",Rｸｰﾎﾟﾝ差額=case when 累計ﾌﾗｸﾞ=0 then null "
	xSql = xSql & "      else R合計-(R現金売上金額+Rｸﾚｼﾞｯﾄ売上金額+R金券売上金額+Rｸｰﾎﾟﾝ売上釣銭あり金額+Rｸｰﾎﾟﾝ売上釣銭なし金額+R掛売売上金額+R支払1金額+R支払2金額+Rその他金額) end "

	xSql = xSql & ",Rﾊﾝﾃﾞｨﾒﾆｭｰ取消件数 = case when 累計ﾌﾗｸﾞ=0 then null else Rﾊﾝﾃﾞｨﾒﾆｭｰ取消件数 end "
	xSql = xSql & ",Rﾊﾝﾃﾞｨﾒﾆｭｰ取消金額 = case when 累計ﾌﾗｸﾞ=0 then null else Rﾊﾝﾃﾞｨﾒﾆｭｰ取消金額 end "
	xSql = xSql & ",R会計前一括取消件数 = case when 累計ﾌﾗｸﾞ=0 then null else R会計前一括取消件数 end "
	xSql = xSql & ",R会計前一括取消金額 = case when 累計ﾌﾗｸﾞ=0 then null else R会計前一括取消金額 end "
	
	xSql = xSql & " WHERE SVA_売上日報.SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND SVA_売上日報.作成日時  = '" & apstrNow & "'"
	'SQL実行
	xCnt = 0
	objConn.commandtimeout = 120
	Server.ScriptTimeout = 120

    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afUpdWK5(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Exit function
    End Select
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(trim(session("Wk_ComCd")), trim(session("Wk_BrcCd")), trim(session("wk_ComType")), "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, false) Then
		'エラー
		asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "afUpdWK5(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		Exit Function
	End If

	'----------------------------------------------
	'　企業情報をUPDATE
	'----------------------------------------------		
	xSql = ""	
	xSql = xSql & "UPDATE SVA_売上日報 set "
	xSql = xSql & " 企業CDL=WK_企業CDL"
	xSql = xSql & ",企業名称L=WK_企業名称L"
	if right(session("ProcId"),1)="2" then 
		xSql = xSql & ",企業名称R=case when SVA_売上日報.企業CD = " & session("Wk_ComCd") & " then '' else WK_企業名称R end"
	else
		xSql = xSql & ",企業名称R=WK_企業名称R"
	end if
	xSql = xSql & ",店舗名称=WK_店舗名称"
	
	xSql = xSql & " FROM ("
	xSql = xSql & " select SESSIONID,作成日時,WK_TBL.企業CD,WK_TBL.店舗CD"
	xSql = xSql & "," & xstrItemKigyoCD_L & " WK_企業CDL," & xstrItemKigyoNM_L & " WK_企業名称L"
	xSql = xSql & "," & xstrItemKigyoNM_R & " WK_企業名称R"
	xSql = xSql & "," & xstrItemTenpoNM & " WK_店舗名称 "

	xSql = xSql & " from SVA_売上日報 WK_TBL "
	xSql = xSql & xstrJoinSql
	xSql = xSql & ") WK_TBL"

	xSql = xSql & " WHERE WK_TBL.SESSIONID=SVA_売上日報.SESSIONID"
	xSql = xSql & "   and WK_TBL.作成日時= SVA_売上日報.作成日時"
	xSql = xSql & "   and WK_TBL.企業CD=SVA_売上日報.企業CD"
	xSql = xSql & "   and WK_TBL.店舗CD=SVA_売上日報.店舗CD"
	xSql = xSql & "   and SVA_売上日報.SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   and SVA_売上日報.作成日時  = '" & apstrNow & "'"

	'SQL実行
	xCnt = 0
	objConn.commandtimeout = 120
	Server.ScriptTimeout = 120

    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afUpdWK5(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Exit function
    End Select
	
	'通常版の場合のみ、総合計のﾚｺｰﾄﾞにも企業情報をUPDATE
	'If Right(Trim(CStr(SESSION("PROCID"))), 1) = "0" Then 
		xSql = ""	
		xSql = xSql & "UPDATE SVA_売上日報 set "
		xSql = xSql & " 企業CDL=WK_企業CDL"
		xSql = xSql & ",企業名称L=WK_企業名称L"
		xSql = xSql & " from (select distinct 企業CD,企業CDL WK_企業CDL,企業名称L WK_企業名称L from SVA_売上日報"
		xSql = xSql & "        where SVA_売上日報.SESSIONID = '" & SESSION.SessionID & "'"
		xSql = xSql & "          and SVA_売上日報.作成日時  = '" & apstrNow & "'"
		xSql = xSql & "          and SVA_売上日報.店舗CD<> 99999) WK_TBL"
		'xSql = xSql & " WHERE WK_TBL.企業CD=SVA_売上日報.企業CD"
		xSql = xSql & "   WHERE SVA_売上日報.店舗CD=99999"
		xSql = xSql & "   and SVA_売上日報.SESSIONID = '" & SESSION.SessionID & "'"
		xSql = xSql & "   and SVA_売上日報.作成日時  = '" & apstrNow & "'"

		'SQL実行
		xCnt = 0
		objConn.commandtimeout = 120
		Server.ScriptTimeout = 120

        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afUpdWK5(crw.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
            Else
            End If
		    Exit function
        End Select	
		
	'end if
		
	afUpdWK5 = true
	
end function

%>
<%
Function afReportHTML()
'************************************************************************
'*  関数名    : Function afReportHTML() 
'*  機能概要  : 帳票表示HTMLの作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*            : Rev 12.1.31 バグ修正 by 高木
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*            : Rev 16.6.21  売上ポータルのカレンダー内リンクから遷移かつ店舗ログイン時、内部的エラーになる不具合を修正 by 田坂
'*            : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim apMeisaiCnt
	Dim apMeisai()
	Dim xobjSvf		'帳票エンジン
	Dim xIdx
	Dim xUriageNm
	Dim xMeisaiCnt
    Dim xResultCode
	
	Dim xWkSql
	Dim xTenpoList
	
	afReportHTML = False

	'対象期間判定処理
	If Cstr(agintJyoken) = "1" Or Cstr(agintJyoken) = "2" Then
		xMeisaiCnt = afJudgeGoukeiOutput
		If CLng(xMeisaiCnt) > 1 And Cstr(apintGokeiFlg) = "1" Then
			'データ無し
			asDisplayMsg("11")
			afReportHTML = True
			Exit Function	
		End If
	End If

'--- ▼ （Rev 12.1.31 修正）
	Call afGetTenpoCdMisai(1)
	
	xTenpoList = split(apstrMeisaiInitialTenpoCd, ",")
'--- ▲ （Rev 12.1.31 修正）

	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT SVA_売上日報.*"
	xSql = xSql & "     , Right('00000000' + convert(varchar,SVA_売上日報.企業CD), 9) + Right('00000' + convert(varchar,SVA_売上日報.店舗CD), 5) As 改ページキー"
	For xIdx = 1 To 5
		xSql = xSql & "     , SVA_売上日報_ﾁｹｯﾄ.ﾁｹｯﾄCD"   & xIdx & " As 表示ﾁｹｯﾄCD"   & xIdx
		xSql = xSql & "     , SVA_売上日報_ﾁｹｯﾄ.ﾁｹｯﾄ名称" & xIdx & " As 表示ﾁｹｯﾄ名称" & xIdx
		xSql = xSql & "     , SVA_売上日報_ﾁｹｯﾄ.件数"     & xIdx & " As 表示件数"     & xIdx
		xSql = xSql & "     , SVA_売上日報_ﾁｹｯﾄ.金額"     & xIdx & " As 表示金額"     & xIdx
		xSql = xSql & "     , SVA_売上日報_ﾁｹｯﾄ.売上区分" & xIdx & " As 表示売上区分" & xIdx
	Next
	xSql = xSql & "     , case when SVA_売上日報_ﾁｹｯﾄ.連番<=2 then 0 else 1 end as ﾁｹｯﾄﾍｯﾀﾞｷｰ"
	xSql = xSql & "  FROM SVA_売上日報"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       SVA_売上日報_ﾁｹｯﾄ"
	xSql = xSql & "    ON SVA_売上日報.SESSIONID = SVA_売上日報_ﾁｹｯﾄ.SESSIONID"
	xSql = xSql & "   AND SVA_売上日報.作成日時  = SVA_売上日報_ﾁｹｯﾄ.作成日時"
	xSql = xSql & "   AND SVA_売上日報.企業CD    = SVA_売上日報_ﾁｹｯﾄ.企業CD"
	xSql = xSql & "   AND SVA_売上日報.店舗CD    = SVA_売上日報_ﾁｹｯﾄ.店舗CD"
	xSql = xSql & " WHERE SVA_売上日報.SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND SVA_売上日報.作成日時  = '" & apstrNow & "'"
	If Request("hidPhase") = "0" And CStr(apintGokeiFlg)<>"1" then
        If CLng(apintTenpoKbn) = 1 Then
		    xSql = xSql & "   AND SVA_売上日報.企業CD  = '" & Right("00000000" & Trim(apstrSelTenpoArr(0,0)),8) & "'"
        Else
            xSql = xSql & "   AND SVA_売上日報.企業CD  = '" & Right("00000000" & Trim(apstrSelKigyoCd),8) & "'"
        End If

		xSql = xSql & "   AND SVA_売上日報.店舗CD  = " & apstrMeisaiInitialTenpoCd	
	End If 
	
	If Request("hidPhase") = "7" and request("hidMeisaiselKigyo") = "" and request("hidMeisaiselTenpo") = "" then
		'画面遷移あり、かつ明細の企業CD、店舗CDが空の場合、取得した企業CD、店舗CDを使用する
        If CLng(apintTenpoKbn) = 1 Then
            '本部ログイン時
		    xSql = xSql & "   AND SVA_売上日報.企業CD  = '" & Right("00000000" & Trim(apstrSelTenpoArr(0,0)),8) & "'"
        Else
            '店舗ログイン時
            xSql = xSql & "   AND SVA_売上日報.企業CD  = '" & Right("00000000" & Trim(apstrSelKigyoCd),8) & "'"
        End If

		xSql = xSql & "   AND SVA_売上日報.店舗CD  = " & apstrMeisaiInitialTenpoCd	
		
	ElseIf Request("hidPhase") = "2" Or Request("hidPhase") = "3" Or Request("hidPhase") = "4" Or Request("hidPhase") = "6" Or Request("hidPhase") = "7" then
		If Cstr(Session("Wk_ComType")) = CON_TENPO Then
			xSql = xSql & "   AND SVA_売上日報.企業CD  = '" & Session("Wk_ComCD") & "'"
			xSql = xSql & "   AND SVA_売上日報.店舗CD  = '" & Session("Wk_BrcCD") & "'"		
		Else
			xSql = xSql & "   AND SVA_売上日報.企業CD  = '" & request("hidMeisaiselKigyo") & "'"
			xSql = xSql & "   AND SVA_売上日報.店舗CD  = '" & request("hidMeisaiselTenpo") & "'"		
		End If
	End If 
	'総合計選択時
	If CStr(apintGokeiFlg)="1" Then
		xSql = xSql & "   AND SVA_売上日報.FCKEY  = '99999999999999'"
	End If
	
	If CLng(xMeisaiCnt) > 1 And Cstr(apintGokeiFlg) = "2" And Request("hidPhase") = "1" Then
		xSql = xSql & "   AND SVA_売上日報.FCKEY  <> '99999999999999'"
	End If

	xSql = xSql & " ORDER BY"
	xSql = xSql & "       case when SVA_売上日報.企業CD=" & session("WK_COMCD") & " then 0 else 1 end"
	xSql = xSql & "     , SVA_売上日報.企業CD"
	xSql = xSql & "     , SVA_売上日報.店舗CD"
	xSql = xSql & "     , SVA_売上日報_ﾁｹｯﾄ.連番"

	'帳票データの存在チェック
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, apMeisaiCnt, apMeisai, "afReportHTML(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'データ無し
		asDisplayMsg(SQL_DATA_NONE_MOVE)
		afReportHTML = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Exit Function
    End Select
		
	If Cstr(Request("hidPhase")) = "0" OR Request("hidPhase") = "2" OR Request("hidPhase") = "3" OR Request("hidPhase") = "4" Or Request("hidPhase") = "7" Then
	'**** 明細表示 ***************************************************
        If apMeisaiCnt > 0 Then
		    Call asMakeHtml(apMeisai,apMeisaiCnt)
%>
		    <script language="javascript">
		    <!--
		       //明細条件をhiddenに設定
   		     jsSetHiddenMeisai();
		    //-->
		    </script>
<%
		    '操作監視履歴(検索終了)
		    If PG_KANSHI="ON" Then
			    Call cfSrchWriteEndLog(False, apstrSystemDate)
		    End If

		    afReportHTML = True
        
        End If
		Exit Function
	End If
	'**** PDF表示 ****************************************************

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
    If agintReducedtaxrateItemOutputFlg = 0 Then
	    xobjSvf.pLayoutFileName = "tar010.xml"
    Else 
	    xobjSvf.pLayoutFileName = "tar010k.xml"
    End If
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    
	Select Case agintJyoken
		Case 1
			xobjSvf.AddItemAssign "条件項目名", "年 計"
		Case 2
			xobjSvf.AddItemAssign "条件項目名", "月 計"
		Case 3			
			xobjSvf.AddItemAssign "条件項目名", "日 計"
	End Select

	Select Case Cstr(apintUriage)
		Case "1"
			xUriageNm = "純売上(税込)"		
		Case "2"
			xUriageNm = "純売上(税抜)"
		Case "3"
			xUriageNm = "総売上(税込)"
		Case "4"
			xUriageNm = "総売上(税抜)"		
	End Select	
	xobjSvf.AddItemAssign "売上実績", xUriageNm

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CLng(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrSystemDate)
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
			SubPdfWin = window.open('../tar010/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
		//-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
	
	afReportHTML = True

End Function
%>
<%
function afGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: function afGetWeekDay(apstrDate) 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'************************************************************************
	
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
%>
<%
Sub asDisplayMsg(vErrCd)
'************************************************************************
'*  関数名　　: Sub asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ画面表示
'*  引数　　　: vErrCd :情報CD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'*            : Rev 17.10.20 【保守対応】店舗ログイン時の内部エラー対応（help-1402） by 力久
'************************************************************************
	Dim xSelKigyoCd
	Dim xSelKigyoCdKikan
	Dim xarrSelKigyoCd
	Dim xIdx

	'明細表示用データカウント
    Call afChkMeisaiCnt()

	Select Case vErrCd
		Case "11"
			'「対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください。」
			xErrMsg = MSG_ERR018
		Case SQL_DATA_NONE_MOVE
		'「検索データはありませんでした」
			xErrMsg = MSG_INF007
	End Select
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div id="divError" style="width:100%; min-height:200px; height: auto ">
		<form name="frmMeisai">
<%
		If Request("hidPhase") = "0" And CStr(apintGokeiFlg)<>"1" then
			If apintTenpoKbn = 0 Then
				xSelKigyoCd =Session("Wk_ComCd")
			Else
				xSelKigyoCd = apstrSelTenpoArr(0,0)
			End If
		End If 
		If Request("hidPhase") = "7" and request("hidMeisaiselKigyo") = "" and request("hidMeisaiselTenpo") = "" then
			'画面遷移あり、かつ明細の企業CD、店舗CDが空の場合、取得した企業CD、店舗CDを使用する
    		If Cstr(Session("Wk_ComType")) = CON_TENPO Then
				xSelKigyoCd = apstrSelKigyoCd
			Else
				xSelKigyoCd  = apstrSelTenpoArr(0,0)
			End If
	    ElseIf Request("hidPhase") = "2" Or Request("hidPhase") = "3" Or Request("hidPhase") = "4" Or Request("hidPhase") = "6" Or Request("hidPhase") = "7" then
			If Cstr(Session("Wk_ComType")) = CON_TENPO Then
				xSelKigyoCd = Session("Wk_ComCD")
			Else
				xSelKigyoCd  = request("hidMeisaiselKigyo")
			End If
		End If
	    
		xSelKigyoCdKikan = split(agstrarrtHeader,"|")
		
		For xIdx = 0 to Ubound(xSelKigyoCdKikan) step 1
			xarrSelKigyoCd = split(xSelKigyoCdKikan(xIdx),",")
			If Cstr(xarrSelKigyoCd(0)) = Cstr(xSelKigyoCd) Then
				agstrHeader = xarrSelKigyoCd(1)
			End If		
		next
	
		If (Cstr(request("rdoJyoken")) = "3" And Cstr(request("rdoKikan")) = "1") Or (Cstr(agintDateF) = Cstr(agintDateT) And Cstr(request("rdoKikan")) = "2" And Cstr(request("rdoJyoken")) = "3") Then
			agstrHeader = agstrHeader & "　天候：未入力" 
		End If
		If Cstr(vErrCd) = "11" Then
			agstrHeader = ""
		End if 
		
		If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) OR (Cstr(Request("hidPhase")) = "1") Then
		Else
			Call asMakeHtml_Info()
		End If

%>	
	<br>
	<table align="center" height="50px" width="100%">
	<tr align="center">
		<td nowrap align="center"><span class = "forMessage"><strong><%=xErrMsg%></strong></span></td></tr>
	</table>
  </form>
<%		If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) OR (Cstr(Request("hidPhase")) = "1") Then
		Else
%>
	<script language="javascript">
	<!--
	//明細条件をhiddenに設定
   		jsSetHiddenMeisai();
	//-->
	</script>
<%End If%>
  
<%
End Sub
%>
<%
Function afChkMeisaiCnt()
'************************************************************************
'*  関数名　　: Function afChkMeisaiCnt() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Ver 11.7.27 版数を001とする  by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xMeisai()
	Dim xIdx
	
	afChkMeisaiCnt = False
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT SVA_売上日報.*"
	xSql = xSql & "  FROM SVA_売上日報"
	'店舗絞込み
	xSql = xSql & " INNER JOIN ("
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintScreenId, Session("Wk_ComCD"), Session("LogonId"), 0, "", apstrselKigyoCd, apstrTenpoID)
	xSql = xSql & " ) WK_選択店舗 "
	xSql = xSql & " ON "
	xSql = xSql & "     SVA_売上日報.企業CD = WK_選択店舗.企業CD "
	xSql = xSql & " AND SVA_売上日報.店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & " WHERE SVA_売上日報.SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND SVA_売上日報.作成日時  = '" & apstrNow & "'"
'	If Cstr(apstrSelTenpoTxt) <> "0" Then
'		xSql = xSql & " AND RIGHT('0000000' + CONVERT(varchar,企業CD),8)"
'		xSql = xSql & "   + RIGHT('000' + CONVERT(varchar,店舗CD),4) IN (" & apstrSelKigyoTenpoTxt & ")"		
'	End If	
	'帳票データの存在チェック

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xMeisai, "afChkMeisaiCnt(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'データ無し
		apintMeisaiCnt = 0
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
    End Select
	
	apintMeisaiCnt = xCnt
	
End Function
%>
<%
Function afJudgeGoukeiOutput()
'************************************************************************
'*  関数名　　　: Function afJudgeGoukeiOutput()
'*  機能概要　　: 総合計を出力するかの判断処理
'*  引数　　　　: 無し
'*  戻り値　　　: ※ SQL_DATA_NONE(-100):ﾃﾞｰﾀ無し / SQL_NG(-99):ｴﾗｰ
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.2 新規作成 by T.Yamamura
'*              : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
Dim xResult

	'対象期間が違う場合は総合計出力しない
	xSql = ""
	xSql = xSql & " SELECT SESSIONID,作成日時,99999999 AS 企業CD "
	xSql = xSql & " ,99999 AS 店舗CD"
	xSql = xSql & "   FROM SVA_売上日報"
	xSql = xSql & "  WHERE SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrNow & "'"
	xSql = xSql & "  GROUP BY SESSIONID,作成日時"
	xSql = xSql & "  ,対象期間"
	
    xResult = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xTemp, "afJudgeGoukeiOutput(crw.asp)", SESSION("PROCID"), False)
    Select Case xResult
    Case SQL_SUCCESS
		xResult = xCnt
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResult) Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintError = G_CON_RESULT_CODE_NG
        End If
    End Select
	
	afJudgeGoukeiOutput = xResult

End Function

Function  afDelWork_UriageNipo()
'************************************************************************
'*	関数名			: Function afDelWork_UriageNipo
'*	機能概要		: SVA_売上日報データ削除
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev.21.6.14 新規作成 by 倉元
'************************************************************************
    Dim xSql
    Dim xCnt
	Dim xParameterList
    Dim xResult

	afDelWork_UriageNipo = False
	
    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "FROM SVA_売上日報 "
	xSql = xSql & "WHERE SESSIONID = ?"
	xSql = xSql & "  AND 作成日時 = ?"
    Call xParameterList.AddVarchar(SESSION.SessionID, 20)
    Call xParameterList.AddVarchar(apstrNow, 19)

	'SQL実行
    xResult = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afDelWork_UriageNipo(crw.asp)", SESSION("PROCID"), False)
	Select Case xResult
		Case SQL_NG
			Call asOutputLogTxt("afDelWork_UriageNipo(crw.asp)",xSql,"", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
	End Select
	
	afDelWork_UriageNipo = True

End Function

Function  afDelWork_UriageNipoTicket()
'************************************************************************
'*	関数名			: Function afDelWork_UriageNipoTicket
'*	機能概要		: SVA_売上日報_ﾁｹｯﾄデータ削除
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev.21.6.14 新規作成 by 倉元
'************************************************************************
    Dim xSql
    Dim xCnt
	Dim xParameterList
    Dim xResult

	afDelWork_UriageNipoTicket = False
	
    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "FROM SVA_売上日報_ﾁｹｯﾄ "
	xSql = xSql & "WHERE SESSIONID = ?"
	xSql = xSql & "  AND 作成日時 = ?"
    Call xParameterList.AddVarchar(SESSION.SessionID, 20)
    Call xParameterList.AddVarchar(apstrNow, 19)

	'SQL実行
    xResult = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afDelWork_UriageNipoTicket(crw.asp)", SESSION("PROCID"), False)
	Select Case xResult
		Case SQL_NG
			Call asOutputLogTxt("afDelWork_UriageNipoTicket(crw.asp)",xSql,"", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Exit Function
	End Select
	
	afDelWork_UriageNipoTicket = True

End Function
%>