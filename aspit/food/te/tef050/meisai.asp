<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tef050/include_ajax.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        : 
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'*              : Rev 12.11.19 iOS6,Android4対応 by 高木
'*              : Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'*              : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 15.10.5 №15_035 店舗ごとに部署作成・時間表記対応 INCLUDE修正 by 藤本
'*              : Rev 15.10.5  include_ajax.aspに修正 by 吉村
'*              : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
    agstrLogName = SESSION("PROCID")
%>

<%
Response.Buffer = TRUE

Response.Charset = "Shift_JIS"

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase

	If apintErrCd <> 0 Then
	'エラー画面表示
		If Not apblnBackFlag_tef06 Then
			Select Case apstrPhase
				Case P_CON_PHASE_SEARCH, P_CON_PHASE_MEISAI, P_CON_PHASE_TO_MEISAI
					Call asMakeErrorHtml()
				Case P_CON_PHASE_PDFALL, P_CON_PHASE_PDFSELECT
					Call asMakeErrorHtml_OnlyMessage()
				Case Else
					Call asMakeErrorHtml()
			End Select
		Else
			Call asMakeErrorHtml_TEF06()
		End If
	End If


Sub asMain()


	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Exit Sub
	End If


	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintTenpoKbn	  = 9
	apintFcMode       = CLng(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")
	
	'フェーズ決定
	apstrPhase = CStr(Trim(Request("processing")))

	'検索条件引継
	apstrShinseiType = CStr(Trim(Request("hidShinseiType")))	'[0:単日ｺﾒﾝﾄ/1:範囲ｺﾒﾝﾄ]
	apstrOutputType      = CStr(Trim(Request("hidOutputType")))		'出力条件[1:申請状況を確認/2:申請内容を確認/3:コメント]
	apstrKensakuJouken   = CStr(Trim(Request("hidKensakuJouken")))	'検索条件[1:年月日/2:月度]
	apstrSelGatsudo      = CStr(Trim(Request("hidSelDateGatsudo")))	'月度[yyyy/mm]
	apstrSelDateFrom     = CStr(Trim(Request("hidSelDateFrom")))	'年月日From[yyyy/mm/dd]
	apstrSelDateTo       = CStr(Trim(Request("hidSelDateTo")))		'年月日To[yyyy/mm/dd]
	apstrShinseiData     = CStr(Trim(Request("hidShinseiData")))	'申請データ[1:有/2:無/3:全て]
	apstrKensakuTenpoIdx = CStr(Trim(Request("hidselTenpo")))		'検索店舗INDEX
	apstrSelBushoCode    = CStr(CLng(Right(Trim(Request("hidselBusho")),4)))		'部署CD
	apstrKinmuKeitai     = CStr(Trim(Request("hidKinmuKeitai")))	'勤務形態[1:出勤/2:休暇/3:全て]
	apstrJugyouinKubun   = CStr(Trim(Request("hidJugyouinKubun")))	'従業員区分[1:社員/2:PA/3:全員]
	apstrShainCode       = CStr(Trim(Request("hidShainCode")))		'従業員CD
	apstrCommentInput    = CStr(Trim(Request("hidCommentInput")))	'コメント入力[1:有/2:無/3:全て]
	apstrDisplayOrder    = CStr(Trim(Request("hidDisplayOrder")))	'出力単位ラジオ[1:従業員/2:年月日]
	apstrDisplayPage     = CStr(Trim(Request("hidDisplayPage")))	'出力単位チェック[1:選択した出力単位で改頁する]
	apblnBackFlag_tef06  = CBool(Trim(Request("hidBackFlag_tef06")))	'シフト入力遷移フラグ[True:遷移している]
    apblnUseAppApply     = (Trim(Request("hidUseAppApply")) = "1")  'アプリ申請機能の利用企業の場合にTrue
	'明細情報引継
	apstrKensakuTenpoCD  = CStr(Trim(Request("hidKensakuTenpoCode")))'検索店舗CD
	apstrDateFrom        = CStr(Trim(Request("hidDateSpanFrom")))	'対象年月日範囲(From)
	apstrDateTo          = CStr(Trim(Request("hidDateSpanTo")))		'対象年月日範囲(To)
    apstrCreateDate      = CStr(Trim(Request("hidCreateDate")))		'作成日時
	apstrSelMeisaiJouken = CStr(Trim(Request("hidSelMeisaiJouken")))'明細条件の情報(年月日 OR 従業員CD)
	apstrClickShainCD    = CStr(Trim(Request("hidClickShainCode")))	'選択社員CD

	If apstrCreateDate = "" Then
		apstrCreateDate = cfSetDatetime()
	End If

	If apblnBackFlag_tef06 Then
	'シフト入力からの遷移時、フェーズと企業CDを再設定
		apstrPhase = P_CON_PHASE_TEF06
		aplngLogonKigyoCd = CStr(Trim(Request("SelKigyo")))
	End If
    
    'データ取得時アクセスログの出力
    If apstrSelMeisaiJouken = "" Then '明細表示の場合、変更申請後の再表示は除外
        If apstrPhase = P_CON_PHASE_SEARCH Or apstrPhase = P_CON_PHASE_TEF06 Then
            '検索実行時
            Call csWriteAccessLog("シフト変更申請入力")
        End If
    End If

	'店舗CDを取得
	If apstrKensakuTenpoIdx <> "0" And apstrKensakuTenpoCD = "" Then
		If Not afGetTenpoCd(aplngLogonKigyoCd, apstrKensakuTenpoIdx, apstrKensakuTenpoCD) Then Exit Sub
	End If

	'対象年月日範囲を取得
	If apstrDateFrom = "" Or apstrDateTo = "" Then
		If apstrKensakuJouken = "1" Then
		'年月日
            apstrSelGatsudo = ""
			apstrDateFrom = apstrSelDateFrom
			apstrDateTo   = apstrSelDateTo
		Else
		'月度
			If Not afSetDateSpan(aplngLogonKigyoCd, apstrSelGatsudo, apstrDateFrom, apstrDateTo) Then Exit Sub
		End If
	End If


	'◆◆データ取得・実行◆◆  

	'出力条件が申請状況を確認の明細画面部分の検索条件部表示処理時点では何も行わないため処理を省く(データ無しの対応のため) 
    If CStr(apstrShainCode) <> "" And CStr(apstrPhase) <> P_CON_PHASE_TEF06 And (apstrPhase <> P_CON_PHASE_SEARCH or apstrOutputType <>"1") Then
    	apstrNaibuShainCD = 0 
        '(検索条件の)表示用社員CDから社員CDを取得
        If Not cfGetNaibuShainCD(aplngLogonKigyoCd, apstrShainCode, apstrNaibuShainCD) Then 
        	Call asMakeHtml_Error(99)
        	Exit Sub 
        End if
        '内部用社員CD取得できなかった場合のチェック
        if clng(apstrNaibuShainCD) = 0 then
        	apintErrCd = P_CON_ERR_DATA_NONE
        	Exit Sub
        end if
    End If
    
	Select Case apstrPhase
		Case P_CON_PHASE_SEARCH, P_CON_PHASE_TO_MEISAI
		'検索実行
			Select Case apstrOutputType
			'出力条件
				Case "1"
				'申請状況を確認
				Case "2"
				'申請内容を確認
					'ワークを作成する
					If Not afInsertShinseiMeisaiData() Then Exit Sub
					'明細条件用Select値を取得
					If Not afGetMeisaiJoukenSelect() Then Exit Sub

				Case "3"
				'コメント
					'ワークを作成する
					If Not afInsertShinseiCommentData() Then Exit Sub
					'明細条件用Select値を取得
					If Not afGetMeisaiJoukenSelect() Then Exit Sub

			End Select
        
		Case P_CON_PHASE_MEISAI
		'明細データ取得

			'店舗名称・部署名称を取得
			If Not afGetTenpoBushoName() Then Exit Sub

			'従業員名称を取得
			If Not afGetShainName() Then Exit Sub

			Select Case apstrOutputType
			'出力条件
				Case "1"
				'申請状況を確認
					If Not afGetShinseiKakuninData() Then Exit Sub

				Case "2"
				'申請内容を確認
					If Not afGetShinseiMeisaiData() Then Exit Sub

				Case "3"
				'コメント
					If Not afGetShinseiCommentData() Then Exit Sub

			End Select
        
		Case P_CON_PHASE_MAILSEND
		'メール送信者設定

			'店舗名称・部署名称を取得
			If Not afGetTenpoBushoName() Then Exit Sub

			'従業員名称を取得
			If Not afGetShainName() Then Exit Sub

			'申請確認と同じ処理
			If Not afGetShinseiKakuninData() Then Exit Sub

		Case P_CON_PHASE_TEF06
		'シフト入力からの遷移
			If Not afInsertCommentData_FromTEF06() Then Exit Sub
	End Select
   

	'◆◆データ表示◆◆
	Select Case apstrPhase
		Case P_CON_PHASE_SEARCH, P_CON_PHASE_TO_MEISAI
		'検索実行
			Call asCreateHtml_Jouken()

			'JavaScript関数
			Call asJavaScript_Meisai_Jouken()

		Case P_CON_PHASE_MEISAI
		'明細データ取得
			Select Case apstrOutputType
			'出力条件
				Case "1"
				'申請状況を確認
					Call asMakeHtml_Meisai_ShinseiKakunin()

				Case "2"
				'申請内容を確認
					Call asMakeHtml_Meisai_ShinseiMeisai()

				Case "3"
				'コメント
					Call asMakeHtml_Meisai_ShinseiComment()

			End Select

			'JavaScript
			Call asJavaScript_Meisai_Meisai()

		Case P_CON_PHASE_PDFALL, P_CON_PHASE_PDFSELECT
		'全データ出力, 選択データ出力
			If Not afReportHTML() Then Exit Sub

		Case P_CON_PHASE_MAILSEND
		'メール送信者設定
			'検索条件を表示
			Call asCreateHtml_Jouken()
			'明細画面を表示
			Call asMakeHtml_Meisai_ShinseiKakunin()
			'JavaScript関数
			Call asJavaScript_Meisai_Jouken()

		Case P_CON_PHASE_TEF06
		'シフト入力からの遷移
			'帳票を出力
			If Not afReport_FromTEF06() Then Exit Sub
	End Select

    'データ取得成功時アクセスログの出力
    If apstrSelMeisaiJouken = "" Then '変更申請後の再表示は除外
        If apstrPhase = P_CON_PHASE_SEARCH Or apstrPhase = P_CON_PHASE_TEF06 Then
            '検索実行時
            Call csWriteAccessLogSuccess("シフト変更申請入力")
        End If
    End If

End Sub
%>


<%
Function afInsertShinseiCommentData()
'************************************************************************
'*  関数名　　　: Function afInsertShinseiCommentData()
'*  機能概要　　: 申請コメントデータの作成
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 「コメント入力方法:範囲ｺﾒﾝﾄ」の場合のみ使用する
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount
Dim xJoinSql
Dim xItemKigyoCd_L
Dim xItemKigyoNm_L
Dim xItemKigyoDisp_R
Dim xItemTenpoNm

On Error Resume Next

	afInsertShinseiCommentData = False


	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngLogonKigyoCd, aplngTenpoCd, Trim(CStr(Session("wk_ComType"))), "M_社員", "企業CD", "店舗CD" _
						, xJoinSql, xItemKigyoCd_L, xItemKigyoNm_L, xItemKigyoDisp_R _
						, xItemTenpoNm, False) Then
		'ｴﾗｰ
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		Exit Function
	End If

	'----------------------------------------------
	'　ワークを削除する
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " DELETE FROM SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ "
	xSql = xSql & "  WHERE 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND AspitID = '" & Session("AspitId") & "'"
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afInsertShinseiCommentData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	'----------------------------------------------
	'　ワークに登録する
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " INSERT INTO SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ "
	xSql = xSql & "      ( 作成日時 "
	xSql = xSql & "      , AspitID "
	xSql = xSql & "      , 企業CD "
	xSql = xSql & "      , 企業CDL "
	xSql = xSql & "      , 企業名称L "
	xSql = xSql & "      , 企業名称R "
	xSql = xSql & "      , 開始日 "
	xSql = xSql & "      , 終了日 "
	xSql = xSql & "      , 対象期間 "
	xSql = xSql & "      , 社員CD "
	xSql = xSql & "      , 氏名 "
	xSql = xSql & "      , ｺﾒﾝﾄ "
    xSql = xSql & "      , 表示用社員CD "
	xSql = xSql & "      ) "
	xSql = xSql & " SELECT '" & apstrCreateDate & "' AS 作成日時 "
	xSql = xSql & "      , '" & Session("AspitId") & "' AS AspitID "
	xSql = xSql & "      , M_社員.企業CD "
	xSql = xSql & "      , " & xItemKigyoCd_L & " AS 企業CDL "
	xSql = xSql & "      , " & xItemKigyoNm_L & " AS 企業名称L "
	xSql = xSql & "      , " & xItemKigyoDisp_R & " AS 企業名称R "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請ｺﾒﾝﾄF.指定範囲開始日,'') AS 開始日 "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請ｺﾒﾝﾄF.指定範囲終了日,'') AS 終了日 "
	If apstrKensakuJouken = "1" Then
		'年月日
		xSql = xSql & "  , '" & Left(apstrSelDateFrom,4) & "年" & Mid(apstrSelDateFrom,6,2) & "月" & Right(apstrSelDateFrom,2) & "日"
		xSql = xSql &       "～"
		xSql = xSql &           Left(apstrSelDateTo,4) & "年" & Mid(apstrSelDateTo,6,2) & "月" & Right(apstrSelDateTo,2) & "日" & "' AS 対象期間 "
	Else
		'月度
		xSql = xSql & "  , '" & Left(apstrSelGatsudo,4) & "年" & Right(apstrSelGatsudo,2) & "月度" & "' AS 対象期間 "
	End If
	xSql = xSql & "      , M_社員.社員CD "
	xSql = xSql & "      , M_社員.氏名 "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請ｺﾒﾝﾄF.ｺﾒﾝﾄ,'') AS ｺﾒﾝﾄ "
    xSql = xSql & "      , 表示用社員CD "
	'**** FROM ****
	xSql = xSql & "   FROM M_社員 "
	'**** JOIN ****
	xSql = xSql & "  INNER JOIN ( " & afMakeJoinSql_CommentF()
	xSql = xSql & "             ) AS E_ｼﾌﾄ申請ｺﾒﾝﾄF "
	xSql = xSql & "     ON M_社員.企業CD = E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD "
	xSql = xSql & "    AND M_社員.社員CD = E_ｼﾌﾄ申請ｺﾒﾝﾄF.社員CD "
	'**** JOIN ****
	xSql = xSql & xJoinSql
	'**** WHERE ****
	xSql = xSql & "  WHERE " & afMakeWhereSql_Common()
	'**** 実行 ****
	'SQL実行
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afInsertShinseiCommentData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If


	afInsertShinseiCommentData = True


End Function
%>

<%
Function afInsertCommentData_FromTEF06()
'************************************************************************
'*  関数名　　　: Function afInsertCommentData_FromTEF06()
'*  機能概要　　: 申請コメントデータの作成
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: シフト入力から遷移の場合のみ使用する
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount
Dim xJoinSql
Dim xItemKigyoCd_L
Dim xItemKigyoNm_L
Dim xItemKigyoDisp_R
Dim xItemTenpoNm
Dim xTable

On Error Resume Next

	afInsertCommentData_FromTEF06 = False


	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngLogonKigyoCd, aplngTenpoCd, Trim(CStr(Session("wk_ComType"))), "M_社員", "企業CD", "店舗CD" _
						, xJoinSql, xItemKigyoCd_L, xItemKigyoNm_L, xItemKigyoDisp_R _
						, xItemTenpoNm, False) Then
		'ｴﾗｰ
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		Exit Function
	End If

	'----------------------------------------------
	'　ワークを削除する
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " DELETE FROM SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ "
	xSql = xSql & "  WHERE 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND AspitID = '" & Session("AspitId") & "'"
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afInsertCommentData_FromTEF06(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	'----------------------------------------------
	'　ワークに登録する
	'----------------------------------------------

	'元となる申請データを取得
	xTable = ""
	xTable = xTable & " SELECT 企業CD "
	xTable = xTable & "      , 社員CD "
	xTable = xTable & "      , 指定範囲開始日 AS 開始日 "
	xTable = xTable & "      , 指定範囲終了日 AS 終了日 "
	xTable = xTable & "      , ｺﾒﾝﾄ "
	xTable = xTable & "      , 1 AS ｺﾒﾝﾄﾌﾗｸﾞ "
	xTable = xTable & "   FROM ( " & afMakeJoinSql_CommentF()
	xTable = xTable & "        ) WK_ｺﾒﾝﾄ "
    xTable = xTable & "  WHERE EXISTS (SELECT * FROM M_社員 WITH(NOLOCK) "
    xTable = xTable & "  WHERE 企業CD = " & aplngLogonKigyoCd
    xTable = xTable & "    AND 表示用社員CD IN ( " & CStr(apstrShainCode) & ")"
    xTable = xTable & "    AND M_社員.企業CD = WK_ｺﾒﾝﾄ.企業CD "
    xTable = xTable & "    AND M_社員.社員CD = WK_ｺﾒﾝﾄ.社員CD) "
	xTable = xTable & "  UNION "
	xTable = xTable & " SELECT 企業CD "
	xTable = xTable & "      , 社員CD "
	xTable = xTable & "      , 年月日 AS 開始日 "
	xTable = xTable & "      , '' AS 終了日 "
	xTable = xTable & "      , ISNULL(理由,'') AS ｺﾒﾝﾄ "
	xTable = xTable & "      , 0 AS ｺﾒﾝﾄﾌﾗｸﾞ "
	xTable = xTable & "   FROM E_ｼﾌﾄ申請F "
	xTable = xTable & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xTable = xTable & "    AND 年月日 BETWEEN '" & apstrDateFrom & "' AND '" & apstrDateTo & "' "
    xTable = xTable & "    AND EXISTS (SELECT * FROM M_社員 WITH(NOLOCK) "
    xTable = xTable & "  WHERE 企業CD = " & aplngLogonKigyoCd
    xTable = xTable & "    AND 表示用社員CD IN ( " & CStr(apstrShainCode) & ")"
    xTable = xTable & "    AND M_社員.企業CD = E_ｼﾌﾄ申請F.企業CD "
    xTable = xTable & "    AND M_社員.社員CD = E_ｼﾌﾄ申請F.社員CD) "
	xTable = xTable & "    AND ISNULL(理由,'') <> '' "

	'登録SQL
	xSql = ""
	xSql = xSql & " INSERT INTO SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ "
	xSql = xSql & "      ( 作成日時 "
	xSql = xSql & "      , AspitID "
	xSql = xSql & "      , 企業CD "
	xSql = xSql & "      , 企業CDL "
	xSql = xSql & "      , 企業名称L "
	xSql = xSql & "      , 企業名称R "
	xSql = xSql & "      , 開始日 "
	xSql = xSql & "      , 終了日 "
	xSql = xSql & "      , 対象期間 "
	xSql = xSql & "      , 社員CD "
	xSql = xSql & "      , 氏名 "
	xSql = xSql & "      , ｺﾒﾝﾄ "
	xSql = xSql & "      , 表示用社員CD "
	xSql = xSql & "      ) "
	xSql = xSql & " SELECT '" & apstrCreateDate & "' AS 作成日時 "
	xSql = xSql & "      , '" & Session("AspitId") & "' AS AspitID "
	xSql = xSql & "      , M_社員.企業CD "
	xSql = xSql & "      , " & xItemKigyoCd_L & " AS 企業CDL "
	xSql = xSql & "      , " & xItemKigyoNm_L & " AS 企業名称L "
	xSql = xSql & "      , " & xItemKigyoDisp_R & " AS 企業名称R "
	xSql = xSql & "      , ISNULL(WK_ｺﾒﾝﾄ.開始日,'') AS 開始日 "
	xSql = xSql & "      , ISNULL(WK_ｺﾒﾝﾄ.終了日,'') AS 終了日 "
	xSql = xSql & "      , '" & Left(apstrSelDateFrom,4) & "年" & Mid(apstrSelDateFrom,6,2) & "月" & Right(apstrSelDateFrom,2) & "日"
	xSql = xSql &           "～"
	xSql = xSql &               Left(apstrSelDateTo,4) & "年" & Mid(apstrSelDateTo,6,2) & "月" & Right(apstrSelDateTo,2) & "日" & "' AS 対象期間 "
	xSql = xSql & "      , M_社員.社員CD "
	xSql = xSql & "      , M_社員.氏名 "
	xSql = xSql & "      , ISNULL(WK_ｺﾒﾝﾄ.ｺﾒﾝﾄ,'') AS ｺﾒﾝﾄ "
	xSql = xSql & "      , M_社員.表示用社員CD "
	'**** FROM ****
	xSql = xSql & "   FROM M_社員 "
	'**** JOIN ****
	xSql = xSql & "  INNER JOIN ( " & xTable
	xSql = xSql & "             ) AS WK_ｺﾒﾝﾄ "
	xSql = xSql & "     ON M_社員.企業CD = WK_ｺﾒﾝﾄ.企業CD "
	xSql = xSql & "    AND M_社員.社員CD = WK_ｺﾒﾝﾄ.社員CD "
	'**** JOIN ****
	xSql = xSql & xJoinSql
	'**** 実行 ****
	'SQL実行
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afInsertCommentData_FromTEF06(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If


	afInsertCommentData_FromTEF06 = True

End Function
%>

<%
Function afGetShinseiKakuninData()
'************************************************************************
'*  関数名　　　: Function afGetShinseiKakuninData()
'*  機能概要　　: 申請確認データの取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql

	afGetShinseiKakuninData = False


	xSql = ""
	xSql = xSql & " SELECT M_社員.企業CD "
	xSql = xSql & "      , M_社員.表示用社員CD "
	xSql = xSql & "      , M_社員.氏名 "
	xSql = xSql & "      , CASE WHEN E_ｼﾌﾄ申請F.企業CD IS NOT NULL "
	xSql = xSql & "             THEN '○' ELSE '×' END AS 申請ﾃﾞｰﾀ "
	xSql = xSql & "      , CASE WHEN ISNULL(M_社員.ﾒｰﾙｱﾄﾞﾚｽ,'') = '' THEN 0 ELSE 1 END AS ﾒｰﾙｱﾄﾞﾚｽﾌﾗｸﾞ "
	xSql = xSql & "      , CASE WHEN M_社員.社員区分 = 0 THEN '社員' "
	xSql = xSql & "             WHEN M_社員.社員区分 = 1 THEN 'Ｐ' "
	xSql = xSql & "             WHEN M_社員.社員区分 = 2 THEN 'Ａ' "
	xSql = xSql & "        END AS 社員区分 "
	If apstrPhase <> P_CON_PHASE_MAILSEND Then
		'検索実行の場合
		xSql = xSql & "  , 0 AS ﾁｪｯｸﾌﾗｸﾞ "
	Else
		'定期メールの場合
		xSql = xSql & "  , CASE WHEN E_ｼﾌﾄ申請ﾒｰﾙ自動送信先情報.企業CD IS NOT NULL THEN 1 ELSE 0 END AS ﾁｪｯｸﾌﾗｸﾞ "
	End If
    If apblnUseAppApply Then
        xSql = xSql & "  , CASE WHEN EXISTS (SELECT * FROM [M_APPパスワード] WITH(NOLOCK)"
        xSql = xSql & "               WHERE [M_APPパスワード].[企業CD] = M_社員.企業CD"
        xSql = xSql & "                 AND [M_APPパスワード].[社員CD] = M_社員.社員CD)"
        xSql = xSql & "          AND EXISTS (SELECT * FROM [Z_APPログオン情報] WITH(NOLOCK)"
        xSql = xSql & "               WHERE [Z_APPログオン情報].[企業CD] = M_社員.企業CD"
        xSql = xSql & "                 AND [Z_APPログオン情報].[社員CD] = M_社員.社員CD"
        xSql = xSql & "                 AND [Z_APPログオン情報].[FCMトークン] > '')"
        xSql = xSql & "    THEN 1 ELSE 0 END AS アプリ通知可否 "
    Else
        xSql = xSql & "  , 0 AS アプリ通知可否 "
    End If
	'**** FROM ****
	xSql = xSql & "   FROM M_社員 "
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN ( " & afMakeJoinSql_ShinseiF()
	xSql = xSql & "             ) AS E_ｼﾌﾄ申請F "
	xSql = xSql & "     ON M_社員.企業CD = E_ｼﾌﾄ申請F.企業CD "
	xSql = xSql & "    AND M_社員.社員CD = E_ｼﾌﾄ申請F.社員CD "
	If apstrShinseiType = "1" Then
		'範囲ｺﾒﾝﾄの場合
		'**** JOIN ****
		xSql = xSql & "   LEFT JOIN ( " & afMakeJoinSql_CommentF()
		xSql = xSql & "             ) AS E_ｼﾌﾄ申請ｺﾒﾝﾄF "
		xSql = xSql & "     ON M_社員.企業CD = E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD "
		xSql = xSql & "    AND M_社員.社員CD = E_ｼﾌﾄ申請ｺﾒﾝﾄF.社員CD "
	End If
	If apstrPhase = P_CON_PHASE_MAILSEND Then
		'定期メールの場合
		'**** JOIN ****
		xSql = xSql & "   LEFT JOIN E_ｼﾌﾄ申請ﾒｰﾙ自動送信先情報 "
		xSql = xSql & "     ON M_社員.企業CD = E_ｼﾌﾄ申請ﾒｰﾙ自動送信先情報.企業CD "
		xSql = xSql & "    AND M_社員.社員CD = E_ｼﾌﾄ申請ﾒｰﾙ自動送信先情報.社員CD "
		xSql = xSql & "    AND E_ｼﾌﾄ申請ﾒｰﾙ自動送信先情報.ﾕｰｻﾞID = '" & apstrLogonUserId & "' "
	End If
	'**** WHERE ****
	xSql = xSql & "  WHERE " & afMakeWhereSql_Common()
	'**** GROUP BY ****
	xSql = xSql & "  GROUP BY M_社員.企業CD " 
	xSql = xSql & "         , M_社員.社員CD "
	xSql = xSql & "         , M_社員.表示用社員CD "
	xSql = xSql & "         , M_社員.氏名 "
	xSql = xSql & "         , CASE WHEN E_ｼﾌﾄ申請F.企業CD IS NOT NULL "
	xSql = xSql & "                THEN '○' ELSE '×' END "
	xSql = xSql & "        , M_社員.ﾒｰﾙｱﾄﾞﾚｽ "
	xSql = xSql & "        , M_社員.社員区分 "
	If apstrPhase = P_CON_PHASE_MAILSEND Then
		'定期メールの場合
		xSql = xSql & "    , E_ｼﾌﾄ申請ﾒｰﾙ自動送信先情報.企業CD "
	End If
	If apstrCommentInput = "2" And apstrShinseiType <> "1" Then
		'コメント入力:無 , 指定日ｺﾒﾝﾄの場合
		xSql = xSql & " HAVING MAX(ISNULL(E_ｼﾌﾄ申請F.理由, '') ) = '' "
	End If
	'**** ORDER BY ****
	xSql = xSql & " ORDER BY M_社員.企業CD "
	xSql = xSql & "        , M_社員.表示用社員CD "
	'**** 実行 ****
	Select Case cfMkArraySearchData(xSql, aplngMeisaiCnt, apstrMeisaiData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetShinseiKakuninData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select


	afGetShinseiKakuninData = True

End Function
%>

<%
Function afGetShinseiMeisaiData()
'*******************************************************************************************
'*  関数名　　　: Function afGetShinseiMeisaiData()
'*  機能概要　　: 申請明細データの取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*******************************************************************************************
Dim xSql

	afGetShinseiMeisaiData = False


	xSql = ""
	xSql = xSql & " SELECT SVE_ｼﾌﾄ変更申請入力.年月日 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.曜日 "
	xSql = xSql & "      , CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 1 ELSE DATEPART(weekday, SVE_ｼﾌﾄ変更申請入力.年月日) END AS 曜日番号 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.表示用社員CD "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.氏名 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.勤務区分 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.勤務区分名称 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.店舗CD "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.店舗名称 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.部署CD "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.部署名称 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.申請出勤時間 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.申請退勤時間 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.基本出勤時間 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.基本退勤時間 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.ｺﾒﾝﾄ "
	xSql = xSql & "      , CASE WHEN WK_TABLE.件数 = 1 "
	xSql = xSql & "                  AND SVE_ｼﾌﾄ変更申請入力.申請出勤時間 = SVE_ｼﾌﾄ変更申請入力.基本出勤時間 "
	xSql = xSql & "                  AND SVE_ｼﾌﾄ変更申請入力.申請退勤時間 = SVE_ｼﾌﾄ変更申請入力.基本退勤時間 "
	xSql = xSql & "             THEN 'cell_field' "
	xSql = xSql & "             ELSE 'tdSaiTaishou' "
	xSql = xSql & "        END 差異 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.応援ﾌﾗｸﾞ "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請入力.出勤OKﾌﾗｸﾞ "
	'**** FROM ****
	xSql = xSql & "   FROM SVE_ｼﾌﾄ変更申請入力 "
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN M_祝祭日 "
	xSql = xSql & "     ON SVE_ｼﾌﾄ変更申請入力.年月日 = M_祝祭日.年月日 "
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN (SELECT 作成日時 "
	xSql = xSql & "                   , AspitID "
	xSql = xSql & "                   , 企業CD "
	xSql = xSql & "                   , 年月日 "
	xSql = xSql & "                   , 社員CD "
	xSql = xSql & "                   , COUNT(社員CD) AS 件数 "
	xSql = xSql & "                FROM SVE_ｼﾌﾄ変更申請入力 "
	xSql = xSql & "               GROUP BY 作成日時 "
	xSql = xSql & "                      , AspitID "
	xSql = xSql & "                      , 企業CD "
	xSql = xSql & "                      , 年月日 "
	xSql = xSql & "                      , 社員CD "
	xSql = xSql & "             ) WK_TABLE "
	xSql = xSql & "     ON SVE_ｼﾌﾄ変更申請入力.作成日時 = WK_TABLE.作成日時 "
	xSql = xSql & "    AND SVE_ｼﾌﾄ変更申請入力.AspitID = WK_TABLE.AspitID "
	xSql = xSql & "    AND SVE_ｼﾌﾄ変更申請入力.企業CD = WK_TABLE.企業CD "
	xSql = xSql & "    AND SVE_ｼﾌﾄ変更申請入力.年月日 = WK_TABLE.年月日 "
	xSql = xSql & "    AND SVE_ｼﾌﾄ変更申請入力.社員CD = WK_TABLE.社員CD "
	'**** WHERE ****
	xSql = xSql & "  WHERE SVE_ｼﾌﾄ変更申請入力.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND SVE_ｼﾌﾄ変更申請入力.AspitID = '" & Session("AspitId") & "'"
	If CStr(apstrSelMeisaiJouken) <> "" Then
	'明細条件で選択
		If apstrDisplayOrder = "1" Then
			xSql = xSql & " AND SVE_ｼﾌﾄ変更申請入力.表示用社員CD = " & apstrSelMeisaiJouken
		Else
			xSql = xSql & " AND SVE_ｼﾌﾄ変更申請入力.年月日 = '" & apstrSelMeisaiJouken & "'"
		End If
	End If
	'**** ORDER BY ****
	If apstrDisplayOrder = "1" Then
		'従業員
		xSql = xSql & " ORDER BY SVE_ｼﾌﾄ変更申請入力.企業CD "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請入力.表示用社員CD "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請入力.年月日 "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請入力.店舗CD "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請入力.部署CD "
	Else
		'年月日
		xSql = xSql & " ORDER BY SVE_ｼﾌﾄ変更申請入力.企業CD "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請入力.年月日 "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請入力.店舗CD "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請入力.部署CD "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請入力.表示用社員CD "
	End If
	'**** 実行 ****
	Select Case cfMkArraySearchData(xSql, aplngMeisaiCnt, apstrMeisaiData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetShinseiMeisaiData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select


	afGetShinseiMeisaiData = True

End Function
%>

<%
Function afGetShinseiCommentData()
'************************************************************************
'*  関数名　　　: Function afGetShinseiCommentData()
'*  機能概要　　: 申請コメントデータの取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql

	afGetShinseiCommentData = False

	xSql = ""
	xSql = xSql & " SELECT SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.表示用社員CD "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.氏名 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.開始日 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.終了日 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.ｺﾒﾝﾄ "
	'**** FROM ****
	xSql = xSql & "   FROM SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ "
	'**** WHERE ****
	xSql = xSql & "  WHERE SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.AspitID = '" & Session("AspitId") & "'"
	If CStr(apstrSelMeisaiJouken) <> "" Then
	'明細条件で選択
		If apstrDisplayOrder = "1" Then
			xSql = xSql & " AND SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.表示用社員CD = " & apstrSelMeisaiJouken
		Else
			xSql = xSql & " AND SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.年月日 = '" & apstrSelMeisaiJouken & "'"
		End If
	End If
	'**** ORDER BY ****
	If apstrDisplayOrder = "1" Then
		'従業員
		xSql = xSql & " ORDER BY SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.企業CD "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.表示用社員CD "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.開始日 "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.終了日 "
	Else
		'年月日
		xSql = xSql & " ORDER BY SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.企業CD "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.開始日 "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.終了日 "
		xSql = xSql & "        , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.表示用社員CD "
	End If
	'**** 実行 ****
	Select Case cfMkArraySearchData(xSql, aplngMeisaiCnt, apstrMeisaiData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetShinseiCommentData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select


	afGetShinseiCommentData = True

End Function

%>

<%
Function afGetTenpoBushoName()
'************************************************************************
'*  関数名　　　: Function afGetTenpoBushoName()
'*  機能概要　　: 選択店舗名称・部署名称の取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetTenpoBushoName = False


	If CStr(apstrKensakuTenpoCD) <> "" Then
		xSql = ""
		xSql = xSql & " SELECT 店舗名称 "
		xSql = xSql & "   FROM M_店舗 "
		xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "    AND 店舗CD = " & apstrKensakuTenpoCD
		Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(Err.Number, "afGetTenpoBushoName(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
			Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
				apintErrCd = P_CON_ERR_DATA_NONE
				Exit Function
			Case SQL_SUCCESS
		End Select
		apstrSelTenpoName = xData(0,0)
	Else
		apstrSelTenpoName = "選択無し"
	End If


	If CStr(apstrSelBushoCode) <> "0" Then
		xSql = ""
		xSql = xSql & " SELECT 部署名称 "
		xSql = xSql & "   FROM M_部署 "
		xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "    AND 部署CD = " & apstrSelBushoCode
		Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(Err.Number, "afGetTenpoBushoName(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
			Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
				apintErrCd = P_CON_ERR_DATA_NONE
				Exit Function
			Case SQL_SUCCESS
		End Select
		apstrSelBushoName = xData(0,0)
	Else
		apstrSelBushoName = "選択無し"
	End If


	afGetTenpoBushoName = True

End Function
%>

<%
Function afGetShainName()
'************************************************************************
'*  関数名　　　: Function afGetShainName()
'*  機能概要　　: 指定従業員名の取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetShainName = False


	If CStr(apstrShainCode) <> "" Then
		xSql = ""
		xSql = xSql & " SELECT 氏名 "
		xSql = xSql & "   FROM M_社員 "
		xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "    AND 表示用社員CD = " & apstrShainCode
		If CStr(apstrKensakuTenpoCD) <> "" Then
			xSql = xSql & " AND CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & apstrKensakuTenpoCD
		End If
		If CStr(apstrSelBushoCode) <> "0" Then
			xSql = xSql & " AND CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & apstrSelBushoCode
		End If
		Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(Err.Number, "afGetShainName(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
			Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
				apintErrCd = P_CON_ERR_DATA_NONE
				Exit Function
			Case SQL_SUCCESS
		End Select
		apstrSelShainName = xData(0,0)
	Else
		apstrSelShainName = ""
	End If


	afGetShainName = True

End Function
%>

<%
Function afGetMeisaiJoukenSelect()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiJoukenSelect()
'*  機能概要　　: 明細条件セレクトの取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql

	afGetMeisaiJoukenSelect = False

	If apstrDisplayPage = "1" Then
	'改頁にチェック有り
		If apstrDisplayOrder = "1" Then
		'従業員単位
			xSql = ""
			xSql = xSql & " SELECT 表示用社員CD "
			xSql = xSql & "      , 氏名 "
			If apstrOutputType = "2" Then
			'明細画面
				xSql = xSql & "   FROM SVE_ｼﾌﾄ変更申請入力 "
			Else
			'コメント画面
				xSql = xSql & "   FROM SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ "
			End If
			xSql = xSql & "  WHERE 作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & "    AND AspitID = '" & Session("AspitId") & "'"
			xSql = xSql & "  GROUP BY 表示用社員CD "
			xSql = xSql & "         , 氏名 "
			xSql = xSql & "  ORDER BY 表示用社員CD "
		Else
		'年月日単位(※明細画面しかない)
			xSql = ""
			xSql = xSql & " SELECT 年月日 "
			xSql = xSql & "      , LEFT(年月日,4) + '年' + SUBSTRING(年月日,6,2) + '月' + RIGHT(年月日,2) + '日' AS 年月日ラベル "
			xSql = xSql & "   FROM SVE_ｼﾌﾄ変更申請入力 "
			xSql = xSql & "  WHERE 作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & "    AND AspitID = '" & Session("AspitId") & "'"
			xSql = xSql & "  GROUP BY 年月日 "
			xSql = xSql & "  ORDER BY 年月日 "
		End If

		Select Case cfMkArraySearchData(xSql, aplngMeisaiJoukenCnt, apstrMeisaiJoukenData, False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(Err.Number, "afGetMeisaiJoukenSelect(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
			Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
				apintErrCd = P_CON_ERR_DATA_NONE
				Exit Function
			Case SQL_SUCCESS
		End Select

	Else
		'改頁しない
		aplngMeisaiJoukenCnt = 0

	End If


	afGetMeisaiJoukenSelect = True

End Function
%>

<%
Function afReportHTML()
'************************************************************************
'*  関数名　　　: Function afReportHTML()
'*  機能概要　　: 帳票表示
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*				: Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'*  　　　　    : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xobjSvf		'帳票エンジン
Dim xIdx

'On Error Resume Next

	afReportHTML = False

    '帳票データ抽出SQLの作成
    xSql = afMakePreviewSql()
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			'SQLエラー
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
	End Select


	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	Select Case apstrOutputType
	'出力条件
		Case "2"
		'申請内容を確認
			xobjSvf.pLayoutFileName = "tef050_1.xml"
		Case "3"
		'コメント
			xobjSvf.pLayoutFileName = "tef050_2.xml"
	End Select
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CLng(Request.QueryString("cboReport"))

	'オブジェクトの破棄
	Set xobjSvf = Nothing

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
			SubPdfWin = window.open('../tef050/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=1','',jOption)
		//-->
		</script>
<%
	Else
		Call SendRunReportError()%>
		<script type="text/javascript">
		<!--
			$('#divMeisaiForPDF').show();
		//-->
		</script>
<%	End If
    
	Call CloseAndCleanup()

	afReportHTML = True

End Function
%>

<%
Function afReport_FromTEF06()
'************************************************************************
'*  関数名　　　: Function afReport_FromTEF06()
'*  機能概要　　: 帳票表示
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: シフト入力からの遷移時のみ使用
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*  　　　　    : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCnt
Dim xobjSvf		'帳票エンジン
Dim xIdx
Dim xDateText

'On Error Resume Next

	afReport_FromTEF06 = False


	'対象期間
	xDateText = Left(apstrSelDateFrom,4) & "年" & Mid(apstrSelDateFrom,6,2) & "月" & Right(apstrSelDateFrom,2) & "日"
	xDateText = xDateText & "～"
	xDateText = xDateText & Left(apstrSelDateTo,4) & "年" & Mid(apstrSelDateTo,6,2) & "月" & Right(apstrSelDateTo,2) & "日"

	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & " SELECT SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.企業CDL "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.企業名称L "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.企業名称R "
	xSql = xSql & "      , '" & xDateText & "' AS 対象期間 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.表示用社員CD "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.氏名 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.開始日 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.終了日 "
	xSql = xSql & "      , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.ｺﾒﾝﾄ "
	xSql = xSql & "      , RIGHT('0000000' + CONVERT(varchar, SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.企業CD), 8) AS 改ページキー"
	'**** FROM ****
	xSql = xSql & "   FROM SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ "
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN M_社員 "
	xSql = xSql & "     ON SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.表示用社員CD = M_社員.表示用社員CD "
	'**** WHERE ****
	xSql = xSql & "  WHERE SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.AspitID = '" & Session("AspitId") & "'"
	'**** ORDER BY ****
	'  所属の従業員⇒社員区分⇒従業員CD
	xSql = xSql & " ORDER BY CASE WHEN "
	xSql = xSql & "                    CASE WHEN M_社員.新店舗開始日 <= SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.開始日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & apstrKensakuTenpoCD
	xSql = xSql & "               THEN 0 "
	xSql = xSql & "               ELSE CASE WHEN M_社員.新店舗開始日 <= SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.開始日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	xSql = xSql & "          END "
	If CStr(apstrSelBushoCode) <> "0" Then
		xSql = xSql & "    , CASE WHEN "
		xSql = xSql & "                CASE WHEN M_社員.新店舗開始日 <= SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.開始日 THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & apstrSelBushoCode
		xSql = xSql & "           THEN 0 "
		xSql = xSql & "           ELSE CASE WHEN M_社員.新店舗開始日 <= SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.開始日 THEN M_社員.新部署CD ELSE M_社員.部署CD END "
		xSql = xSql & "      END "
	End If
	xSql = xSql & "        , CASE WHEN M_社員.社員区分 = 0 THEN 0 ELSE 1 END "
	xSql = xSql & "        , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.表示用社員CD "
	xSql = xSql & "        , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.開始日 "
	xSql = xSql & "        , SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.終了日 "
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			'SQLエラー
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
	End Select


	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tef050_2.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CLng(Request.QueryString("cboReport"))

	'オブジェクトの破棄
	Set xobjSvf = Nothing

	'帳票表示HTMLの生成
	If bRunSuccess Then
		'PDF表示%>
		<form name="frmPDF_FromTEF06" action="../tef050/pop_pdf.asp" target="_self" method="post">
			<input type="hidden" name="hidPdfName" value="<%=fName%>">
			<input type="hidden" name="hidType"    value="1">
		</form>
		<script type="text/javascript">
		<!--
			$(function () {
				document.frmPDF_FromTEF06.submit();
			})
		//-->
		</script>
<%
	Else
		Call SendRunReportError()%>
<%	End If
	Call CloseAndCleanup()

	afReport_FromTEF06 = True

End Function
%>

<%
Sub asCreateHtml_Jouken()
'************************************************************************
'*  関数名　　　: Function asCreateHtml_Jouken()
'*  機能概要　　: 検索条件HTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xOutputType
Dim xJugyouinKubun
Dim xDateText
Dim xShinseiData
Dim xKinmuKeitai
Dim xCommentInput
Dim xDisplayOrder

Dim xIdx
Dim xLeftData()
Dim xLeftCount
Dim xRightData()
Dim xRightCount
Const CON_TITLE = 0
Const CON_VALUE = 1
Const CON_NAME  = 2
Const CON_MAX   = 2

	'出力条件
	Select Case apstrOutputType
		Case "1"
			xOutputType = "申請状況を確認"
		Case "2"
			xOutputType = "申請内容を確認"
		Case "3"
			xOutputType = "コメント"
	End Select
	If apstrPhase = P_CON_PHASE_MAILSEND Then
		'定期メール送信の場合は出力条件は無し
		xOutputType = ""
	End If

	'年月日
	If apstrKensakuJouken = "1" Then
		xDateText = Left(apstrSelDateFrom,4) & "年" & Mid(apstrSelDateFrom,6,2) & "月" & Right(apstrSelDateFrom,2) & "日"
		xDateText = xDateText & "～"
		xDateText = xDateText & Left(apstrSelDateTo,4) & "年" & Mid(apstrSelDateTo,6,2) & "月" & Right(apstrSelDateTo,2) & "日"
	Else
		xDateText = Left(apstrSelGatsudo,4) & "年" & Right(apstrSelGatsudo,2) & "月度"
	End If

	'◆◆各項目名称をセット◆◆
	'従業員区分
	Select Case apstrJugyouinKubun
		Case "1"
			xJugyouinKubun = "社員"
		Case "2"
			xJugyouinKubun = "ＰＡ"
		Case "3"
			xJugyouinKubun = "全員"
	End Select
	'申請データ
	Select Case apstrShinseiData
		Case "1"
			xShinseiData = "有"
		Case "2"
			xShinseiData = "無"
		Case "3"
			xShinseiData = "全て"
	End Select
	'勤務形態
	Select Case apstrKinmuKeitai
		Case "1"
			xKinmuKeitai = "出勤"
		Case "2"
			xKinmuKeitai = "休暇"
		Case "3"
			xKinmuKeitai = "全て"
	End Select
	'コメント入力
	Select Case apstrCommentInput
		Case "1"
			xCommentInput = "有"
		Case "2"
			xCommentInput = "無"
		Case "3"
			xCommentInput = "全て"
	End Select
	'出力単位
	Select Case apstrDisplayOrder
		Case "1"
			xDisplayOrder = "従業員"
		Case "2"
			xDisplayOrder = "年月日"
	End Select


	'左側のデータを作成
	xLeftCount = 0
	'店舗名
	If Cstr(Session("wk_ComType")) <> CON_TENPO Then
		ReDim Preserve xLeftData(CON_MAX, xLeftCount)
		xLeftData(CON_TITLE, xLeftCount) = "店舗名"
		xLeftData(CON_VALUE, xLeftCount) = apstrSelTenpoName
		xLeftData(CON_NAME, xLeftCount)  = "lblMeisaiJoukenTenpo"
		xLeftCount = xLeftCount + 1
	End If
	'部署名
	ReDim Preserve xLeftData(CON_MAX, xLeftCount)
	xLeftData(CON_TITLE, xLeftCount) = "部署名"
	xLeftData(CON_VALUE, xLeftCount) = apstrSelBushoName
	xLeftData(CON_NAME, xLeftCount)  = "lblMeisaiJoukenBusho"
	xLeftCount = xLeftCount + 1
	'従業員区分
	ReDim Preserve xLeftData(CON_MAX, xLeftCount)
	xLeftData(CON_TITLE, xLeftCount) = "従業員区分"
	xLeftData(CON_VALUE, xLeftCount) = xJugyouinKubun
	xLeftCount = xLeftCount + 1

	'右側のデータを作成
	xRightCount = 0
	If apstrPhase <> P_CON_PHASE_MAILSEND Then
		'申請データ
		If apstrOutputType <> "3" Then
			ReDim Preserve xRightData(CON_MAX, xRightCount)
			xRightData(CON_TITLE, xRightCount) = "申請データ"
			xRightData(CON_VALUE, xRightCount) = xShinseiData
			xRightCount = xRightCount + 1
		End If
		'勤務形態
		If apstrOutputType <> "1" And apstrOutputType <> "3" Then
			ReDim Preserve xRightData(CON_MAX, xRightCount)
			xRightData(CON_TITLE, xRightCount) = "勤務形態"
			xRightData(CON_VALUE, xRightCount) = xKinmuKeitai
			xRightCount = xRightCount + 1
		End If
		'コメント入力
		If apstrOutputType <> "3" Then
			ReDim Preserve xRightData(CON_MAX, xRightCount)
			xRightData(CON_TITLE, xRightCount) = "コメント入力"
			xRightData(CON_VALUE, xRightCount) = xCommentInput
			xRightCount = xRightCount + 1
		End If
		'出力単位
		If apstrOutputType <> "1" Then
			ReDim Preserve xRightData(CON_MAX, xRightCount)
			xRightData(CON_TITLE, xRightCount) = "出力単位"
			xRightData(CON_VALUE, xRightCount) = xDisplayOrder
			xRightCount = xRightCount + 1
		End If
	End If
%>

<br>
<%	If apstrOutputType <> "1" _
	   And _
	   apstrDisplayPage = "1" _
	   And _
	   aplngMeisaiJoukenCnt > 1 Then
	'★★★次へ前へボタン★★★%>
<table>
	<tr>
		<td width="100px">
			<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" id="btnPrevData" alt="前のデータ" />
		</td>
		<td width="100px">
			<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" id="btnNextData" alt="次のデータ" />
		</td>
		<input type="hidden" id="idhidPrevDataFlg" value="">
	</tr>
</table>
<%	End If%>


<%'★★★検索条件★★★%>
<div class="divMeisaiFrame" id="idDivMeisaiFrame" style="width:800px;">

<table>
<tr>
	<td width="400px" valign="top">
		<table>
<%			If xOutputType <> "" Then%>
			<tr>
				<td width="70px">出力条件</td>
				<td>：&nbsp;&nbsp;</td>
				<td width="300px" nowrap><%= xOutputType %></td>
			</tr>
<%			End If%>
			<tr>
				<td>年月日</td>
				<td>：&nbsp;&nbsp;</td>
				<td nowrap>
<%				If apstrDisplayOrder = "2" And apstrDisplayPage = "1" Then%>
					<select id="idSelMeisaiJouken" name="SelMeisaiJouken" style="width:270px;">
						<%Call csMakeList(apstrMeisaiJoukenData,0,1,apstrSelMeisaiJouken,False,aplngMeisaiJoukenCnt)%>
					</select>
<%				Else%>
					<%= xDateText %>
<%				End If%>
				</td>
			</tr>
<%			For xIdx = 0 To xLeftCount - 1 %>
			<tr>
				<td><%= afGetArrayValue(xLeftData, CON_TITLE, xIdx) %></td>
				<td>：&nbsp;&nbsp;</td>
				<td nowrap id="<%=afGetArrayValue(xLeftData, CON_NAME, xIdx)%>"><%= afGetArrayValue(xLeftData, CON_VALUE, xIdx) %></td>
			</tr>
<%			Next %>
		</table>
	</td>
	<td valign="top">
		<table>
			<tr>
				<td>従業員</td>
				<td>：&nbsp;&nbsp;</td>
				<td nowrap>
<%				If apstrDisplayOrder = "1" And apstrDisplayPage = "1" Then%>
					<select id="idSelMeisaiJouken" name="SelMeisaiJouken" style="width:270px;">
						<%Call csMakeList(apstrMeisaiJoukenData,0,1,apstrSelMeisaiJouken,False,aplngMeisaiJoukenCnt)%>
					</select>
<%				ElseIf apstrShainCode <> "" Then%>
					<label id="lblMeisaiJoukenShain">（<%= apstrShainCode %>）<%= apstrSelShainName %></label>
<%				End If%>
				</td>
			</tr>
<%			For xIdx = 0 To xRightCount - 1 %>
			<tr>
				<td><%= afGetArrayValue(xRightData, CON_TITLE, xIdx) %></td>
				<td>：&nbsp;&nbsp;</td>
				<td nowrap><%= afGetArrayValue(xRightData, CON_VALUE, xIdx) %></td>
			</tr>
<%			Next %>
		</table>
	</td>
</tr>
</table>

</div>


<br>
<%	If apstrOutputType = "1" Then
	'★★★選択・全選択ボタン★★★%>
<table style="margin-bottom:5px; width:600px;">
	<tr>
		<td>
			<img src="<%=G_CON_IMG_BTN_SUB_SELECT_ALL%>" class="img_button img_left" id="btnSelectAll" alt="全選択"/>
			<img src="<%=G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL%>" class="img_button img_left" id="btnSelectCancel" alt="全選択解除"/>
<%	If apstrPhase <> P_CON_PHASE_MAILSEND Then%>
			<img src="<%=P_CON_IMG_BTN_SHINSEINONE%>" class="img_button img_left" id="btnSelectShinseiNone" alt="申請無しを選択"/>
<%	Else%>
		</td>
		<td class="cell_right">
			<img src="<%=P_CON_IMG_BTN_SUB_SETTEI%>" class="img_button" id="btnSubSettei" alt="設定"/>
		</td>
<%	End If%>
	</tr>
</table>

<%	Else
	'★★★データ出力ボタン★★★%>
<table style="">
	<tr>
<%		If apstrDisplayPage = "1" _
		   And _
		   aplngMeisaiJoukenCnt > 1 Then %>
		<td>
			<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnPDFAll" alt="全データ出力"/>
		</td>
		<td>
			<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="選択データ出力"/>
		</td>
<%		Else%>
		<td>
			<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnPDFOutPut" alt="データ出力"/>
		</td>
<%		End If%>
	</tr>
</table>

	<%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
	<div id="divMeisaiForPDF" style="width:100%; height:0px;" class="nodisp"></div>

<%	End If

	If apstrPhase = P_CON_PHASE_TO_MEISAI Then%>
<table style="margin-bottom:5px;">
	<tr>
		<td>
			<img src="<%=G_CON_IMG_BTN_SUB_RETURN%>" class="img_button" id="btnReturn" alt="戻る"/>
		</td>
	</tr>
</table>
<input type="hidden" id="idhidPhaseToMeisaiFlag" value="1">
<%	End If%>

	<%'明細部保持項目%>
	<form name="frmMeisaiJouken">
	<input type="hidden" id="idhidKensakuTenpoCode" value="<%= apstrKensakuTenpoCD %>">	<%'検索店舗CD%>
	<input type="hidden" id="idhidDateSpanFrom"     value="<%= apstrDateFrom %>">		<%'対象年月日範囲(From)%>
	<input type="hidden" id="idhidDateSpanTo"       value="<%= apstrDateTo %>">			<%'対象年月日範囲(To)%>
	<input type="hidden" id="idhidCreateDate"       value="<%= apstrCreateDate %>">		<%'作成日時%>
	<input type="hidden" id="idhidSessionId"        value="<%= Session("AspitId") %>">		<%'AspitID%>
	</form>
<%
End Sub
%>

<%
Function afGetArrayValue(vArray, vCol, vRow)
'************************************************************************
'*  関数名　　　: Function afGetArrayValue()
'*  機能概要　　: 配列の値を取得
'*  引数　　　　: vArray : 配列名
'*  　　　　　　: vCol   : 列
'*  　　　　　　: vRow   : 行
'*  戻り値　　　: 配列の値
'*  備考　　　　: 指定された列・行が存在しない場合は、""を返す
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xReturn

	xReturn = ""
	If vCol <= Ubound(vArray,1) And vRow <= Ubound(vArray,2) Then
		xReturn = vArray(vCol, vRow)
	End If

	afGetArrayValue = xReturn

End Function
%>

<%
Sub asMakeHtml_Meisai_ShinseiKakunin()
'************************************************************************
'*  関数名      : Sub asMakeHtml_Meisai_ShinseiKakunin()
'*  機能概要    : HTML文作成(申請確認データ・定期メール)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'*              : Rev 12.11.19 iOS6,Android4対応 by 高木
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
Const CON_KIGYO_CD     = 0
Const CON_SHAIN_CD     = 1
Const CON_SHAIN_NAME   = 2
Const CON_SHINSEI_DATA = 3
Const CON_MAILADDRESS  = 4
Const CON_SHAINKUBUN   = 5
Const CON_CHECK_FLAG   = 6
Const CON_APP_NOTICE   = 7

Dim xIdx
Dim xDisabled
Dim xChecked
%>

<br>

<form name="frmMeisai">

<table width="600px">
	<tr>
		<td class="cell_header cell_center" width="100px"><%= cfIIf(apblnUseAppApply, "通知", "メール") %>送信</td>
		<td class="cell_header cell_center" width="100px">従業員コード</td>
		<td class="cell_header cell_center" width="200px">従業員名</td>
		<td class="cell_header cell_center" width="100px">社員区分</td>
<%	If apstrPhase <> P_CON_PHASE_MAILSEND Then%>
		<td class="cell_header cell_center" width="100px">申請データ</td>
<%	End If%>
	</tr>
<%	For xIdx = 0 To Ubound(apstrMeisaiData, 2)

		xDisabled = "disabled"
		If CStr(apstrMeisaiData(CON_MAILADDRESS, xIdx)) = "1" Then
			xDisabled = ""
		End If
		If apblnUseAppApply And CStr(apstrMeisaiData(CON_APP_NOTICE, xIdx)) = "1" Then
			xDisabled = ""
		End If
		xChecked = ""
		If CStr(apstrMeisaiData(CON_CHECK_FLAG, xIdx)) = "1" Then
			xChecked = "checked"
		End If %>
	<tr>
		<td class="cell_field cell_center">
			<input type="checkbox" id="idChkMailSend_<%=xIdx%>" name="chkMailSend" value="1" <%= xDisabled %> <%= xChecked %>>
			<input type="hidden" name="hidChkMailSendShainCD" value="<%= apstrMeisaiData(CON_SHAIN_CD, xIdx) %>">
		</td>
<%	If apstrPhase <> P_CON_PHASE_MAILSEND Then%>
		<td class="cell_field cell_right">
			<a href="javascript:;"
			 onclick="asLinkClick_ShiftKakunin(<%=apstrMeisaiData(CON_SHAIN_CD, xIdx)%>);"><%= apstrMeisaiData(CON_SHAIN_CD, xIdx) %></a>
		</td>
		<td class="cell_field cell_left" width="150px">
			<a href="javascript:;"
			 onclick="asLinkClick_ShiftKakunin(<%=apstrMeisaiData(CON_SHAIN_CD, xIdx)%>);"><%= apstrMeisaiData(CON_SHAIN_NAME, xIdx) %></a>
		</td>
<%	Else%>
		<td class="cell_field cell_right"><%= apstrMeisaiData(CON_SHAIN_CD, xIdx) %></td>
		<td class="cell_field cell_left" width="150px"><%= apstrMeisaiData(CON_SHAIN_NAME, xIdx) %></td>
<%	End If%>
		<td class="cell_field cell_center"><%= apstrMeisaiData(CON_SHAINKUBUN, xIdx) %></td>
<%	If apstrPhase <> P_CON_PHASE_MAILSEND Then%>
		<td class="cell_field cell_center"><%= apstrMeisaiData(CON_SHINSEI_DATA, xIdx) %></td>
<%	End If%>
	</tr>
	<input type="hidden" id="idhidShinseiNoneFlag_<%=xIdx%>" value="<%= apstrMeisaiData(CON_SHINSEI_DATA, xIdx) %>">
<%	Next%>
</table>

	<input type="hidden" id="idhidShinseiNoneCount" value="<%= Ubound(apstrMeisaiData, 2) %>">

	<input type="hidden" id="hidSelDateGatsudo"		value="<%= apstrSelGatsudo %>">	<%'月度[yyyy/mm] %>
	<input type="hidden" id="hidDate_F"		value="<%= apstrDateFrom %>">	<%'年月日From[yyyy/mm/dd] %>
	<input type="hidden" id="hidDate_T"		value="<%= apstrDateTo %>">		<%'年月日To[yyyy/mm/dd] %>

<br>

</form>
<%
End Sub
%>

<%
Sub asMakeHtml_Meisai_ShinseiMeisai()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_Meisai_ShinseiMeisai()
'*  機能概要　　: HTML文作成(申請明細データ)
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*  　　　　    : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Const CON_DATE            = 0
Const CON_WEEKDAY         = 1
Const CON_WEEKNUM         = 2
Const CON_SHAIN_CD        = 3
Const CON_SHAIN_NAME      = 4
Const CON_KINMU_KUBUN_NUM = 5
Const CON_KINMU_KUBUN     = 6
Const CON_TENPO_CD        = 7
Const CON_TENPO_NAME      = 8
Const CON_BUSHO_CD        = 9
Const CON_BUSHO_NAME      = 10
Const CON_SHINSEI_SHUKKIN = 11
Const CON_SHINSEI_TAIKIN  = 12
Const CON_KIHON_SHUKKIN   = 13
Const CON_KIHON_TAIKIN    = 14
Const CON_COMMENT         = 15
Const CON_SAI_CLASS       = 16
Const CON_OUEN_FLAG       = 17
Const CON_SHUKKIN_OK_FLAG = 18

Dim xIdx
Dim xBackTenpo
Dim xBackBusho
Dim xTenpoBushoHeader
Dim xBackShain
Dim xTableWidth
Dim xCommentWidth
Dim xCommentClass

	If apstrShinseiType = "1" Then
	'コメント入力方法:範囲ｺﾒﾝﾄ
		xTableWidth = "auto"
		xCommentWidth = "50px"
		xCommentClass = "cell_center"
	Else
	'コメント入力方法:単日ｺﾒﾝﾄ
		xTableWidth = "95%"
		xCommentWidth = "auto"
		xCommentClass = "cell_left"
	End If
%>

<br>

<form name="frmMeisai">

<table width="<%=xTableWidth%>">
	<tr>
		<td width="50px" class="cell_header cell_center" rowspan="2" nowrap>日付</td>
		<td width="30px" class="cell_header cell_center" rowspan="2" nowrap>曜日</td>
		<td width="70px" class="cell_header cell_center" rowspan="2" nowrap>従業員<br>コード</td>
		<td width="150px" class="cell_header cell_center" rowspan="2" nowrap>従業員名</td>
		<td width="30px" class="cell_header cell_center" rowspan="2" nowrap>勤務<br>区分</td>
		<td class="cell_header cell_center" colspan="2" nowrap>申請時間</td>
		<td class="cell_header cell_center" colspan="2" nowrap>基本時間</td>
		<td width="<%=xCommentWidth%>" class="cell_header cell_center" rowspan="2" nowrap>コメント</td>
	</tr>
	<tr>
		<td width="50px" class="cell_header cell_center">出勤</td>
		<td width="50px" class="cell_header cell_center">退勤</td>
		<td width="50px" class="cell_header cell_center">出勤</td>
		<td width="50px" class="cell_header cell_center">退勤</td>
	</tr>
<%
	xBackTenpo = ""
	xBackBusho = ""
	xBackShain = ""
	For xIdx = 0 To Ubound(apstrMeisaiData, 2)
		If CStr(apstrMeisaiData(CON_TENPO_CD, xIdx)) <> xBackTenpo Or CStr(apstrMeisaiData(CON_BUSHO_CD, xIdx)) <> xBackBusho Then
			If CStr(apstrMeisaiData(CON_TENPO_CD, xIdx)) = "0" Then
				xTenpoBushoHeader = "申請データ無し"
			Else
				xTenpoBushoHeader = "店舗名：" & apstrMeisaiData(CON_TENPO_NAME, xIdx) & "　　部署名：" & apstrMeisaiData(CON_BUSHO_NAME, xIdx)
			End If
			If CStr(apstrMeisaiData(CON_OUEN_FLAG, xIdx)) = "1" Then
				xTenpoBushoHeader = "[応援] " & xTenpoBushoHeader
			End If
			'社員CDのリセット
			xBackShain = "" %>
	<tr>
		<td class="cell_header3 cell_left" colspan="10"><%= xTenpoBushoHeader %></td>
	</tr>
<%		End If %>
	<tr>
		<td class="<%=apstrMeisaiData(CON_SAI_CLASS, xIdx)%> cell_center">
			<a href="javascript:;" id="idAHref_<%=xIdx%>" onclick="asLinkClick_ShiftMeisai('<%=xIdx%>');"><%= Right(apstrMeisaiData(CON_DATE, xIdx), 5) %></a>
			<input type="hidden" id="idhidShinseiDate_<%=xIdx%>"    value="<%= apstrMeisaiData(CON_DATE, xIdx) %>">
			<input type="hidden" id="idhidShinseiShukkin_<%=xIdx%>" value="<%= apstrMeisaiData(CON_SHINSEI_SHUKKIN, xIdx) %>">
			<input type="hidden" id="idhidShinseiTaikin_<%=xIdx%>"  value="<%= apstrMeisaiData(CON_SHINSEI_TAIKIN, xIdx) %>">
			<input type="hidden" id="idhidShinseiShain_<%=xIdx%>"   value="<%= apstrMeisaiData(CON_SHAIN_CD, xIdx) %>">
			<input type="hidden" id="idhidShinseiShainNm_<%=xIdx%>" value="<%= apstrMeisaiData(CON_SHAIN_NAME, xIdx) %>">
			<input type="hidden" id="idhidShinseiKinmu_<%=xIdx%>"   value="<%= apstrMeisaiData(CON_KINMU_KUBUN_NUM, xIdx) %>">
			<input type="hidden" id="idhidShinseiTenpo_<%=xIdx%>"   value="<%= apstrMeisaiData(CON_TENPO_CD, xIdx) %>">
			<input type="hidden" id="idhidShinseiBusho_<%=xIdx%>"   value="<%= apstrMeisaiData(CON_BUSHO_CD, xIdx) %>">
			<input type="hidden" id="idhidShinseiComment_<%=xIdx%>" value="<%= apstrMeisaiData(CON_COMMENT, xIdx) %>">
			<input type="hidden" id="idhidShinseiShukkinOKFlg_<%=xIdx%>" value="<%= apstrMeisaiData(CON_SHUKKIN_OK_FLAG, xIdx) %>">
		</td>
		<td class="<%=apstrMeisaiData(CON_SAI_CLASS, xIdx)%> cell_center">
			<span class="colorWeekday<%=apstrMeisaiData(CON_WEEKNUM, xIdx)%>"><%= Right(apstrMeisaiData(CON_WEEKDAY, xIdx), 5) %></span>
		</td>
<%		If xBackShain <> CStr(apstrMeisaiData(CON_SHAIN_CD, xIdx)) Then%>
		<td class="<%=apstrMeisaiData(CON_SAI_CLASS, xIdx)%> cell_right"><%= apstrMeisaiData(CON_SHAIN_CD, xIdx) %></td>
		<td class="<%=apstrMeisaiData(CON_SAI_CLASS, xIdx)%> cell_left" width="150px"><%= apstrMeisaiData(CON_SHAIN_NAME, xIdx) %></td>
<%		Else%>
		<td class="<%=apstrMeisaiData(CON_SAI_CLASS, xIdx)%> cell_right">&nbsp;</td>
		<td class="<%=apstrMeisaiData(CON_SAI_CLASS, xIdx)%> cell_left" width="150px">&nbsp;</td>
<%		End If%>
		<td class="<%=apstrMeisaiData(CON_SAI_CLASS, xIdx)%> cell_center"><%= cfSetSpace(apstrMeisaiData(CON_KINMU_KUBUN, xIdx)) %></td>
		<td class="<%=apstrMeisaiData(CON_SAI_CLASS, xIdx)%> cell_center"><%= cfSetSpace(apstrMeisaiData(CON_SHINSEI_SHUKKIN, xIdx)) %></td>
		<td class="<%=apstrMeisaiData(CON_SAI_CLASS, xIdx)%> cell_center"><%= cfSetSpace(apstrMeisaiData(CON_SHINSEI_TAIKIN, xIdx)) %></td>
		<td class="<%=apstrMeisaiData(CON_SAI_CLASS, xIdx)%> cell_center"><%= cfSetSpace(apstrMeisaiData(CON_KIHON_SHUKKIN, xIdx)) %></td>
		<td class="<%=apstrMeisaiData(CON_SAI_CLASS, xIdx)%> cell_center"><%= cfSetSpace(apstrMeisaiData(CON_KIHON_TAIKIN, xIdx)) %></td>
		<td class="<%=apstrMeisaiData(CON_SAI_CLASS, xIdx)%> cell_sample <%= xCommentClass %>">
<%		If apstrShinseiType = "1" And CStr(apstrMeisaiData(CON_COMMENT, xIdx)) <> "" Then
		'コメント入力方法:範囲ｺﾒﾝﾄ%>
			<a href="javascript:;" onclick="asLinkClick_ShiftCommentData('<%=xIdx%>')">
				<%= cfSetSpace(apstrMeisaiData(CON_COMMENT, xIdx)) %>
			</a>
<%		Else
		'コメント入力方法:単日ｺﾒﾝﾄ%>
			<%= cfSetSpace(apstrMeisaiData(CON_COMMENT, xIdx)) %>
<%		End If%>
		</td>
	</tr>
<%		xBackTenpo = CStr(apstrMeisaiData(CON_TENPO_CD, xIdx))
		xBackBusho = CStr(apstrMeisaiData(CON_BUSHO_CD, xIdx))
		xBackShain = CStr(apstrMeisaiData(CON_SHAIN_CD, xIdx))
	Next%>
</table>

<br>

</form>
<%
End Sub
%>

<%
Sub asMakeHtml_Meisai_ShinseiComment()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_Meisai_ShinseiComment()
'*  機能概要　　: HTML文作成(申請コメントデータ)
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*  　　　　    : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Const CON_SHAIN_CD   = 0
Const CON_SHAIN_NAME = 1
Const CON_DATE_FROM  = 2
Const CON_DATE_TO    = 3
Const CON_DATE       = 2
Const CON_WEEKNUM    = 3
Const CON_COMMENT    = 4
Const CON_WEEKDAY    = 5

Dim xIdx
Dim xDateSpan
Dim xWeekName
Dim xBackShain
Dim xComment
%>

<br>

<form name="frmMeisai">

<table id="idTblShinseiComment" width="auto">
	<tr>
		<td width="70px" class="cell_header cell_center" nowrap>従業員<br>コード</td>
		<td width="150px" class="cell_header cell_center" nowrap>従業員名</td>
		<td width="100px" class="cell_header cell_center" nowrap>日付範囲</td>
		<td class="cell_header cell_center">コメント</td>
	</tr>
<%
	xBackShain = ""
	For xIdx = 0 To Ubound(apstrMeisaiData, 2)

		xDateSpan = ""
		If CStr(apstrMeisaiData(CON_DATE_FROM, xIdx)) <> "" And CStr(apstrMeisaiData(CON_DATE_TO, xIdx)) <> "" Then
			xDateSpan = xDateSpan & Right(apstrMeisaiData(CON_DATE_FROM, xIdx), 5)
			xDateSpan = xDateSpan & "～"
			xDateSpan = xDateSpan & Right(apstrMeisaiData(CON_DATE_TO, xIdx), 5)
		End If%>
	<tr>
<%		If xBackShain <> CStr(apstrMeisaiData(CON_SHAIN_CD, xIdx)) Then%>
		<td class="cell_field cell_right" nowrap>
			<a href="javascript:;" onclick="asLinkClick_ShiftCommentShain('<%=xIdx%>');"><%= apstrMeisaiData(CON_SHAIN_CD, xIdx) %></a>
		</td>
		<td class="cell_field cell_left" nowrap>
			<a href="javascript:;" onclick="asLinkClick_ShiftCommentShain('<%=xIdx%>');"><%= apstrMeisaiData(CON_SHAIN_NAME, xIdx) %></a>
		</td>
<%		Else%>
		<td class="cell_field cell_right">&nbsp;</td>
		<td class="cell_field cell_left" width="150px">&nbsp;</td>
<%		End If%>
		<td class="cell_field cell_center" nowrap>
			<a href="javascript:;"id="idAHref_<%=xIdx%>" onclick="asLinkClick_ShiftCommentDate('<%=xIdx%>');"><%= xDateSpan %></a>
			<input type="hidden" id="idhidShinseiShain_<%=xIdx%>"    value="<%= apstrMeisaiData(CON_SHAIN_CD, xIdx) %>">
			<input type="hidden" id="idhidshinseiDateFrom_<%=xIdx%>" value="<%= apstrMeisaiData(CON_DATE_FROM, xIdx) %>">
			<input type="hidden" id="idhidshinseiDateTo_<%=xIdx%>"   value="<%= apstrMeisaiData(CON_DATE_TO, xIdx) %>">
		</td>
<%		xComment = apstrMeisaiData(CON_COMMENT, xIdx)
		xComment = Replace(xComment, vbCrLf, "<br>")
		xComment = Replace(xComment, vbCr, "<br>")
		xComment = Replace(xComment, vbLf, "<br>")%>
		<td class="cell_field cell_left"><%= cfSetSpace(xComment) %></td>
	</tr>
<%		xBackShain = CStr(apstrMeisaiData(CON_SHAIN_CD, xIdx))
	Next%>
</table>

<br>

</form>
<%
End Sub
%>