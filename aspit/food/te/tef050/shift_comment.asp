<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tef050/include_ajax.asp"-->
<!--#INCLUDE FILE="shift_common.asp"-->
<!--#INCLUDE FILE="shift_comment_js.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名  : shift_comment.asp
'*  機能概要    : シフト変更申請コメント画面を表示
'*  備考        : 
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'*              : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 15.10.5 №15_035 店舗ごとに部署作成・時間表記対応 INCLUDE修正 by 藤本
'*              : Rev 15.10.5  include_ajax.aspに修正 by 吉村
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
%>

<%
Response.Charset = "Shift_JIS"

Dim apstrShinseiCommentData()
Dim aplngShinseiCommentCnt
'入力値
Dim apstrCommentShainCd()
Dim apstrCommentDateFrom()
Dim apstrCommentDateTo()
Dim apstrCommentText()
'元データ
Dim apstrCommentMotoDateFrom()
Dim apstrCommentMotoDateTo()
'削除用データ
Dim apstrCommentDelShainCd
Dim apstrCommentDelDateFrom
Dim apstrCommentDelDateTo
'重複エラーメッセージ用変数
Dim apstrCommentJufukuDateFrom
Dim apstrCommentJufukuDateTo


	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase

	If apstrPhase <> P_CON_SHINSEI_CHECK Then

		'HTML作成
		Call asMakeHtml_ShiftComment()
		'JavaScript作成
		Call asJavaScript_Shift_Comment()
	ElseIf apintErrCd = P_CON_ERR_DB_ERROR Then
		'エラー画面表示
		Call asMakeErrorHtml_OnlyMessage()
	Else
		'JavaScript作成
		Call asJavaScript_Shift_Comment_Check()
	End If



Sub asMain()

    Dim apstrTempShainCd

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
	'検索画面の引継
	apstrKensakuJouken   = CStr(Trim(Request("hidKensakuJouken")))	'検索条件[1:年月日/2:月度]
	apstrSelGatsudo      = CStr(Trim(Request("hidSelDateGatsudo")))	'月度[yyyy/mm]
	apstrSelDateFrom     = CStr(Trim(Request("hidSelDateFrom")))	'年月日From[yyyy/mm/dd]
	apstrSelDateTo       = CStr(Trim(Request("hidSelDateTo")))		'年月日To[yyyy/mm/dd]
	apstrKensakuTenpoIdx = CStr(Trim(Request("hidselTenpo")))		'検索店舗INDEX
	apstrSelBushoCode    = CStr(Trim(Request("hidselBusho")))		'部署CD
	If apstrSelBushoCode <> "" Then
		apstrSelBushoCode = CLng(Right(apstrSelBushoCode,4))
	End If
	apstrJugyouinKubun = CStr(Trim(Request("hidJugyouinKubun")))'従業員区分[1:社員/2:PA/3:全員]
	apstrShainCode     = CStr(Trim(Request("hidShainCode")))	'従業員CD
	'明細画面の引継
	apstrKensakuTenpoCD = CStr(Trim(Request("hidKensakuTenpoCode")))'検索店舗CD
	apstrDateFrom = CStr(Trim(Request("hidDateSpanFrom")))	'対象年月日範囲(From)
	apstrDateTo   = CStr(Trim(Request("hidDateSpanTo")))	'対象年月日範囲(To)
	'明細画面(各社員データ)の引継
	apstrShinseiShainCd  = CStr(Trim(Request("hidShinseiShain")))
	apstrShinseiDate     = CStr(Trim(Request("hidShinseiDate")))
	apstrShinseiDateFrom = CStr(Trim(Request("hidShinseiDateFrom")))
	asptrShinseiDateTo   = CStr(Trim(Request("hidShinseiDateTo")))
	'削除用データ
	apstrCommentDelShainCd  = CStr(Trim(Request("ShinseiDelShain")))
	apstrCommentDelDateFrom = CStr(Trim(Request("ShinseiDelDateFrom")))
	apstrCommentDelDateTo   = CStr(Trim(Request("ShinseiDelDateTo")))
	'引継データの配列セット
	Select Case apstrPhase
		Case P_CON_SHINSEI_CHECK, P_CON_SHINSEI_TOUROKU, P_CON_SHINSEI_KOUSHIN
		'入力チェック・登録処理・更新処理
			Call asSetInputDataMotoData()
	End Select

    Select Case apstrPhase
        Case P_CON_SHINSEI_NEW, P_CON_SHINSEI_PHASE_DATA, P_CON_SHINSEI_PHASE_SHAIN, P_CON_SHINSEI_PHASE_DATE
            apstrTempShainCd = apstrShinseiShainCd
        Case P_CON_SHINSEI_CHECK, P_CON_SHINSEI_TOUROKU
            apstrTempShainCd = apstrCommentShainCd(0)
        Case P_CON_SHINSEI_KOUSHIN, P_CON_SHINSEI_SAKUJO
            apstrTempShainCd = apstrCommentDelShainCd

    End Select
    
     If CStr(apstrTempShainCd) <> "" Then
        '(検索条件の)表示用社員CDから社員CDを取得
        If Not cfGetNaibuShainCD(aplngLogonKigyoCd, apstrTempShainCd, apstrNaibuShainCD) Then Exit Sub
    End If

    '各処理
	Select Case apstrPhase
		Case P_CON_SHINSEI_NEW, P_CON_SHINSEI_PHASE_DATA, P_CON_SHINSEI_PHASE_SHAIN, P_CON_SHINSEI_PHASE_DATE
			'データ取得
			If Not afMain_ShiftComment() Then Exit Sub

		Case P_CON_SHINSEI_CHECK
		'入力チェック
			If Not afCommentTourokuCheck_Jufuku() Then Exit Sub
			apintErrCd = 0

		Case P_CON_SHINSEI_TOUROKU
		'登録処理
			If Not afInsert_ShiftComment() Then Exit Sub
			apintErrCd = P_CON_ERR_TOUROKU

		Case P_CON_SHINSEI_KOUSHIN
		'更新処理
			If Not afUpdate_ShiftComment() Then Exit Sub
			apintErrCd = P_CON_ERR_KOUSHIN

		Case P_CON_SHINSEI_SAKUJO
		'削除処理
			If Not afDelete_ShiftComment() Then Exit Sub
			apintErrCd = P_CON_ERR_SAKUJO

	End Select


End Sub
%>

<%
Sub asSetInputDataMotoData()
'************************************************************************
'*  関数名　　　: Sub asSetInputDataMotoData()
'*  機能概要　　: 入力された値・元データの値を配列化
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xShainCd
Dim xDateFromY
Dim xDateFromM
Dim xDateFromD
Dim xDateToY
Dim xDateToM
Dim xDateToD
Dim xComment
Dim xMotoDateFrom
Dim xMotoDateTo
Dim xIdx
Dim objBASP

	'配列初期化
	Erase apstrCommentShainCd
	Erase apstrCommentDateFrom
	Erase apstrCommentDateTo
	Erase apstrCommentText
	Erase apstrCommentMotoDateFrom
	Erase apstrCommentMotoDateTo

	'引継項目
	xShainCd      = CStr(Trim(Request("ShinseiShain")))
	xDateFromY    = CStr(Trim(Request("ShinseiDateFromY")))
	xDateFromM    = CStr(Trim(Request("ShinseiDateFromM")))
	xDateFromD    = CStr(Trim(Request("ShinseiDateFromD")))
	xDateToY      = CStr(Trim(Request("ShinseiDateToY")))
	xDateToM      = CStr(Trim(Request("ShinseiDateToM")))
	xDateToD      = CStr(Trim(Request("ShinseiDateToD")))
	Set objBASP = Server.CreateObject("BASP21")
	xComment = CStr(Trim(objBASP.Base64( Request("ShinseiComment") , 5)))
	Set objBASP = Nothing
	xMotoDateFrom = CStr(Trim(Request("ShinseiMotoDateFrom")))
	xMotoDateTo   = CStr(Trim(Request("ShinseiMotoDateTo")))

	'配列化
	xShainCd      = Split(xShainCd,",")
	xDateFromY    = Split(xDateFromY,",")
	xDateFromM    = Split(xDateFromM,",")
	xDateFromD    = Split(xDateFromD,",")
	xDateToY      = Split(xDateToY,",")
	xDateToM      = Split(xDateToM,",")
	xDateToD      = Split(xDateToD,",")
	xComment      = Split(xComment,",")
	If xMotoDateFrom <> "" Then
		xMotoDateFrom = Split(xMotoDateFrom,",")
		xMotoDateTo   = Split(xMotoDateTo,",")
	End If
     
	For xIdx = 0 To Ubound(xShainCd)
		ReDim Preserve apstrCommentShainCd(xIdx)
		ReDim Preserve apstrCommentDateFrom(xIdx)
		ReDim Preserve apstrCommentDateTo(xIdx)
		ReDim Preserve apstrCommentText(xIdx)
		ReDim Preserve apstrCommentMotoDateFrom(xIdx)
		ReDim Preserve apstrCommentMotoDateTo(xIdx)
		apstrCommentShainCd(xIdx)  = Trim(xShainCd(xIdx))
		apstrCommentDateFrom(xIdx) = Trim(xDateFromY(xIdx)) & "/" & Trim(xDateFromM(xIdx)) & "/" & Trim(xDateFromD(xIdx))
		apstrCommentDateTo(xIdx)   = Trim(xDateToY(xIdx)) & "/" & Trim(xDateToM(xIdx)) & "/" & Trim(xDateToD(xIdx))
		apstrCommentText(xIdx)     = xComment(xIdx)
		'改行コードを変換
		apstrCommentText(xIdx) = Replace(apstrCommentText(xIdx), vbCrLf, "'+ char(13) + char(10) +'")
		apstrCommentText(xIdx) = Replace(apstrCommentText(xIdx), vbCr, "'+ char(13) + char(10) +'")
		apstrCommentText(xIdx) = Replace(apstrCommentText(xIdx), vbLf, "'+ char(13) + char(10) +'")
		If IsArray(xMotoDateFrom) Then
			apstrCommentMotoDateFrom(xIdx) = Trim(xMotoDateFrom(xIdx))
			apstrCommentMotoDateTo(xIdx)   = Trim(xMotoDateTo(xIdx))
		End If
	Next

End Sub
%>

<%
Function afMain_ShiftComment()
'************************************************************************
'*  関数名　　　: Function afMain_ShiftComment()
'*  機能概要　　: シフト変更申請コメント部データ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************

	afMain_ShiftComment = False

	Select Case apstrPhase
		Case P_CON_SHINSEI_NEW
		'新規作成

			'店舗CDを取得
			If apstrKensakuTenpoIdx <> "0" Then
				If Not afGetTenpoCd(aplngLogonKigyoCd, apstrKensakuTenpoIdx, apstrKensakuTenpoCD) Then Exit Function
			End If

			'対象年月日範囲を取得
			If apstrKensakuJouken = "1" Then
			'年月日
				apstrDateFrom = apstrSelDateFrom
				apstrDateTo   = apstrSelDateTo
			Else
			'月度
				If Not afSetDateSpan(aplngLogonKigyoCd, apstrSelGatsudo, apstrDateFrom, apstrDateTo) Then Exit Function
			End If
			'従業員データを取得
			If Not afGetShinseiShainList() Then Exit Function

		Case P_CON_SHINSEI_PHASE_DATA, P_CON_SHINSEI_PHASE_SHAIN, P_CON_SHINSEI_PHASE_DATE
		'"有"リンク時, 社員リンク時, 日付リンク時
			'シフトコメントデータを取得
			If Not afGetShiftCommentData() Then Exit Function

	End Select

	afMain_ShiftComment = True

End Function
%>

<%
Function afGetShiftCommentData()
'************************************************************************
'*  関数名　　　: Function afGetShiftCommentData()
'*  機能概要　　: シフトコメントデータ(E_ｼﾌﾄ申請ｺﾒﾝﾄF)取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xShimei

	afGetShiftCommentData = False

	xSql = ""
	xSql = xSql & "SELECT M_社員.表示用社員CD "
	xSql = xSql & "     , M_社員.氏名 "
	xSql = xSql & "     , E_ｼﾌﾄ申請ｺﾒﾝﾄF.指定範囲開始日 "
	xSql = xSql & "     , E_ｼﾌﾄ申請ｺﾒﾝﾄF.指定範囲終了日 "
	xSql = xSql & "     , E_ｼﾌﾄ申請ｺﾒﾝﾄF.ｺﾒﾝﾄ "
	xSql = xSql & "  FROM E_ｼﾌﾄ申請ｺﾒﾝﾄF "
	xSql = xSql & "  LEFT JOIN M_社員 "
	xSql = xSql & "    ON E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND E_ｼﾌﾄ申請ｺﾒﾝﾄF.社員CD = M_社員.社員CD "
	xSql = xSql & " WHERE E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "   AND E_ｼﾌﾄ申請ｺﾒﾝﾄF.社員CD = " & apstrNaibuShainCD
	Select Case apstrPhase
		Case P_CON_SHINSEI_PHASE_DATA
			'"有"リンク時
			xSql = xSql & " AND 指定範囲開始日 <= '" & apstrShinseiDate & "' "
			xSql = xSql & " AND 指定範囲終了日 >= '" & apstrShinseiDate & "' "
		Case P_CON_SHINSEI_PHASE_SHAIN
			'社員リンク時
			xSql = xSql & " AND ( ( 指定範囲開始日 <= '" & apstrDateFrom & "' "
			xSql = xSql & "         AND "
			xSql = xSql & "         指定範囲終了日 >= '" & apstrDateFrom & "' "
			xSql = xSql & "       ) OR "
			xSql = xSql & "       ( 指定範囲開始日 <= '" & apstrDateTo & "' "
			xSql = xSql & "         And "
			xSql = xSql & "         指定範囲終了日 >= '" & apstrDateTo & "' "
			xSql = xSql & "       ) OR "
			xSql = xSql & "       ( '" & apstrDateFrom & "' <= 指定範囲開始日 "
			xSql = xSql & "         And "
			xSql = xSql & "         '" & apstrDateTo & "' >= 指定範囲開始日 "
			xSql = xSql & "       ) "
			xSql = xSql & "     ) "
		Case P_CON_SHINSEI_PHASE_DATE
			'日付リンク時
			xSql = xSql & "   AND E_ｼﾌﾄ申請ｺﾒﾝﾄF.指定範囲開始日 = '" & apstrShinseiDateFrom & "'"
			xSql = xSql & "   AND E_ｼﾌﾄ申請ｺﾒﾝﾄF.指定範囲終了日 = '" & asptrShinseiDateTo & "'"
	End Select
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngShinseiCommentCnt, apstrShinseiCommentData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetShiftCommentData(shift_comment.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			'データが無い場合は、氏名だけ取得する
			xSql = ""
			xSql = xSql & "SELECT M_社員.氏名 "
			xSql = xSql & "  FROM M_社員 "
			xSql = xSql & " WHERE 企業CD = " & aplngLogonKigyoCd
			xSql = xSql & "   AND 社員CD = " & apstrNaibuShainCD
			'SQL実行
			Select Case cfGetSearchData(xSql, xShimei, False)
				Case SQL_NG
					Call csOutputLogTxt(Err.Number, "afGetShiftCommentData(shift_comment.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
					apintErrCd = P_CON_ERR_DB_ERROR
					Exit Function
				Case SQL_DATA_NONE
					apintErrCd = P_CON_ERR_KESSAN_NONE
					Exit Function
			End Select
			'初期値をセット
			ReDim Preserve apstrShinseiCommentData(4, 0)
			apstrShinseiCommentData(0, 0) = apstrShinseiShainCd
			apstrShinseiCommentData(1, 0) = xShimei
			apstrShinseiCommentData(2, 0) = apstrDateFrom
			apstrShinseiCommentData(3, 0) = apstrDateTo
			apstrShinseiCommentData(4, 0) = ""
	End Select


	afGetShiftCommentData = True

End Function
%>

<%
Function afCommentTourokuCheck_Jufuku()
'************************************************************************
'*  関数名　　　: Function afCommentTourokuCheck_Jufuku()
'*  機能概要　　: E_ｼﾌﾄ申請ｺﾒﾝﾄFの重複チェック
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xTable
Dim xCount
Dim xData()
Dim xIdx

	afCommentTourokuCheck_Jufuku = False
	apintErrCd = P_CON_ERR_JUFUKU


	'元データ以外のSQL
	xTable = ""
	xTable = xTable & "SELECT * "
	xTable = xTable & "  FROM E_ｼﾌﾄ申請ｺﾒﾝﾄF "
	xTable = xTable & " WHERE E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD = " & aplngLogonKigyoCd
	xTable = xTable & "   AND E_ｼﾌﾄ申請ｺﾒﾝﾄF.社員CD = " & apstrNaibuShainCD
	xTable = xTable & "   AND NOT ( "
	For xIdx = 0 To Ubound(apstrCommentMotoDateFrom)
		If xIdx <> 0 Then
			xTable = xTable & " OR "
		End If
		xTable = xTable & " ( 指定範囲開始日 = '" & apstrCommentMotoDateFrom(xIdx) & "' AND 指定範囲終了日 = '" & apstrCommentMotoDateTo(xIdx) & "' ) "
	Next
	xTable = xTable & "       ) "

	'入力データに当てはまるデータ(重複データ)を取得
	For xIdx = 0 To Ubound(apstrCommentShainCd)
		xSql = ""
		xSql = xSql & " SELECT * "
		xSql = xSql & "   FROM ( " & xTable & " ) WK_TABLE "
		xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "    AND 社員CD = " & apstrNaibuShainCD
		xSql = xSql & "    AND 指定範囲開始日 = '" & apstrCommentDateFrom(xIdx) & "' "
		xSql = xSql & "    AND 指定範囲終了日 = '" & apstrCommentDateTo(xIdx) & "' "
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xCount, xData, False)
			Case SQL_NG
				Call csOutputLogTxt(Err.Number, "afCommentTourokuCheck_Jufuku(shift_shinsei.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
			Case SQL_DATA_NONE
			'データ無し時は重複無し

			Case SQL_SUCCESS
			'データ有り時は重複エラー
				apstrCommentJufukuDateFrom = CStr(apstrCommentDateFrom(xIdx))
				apstrCommentJufukuDateTo   = CStr(apstrCommentDateTo(xIdx))
				Exit Function
		End Select
	Next


	apintErrCd = 0
	afCommentTourokuCheck_Jufuku = True

End Function
%>

<%
Function afInsert_ShiftComment()
'************************************************************************
'*  関数名　　　: Function afInsert_ShiftComment()
'*  機能概要　　: E_ｼﾌﾄ申請ｺﾒﾝﾄFの登録処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount
Dim xIdx

On Error Resume Next

	afInsert_ShiftComment = False


	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans

	'登録処理
	For xIdx = 0 To Ubound(apstrCommentShainCd)
		xSql = ""
		xSql = xSql & " INSERT INTO E_ｼﾌﾄ申請ｺﾒﾝﾄF "
		xSql = xSql & "      ( 企業CD"
		xSql = xSql & "      , 社員CD "
		xSql = xSql & "      , 指定範囲開始日 "
		xSql = xSql & "      , 指定範囲終了日 "
		xSql = xSql & "      , ｺﾒﾝﾄ "
		xSql = xSql & "      , ﾕｰｻﾞID "
		xSql = xSql & "      , 更新日付 "
		xSql = xSql & "      ) VALUES ( "
		xSql = xSql & "        "  & aplngLogonKigyoCd
		xSql = xSql & "      , "  & apstrNaibuShainCD
		xSql = xSql & "      , '" & apstrCommentDateFrom(xIdx) & "' "
		xSql = xSql & "      , '" & apstrCommentDateTo(xIdx) & "' "
		xSql = xSql & "      , '" & apstrCommentText(xIdx) & "' "
		xSql = xSql & "      , '" & apstrLogonUserId & "' "
		xSql = xSql & "      , '" & cfSetDatetime() & "' "
		xSql = xSql & "      ) "
		'**** 実行 ****
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afInsert_ShiftComment(shift_comment.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			Exit Function
		End If
	Next

	'ｺﾐｯﾄ
	objConn.CommitTrans


	afInsert_ShiftComment = True

End Function
%>

<%
Function afUpdate_ShiftComment()
'************************************************************************
'*  関数名　　　: Function afUpdate_ShiftComment()
'*  機能概要　　: E_ｼﾌﾄ申請ｺﾒﾝﾄFの更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount
Dim xIdx

On Error Resume Next

	afUpdate_ShiftComment = False


	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans

	'更新処理
	For xIdx = 0 To Ubound(apstrCommentShainCd)
		xSql = ""
		xSql = xSql & " UPDATE E_ｼﾌﾄ申請ｺﾒﾝﾄF "
		xSql = xSql & "    SET 指定範囲開始日 = '" & apstrCommentDateFrom(xIdx) & "' "
		xSql = xSql & "      , 指定範囲終了日 = '" & apstrCommentDateTo(xIdx) & "' "
		xSql = xSql & "      , ｺﾒﾝﾄ = '" & apstrCommentText(xIdx) & "' "
		xSql = xSql & "      , ﾕｰｻﾞID = '" & apstrLogonUserId & "' "
		xSql = xSql & "      , 更新日付 = '" & cfSetDatetime() & "' "
		xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "    AND 社員CD = " & apstrNaibuShainCD
		xSql = xSql & "    AND 指定範囲開始日 = '" & apstrCommentMotoDateFrom(xIdx) & "' "
		xSql = xSql & "    AND 指定範囲終了日 = '" & apstrCommentMotoDateTo(xIdx) & "' "
		'**** 実行 ****
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afUpdate_ShiftComment(shift_comment.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			Exit Function
		End If
	Next

	'ｺﾐｯﾄ
	objConn.CommitTrans


	afUpdate_ShiftComment = True

End Function
%>

<%
Function afDelete_ShiftComment()
'************************************************************************
'*  関数名　　　: Function afDelete_ShiftComment()
'*  機能概要　　: E_ｼﾌﾄ申請ｺﾒﾝﾄFの削除処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount

On Error Resume Next

	afDelete_ShiftComment = False


	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans

	xSql = ""
	xSql = xSql & " DELETE FROM E_ｼﾌﾄ申請ｺﾒﾝﾄF "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND 社員CD = " & apstrNaibuShainCD
	xSql = xSql & "    AND 指定範囲開始日 = '" & apstrCommentDelDateFrom & "' "
	xSql = xSql & "    AND 指定範囲終了日 = '" & apstrCommentDelDateTo & "' "
	'**** 実行 ****
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afDelete_ShiftComment(shift_comment.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		Exit Function
	End If

	'ｺﾐｯﾄ
	objConn.CommitTrans


	afDelete_ShiftComment = True

End Function
%>

<%
Sub asMakeHtml_ShiftComment()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_ShiftComment()
'*  機能概要　　: シフト変更申請設定画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
%>

<form name="frmShinsei" onsubmit="return false;">

	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">シフト変更申請コメント設定</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>

	<div id="divShinseiMeisai">
<%	If apintErrCd <> 0 Then
	'エラー画面表示
		Call asMakeErrorHtml()
	Else
	'明細画面表示
		Call asMakeHtml_ShiftComment_Meisai()
	End If%>
	</div>

</form>

<%
End Sub
%>

<%
Sub asMakeHtml_ShiftComment_Meisai()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_ShiftComment_Meisai()
'*  機能概要　　: シフト変更申請設定画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*  　　　　    : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xIdx
Dim xShainCode
Dim xShainName
Const CON_SHAIN_CD  = 0
Const CON_SHAIN_NM  = 1
Const CON_DATE_FROM = 2
Const CON_DATE_TO   = 3
Const CON_COMMENT   = 4
Dim xWidth

	Select Case apstrPhase
		Case P_CON_SHINSEI_NEW
			xWidth = "95%"
		Case Else
			xWidth = "750px"
	End Select
%>
	<br>

	<div class="left" style="width:<%=xWidth%>; margin-bottom:5px;">
		<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgSubReset" class="img_button img_right" alt="入力リセット">
	</div>

<%	Select Case apstrPhase
		Case P_CON_SHINSEI_NEW
'★★★★ 新規作成 ★★★★%>
	<table class="tbl_border left" width="<%=xWidth%>">
		<tr>
			<td width="150px" class="cell_header cell_center" rowspan="2" nowrap>従業員名</td>
			<td width="300px" class="cell_header cell_center" nowrap>開始日</td>
			<td class="cell_header cell_center" rowspan="2" nowrap>コメント</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">終了日</td>
		</tr>
		<tr>
			<td class="cell_field" rowspan="2">
				<select name="selShinseiShain" id="idSelShinseiShain" class="sel_100per">
					<%Call csMakeList(apstrShinseiShainData,0,1,apstrShainCode,False,aplngShinseiShainCnt)%>
				</select>
			</td>
			<td class="cell_field" nowrap>
				<%Call asMakeHtml_YMD("From", 0, apstrDateFrom)%>
			</td>
			<td class="cell_field" rowspan="2">
				<textarea name="selShinseiComment" id="idSelShinseiComment_0" class="txtAreaClass" maxlength="200" style="width:100%; height:50px;"></textarea>
			</td>
		</tr>
		<tr>
			<td class="cell_field" nowrap>
				<%Call asMakeHtml_YMD("To", 0, apstrDateTo)%>
			</td>
		</tr>
	</table>

	<%'件数%>
	<input type="hidden" id="idhidShinseiCommentCount" value="0">

	<%'ボタン%>
	<div style="width:<%=xWidth%>; margin-top:10px; margin-bottom:5px;">
		<img src="<%= G_CON_IMG_BTN_SUB_SAVE %>" alt="保存" class="img_right img_button" id="imgSubSave">
	</div>


<%		Case P_CON_SHINSEI_PHASE_DATA, P_CON_SHINSEI_PHASE_SHAIN, P_CON_SHINSEI_PHASE_DATE
'★★★★ "有"リンク時, 社員リンク時, 日付リンク時 ★★★★%>
	<div class="left">
	<table class="tbl_border" width="<%=xWidth%>">
		<tr>
			<td width="50px" class="cell_header cell_center" rowspan="2" nowrap>従業員<br>コード</td>
			<td width="130px" class="cell_header cell_center" rowspan="2" nowrap>従業員名</td>
			<td width="270px" class="cell_header cell_center">開始日</td>
			<td class="cell_header cell_center" rowspan="2">コメント</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">終了日</td>
		</tr>
<%			For xIdx = 0 To Ubound(apstrShinseiCommentData,2)
				xShainCode = "&nbsp;"
				xShainName = "&nbsp;"
				If xIdx = 0 Then
					xShainCode = apstrShinseiCommentData(CON_SHAIN_CD, xIdx)
					xShainName = apstrShinseiCommentData(CON_SHAIN_NM, xIdx)
				End If%>
		<tr>
			<td class="cell_field cell_right" rowspan="2"><%= xShainCode %></td>
			<td class="cell_field cell_left" rowspan="2"><%= xShainName %></td>
			<td class="cell_field" style="height:40px;" nowrap>
				<%Call asMakeHtml_YMD("From", xIdx, apstrShinseiCommentData(CON_DATE_FROM, xIdx))%>
			</td>
			<td class="cell_field" rowspan="2">
				<textarea name="selShinseiComment" id="idSelShinseiComment_<%=xIdx%>" class="txtAreaClass"
				 maxlength="200" style="width:100%; height:70px; word-break:break-all;"><%= apstrShinseiCommentData(CON_COMMENT, xIdx) %></textarea>
			</td>
		</tr>
		<tr>
			<td class="cell_field" style="height:40px;" nowrap>
				<%Call asMakeHtml_YMD("To", xIdx, apstrShinseiCommentData(CON_DATE_TO, xIdx))%>
			</td>
		</tr>
			<%'入力データ%>
			<input type="hidden" name="selShinseiShain" id="idSelShinseiShain_<%=xIdx%>" value="<%= apstrShinseiCommentData(CON_SHAIN_CD, xIdx) %>">
			<%'元データ%>
			<input type="hidden" name="selShinseiMotoFrom" id="idSelShinseiMotoFrom_<%=xIdx%>" value="<%= apstrShinseiCommentData(CON_DATE_FROM, xIdx) %>">
			<input type="hidden" name="selShinseiMotoTo" id="idSelShinseiMotoTo_<%=xIdx%>"   value="<%= apstrShinseiCommentData(CON_DATE_TO, xIdx) %>">
<%			Next%>
	</table>
	</div>

	<div class="left">
	<table>
		<tr>
			<td style="height:56px;"></td>
		</tr>
<%			For xIdx = 0 To Ubound(apstrShinseiCommentData,2)%>
		<tr>
			<td style="height:80px;">
				<img src="<%= G_CON_IMG_BTN_SUB_DELETE %>" alt="削除" class="img_button" onclick="asClickCommentDelete('<%= xIdx %>');">
			</td>
		</tr>
<%			Next%>
	</table>
	</div>

	<%'ボタン%>
	<div class="left" style="width:<%=xWidth%>;">
		<img src="<%= G_CON_IMG_BTN_SUB_SAVE %>" alt="保存" class="img_right img_button" id="imgSubSave">
	</div>

	<%'件数%>
	<input type="hidden" id="idhidShinseiCommentCount" value="<%=Ubound(apstrShinseiCommentData,2)%>">

<%	End Select%>

	<%'引継項目%>
	<input type="hidden" id="idhidPhase" value="<%= apstrPhase %>">

	<%'入力チェックAjax用%>
	<div id="divShiftComment_Check"></div>

<%
Call asMakeHtml_WaitSecond()
%>

<%
End Sub
%>

<%
Sub asMakeHtml_YMD(vKubun, vIndex, vDefaultYMD)
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_YMD()
'*  機能概要　　: 日付HTML作成
'*  引数　　　　: vKubun : 区分[From/To]
'*  　　　　　　: vIndex : インデックス
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*  　　　　    : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xIdx
Dim xYearFrom
Dim xYearTo
Dim xTitle

	If CStr(vKubun) = "From" Then
		xTitle = "開始日"
	Else
		xTitle = "終了日"
	End If

	xYearFrom = CLng(Left(cfSetDatetime(), 4)) - 1
	xYearTo   = CLng(Left(cfSetDatetime(), 4)) + 1
%>
	<select name="selShinseiYear<%=vKubun%>" id="idSelShinseiYear<%=vKubun%>_<%=vIndex%>" class="selNum4" onchange="asGetShinseiYoubi();">
<%	For xIdx = xYearFrom To xYearTo %>
		<option value="<%=xIdx%>"
		 <%If CLng(Left(vDefaultYMD,4)) = CLng(xIdx) Then Response.Write "selected"%>><%=xIdx%></option>
<%	Next %>
	</select>
	<label>年</label>
	<select name="selShinseiMonth<%=vKubun%>" id="idSelShinseiMonth<%=vKubun%>_<%=vIndex%>" class="selNum2" onchange="asGetShinseiYoubi();">
<%	For xIdx = 1 To 12 %>
		<option value="<%= Right("0" & xIdx, 2) %>"
		 <%If Mid(vDefaultYMD,6,2) = Right("0" & xIdx, 2) Then Response.Write "selected"%>><%= Right("0" & xIdx, 2) %></option>
<%	Next %>
	</select>
	<label>月</label>
	<select name="selShinseiDay<%=vKubun%>" id="idSelShinseiDay<%=vKubun%>_<%=vIndex%>" class="selNum2" onchange="asGetShinseiYoubi();">
<%	For xIdx = 1 To 31 %>
		<option value="<%= Right("0" & xIdx, 2) %>"
		 <%If Right(vDefaultYMD,2) = Right("0" & xIdx, 2) Then Response.Write "selected"%>><%= Right("0" & xIdx, 2) %></option>
<%	Next %>
	</select>
	<label>日</label>
	<span id="fntShinseiYoubi<%=vKubun%>_<%=vIndex%>"></span>
	&nbsp;&nbsp;
	<img src="<%= G_CON_IMG_CALENDER %>" class="point imgCalender" alt="カレンダーを表示します"
	 onclick="asChangeCalenderClass(false);
	          csSetPopupSizeSecond();
	          csSetCalender('idSelShinseiYear<%=vKubun%>_<%=vIndex%>','idSelShinseiMonth<%=vKubun%>_<%=vIndex%>','idSelShinseiDay<%=vKubun%>_<%=vIndex%>','<%=xTitle%>','',asGetShinseiYoubi,'<%=xYearFrom%>','<%=xYearTo%>',$('body').scrollTop()+50,200);
	          asSetPositionCalenderForTablet(this);">
<%
End Sub
%>