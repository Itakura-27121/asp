<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tef050/include_ajax.asp"-->
<!--#INCLUDE FILE="shift_common.asp"-->
<!--#INCLUDE FILE="shift_shinsei_js.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名  : shift_shinsei.asp
'*  機能概要    : シフト変更申請設定画面を表示
'*  備考        : 
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'*              : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 15.9.17 №15_035 店舗ごとに部署作成・時間表記対応 追加修正分 by 藤本
'*              : Rev 15.10.5  include_ajax.aspに修正 by 吉村
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
%>

<%
Response.Charset = "Shift_JIS"

Dim apstrShinseiDateData()
Dim aplngShinseiDateCnt
Dim apstrShinseiBushoData()
Dim aplngShinseiBushoCnt
Dim apstrShiftStartTime
Dim apstrShiftEndTime
Dim apstrShinseiMotoTenpo
Dim apstrShinseiMotoBusho
'重複エラーメッセージ用テキスト
Dim apstrShinseiJufukuErrText
'他申請しているデータ数
Dim aplngShinseiRegisterdCount
'他申請しているデータ情報
Dim apstrShinseiRegisterdData


	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase

	If apstrPhase <> P_CON_SHINSEI_CHECK Then

		'HTML作成
		Call asMakeHtml_ShiftShinsei()
		'JavaScript作成
		Call asJavaScript_Shift_Shinsei()
	Else
		'JavaScript作成
		Call asJavaScript_Shift_Shinsei_Check()
	End If


Sub asMain()

Dim objBASP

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
	
	Set objBASP = Server.CreateObject("BASP21")
	'フェーズ決定
	apstrPhase = CStr(Trim(Request("processing")))
	'検索画面の引継
	apstrShinseiType = CStr(Trim(Request("hidShinseiType")))	'[0:単日ｺﾒﾝﾄ/1:範囲ｺﾒﾝﾄ]
	apstrKensakuJouken   = CStr(Trim(Request("hidKensakuJouken")))	'検索条件[1:年月日/2:月度]
	apstrSelGatsudo      = CStr(Trim(Request("hidSelDateGatsudo")))	'月度[yyyy/mm]
	apstrSelDateFrom     = CStr(Trim(Request("hidSelDateFrom")))	'年月日From[yyyy/mm/dd]
	apstrSelDateTo       = CStr(Trim(Request("hidSelDateTo")))		'年月日To[yyyy/mm/dd]
	apstrKensakuTenpoIdx = CStr(Trim(Request("hidselTenpo")))		'検索店舗INDEX
	apstrSelBushoCode    = CStr(Trim(Request("hidselBusho")))		'部署CD
	If apstrSelBushoCode <> "" Then
		apstrSelBushoCode = CLng(Right(apstrSelBushoCode,4))
	End If
	apstrJugyouinKubun   = CStr(Trim(Request("hidJugyouinKubun")))	'従業員区分[1:社員/2:PA/3:全員]
	apstrShainCode       = CStr(Trim(Request("hidShainCode")))		'従業員CD
	apstrShinseiShukkinOKFlg = 0
	If apstrPhase <> P_CON_SHINSEI_NEW Then
		'明細画面の引継
		apstrDateFrom = CStr(Trim(Request("hidDateSpanFrom")))	'対象年月日範囲(From)
		apstrDateTo   = CStr(Trim(Request("hidDateSpanTo")))	'対象年月日範囲(To)
		'明細画面(各社員データ)の引継
		apstrShinseiDate    = CStr(Trim(Request("hidShinseiDate")))
		apstrShinseiShukkin = CStr(Trim(Request("hidShinseiShukkin")))
		apstrShinseiTaikin  = CStr(Trim(Request("hidShinseiTaikin")))
		apstrShinseiShainCd = CStr(Trim(Request("hidShinseiShain")))
		apstrShinseiKinmu   = CStr(Trim(Request("hidShinseiKinmu")))
		apstrShinseiTenpoCd = CStr(Trim(Request("hidShinseiTenpo")))
		apstrShinseiBushoCd = CStr(Trim(Request("hidShinseiBusho")))
		apstrShinseiShainNm = CStr(Trim(objBASP.Base64( Request("hidShinseiShainNm") , 5)))
		apstrShinseiComment = CStr(Trim(objBASP.Base64( Request("hidShinseiComment") , 5)))
		apstrShinseiShukkinOKFlg = CStr(Trim(Request("hidShinseiShukkinOKFlg")))
		If apstrShinseiTenpoCd = "0" Then
			'既存データが無い場合は、新規登録とみなす
			apstrPhase = P_CON_SHINSEI_NEW
		End If
		If apstrShinseiShukkin = "" Then
			apstrShinseiShukkin = "99:99"
		End If
	End If
	'入力した値の引継
	apstrSelShinseiDate    = CStr(Trim(Request("ShinseiDate")))		'日付[yyyy/mm/dd]
	apstrSelShinseiShukkin = CStr(Trim(Request("ShinseiShukkin")))	'出勤時間
	apstrSelShinseiTaikin  = CStr(Trim(Request("ShinseiTaikin")))	'退勤時間
	apstrSelShinseiShainCd = CStr(Trim(Request("ShinseiShain")))	'社員CD
	apstrSelShinseiKinmu   = CStr(Trim(Request("ShinseiKinmu")))	'勤務区分
	apstrSelShinseiShubetu = CStr(Trim(Request("ShinseiShubetu")))	'勤務種別[0:出勤 / 1:休暇]
	apstrSelShinseiTenpoCd = CStr(Trim(Request("ShinseiTenpo")))	'店舗CD
	apstrSelShinseiBushoCd = CStr(Trim(Request("ShinseiBusho")))	'部署CD
	apstrSelShinseiComment = CStr(Trim(objBASP.Base64( Request("ShinseiComment") , 5)))'コメント
	apstrSelShinseiShukkinOKFlg = 0									'出勤OKﾌﾗｸﾞ
	Set objBASP = Nothing


	Select Case apstrPhase
		Case P_CON_SHINSEI_NEW, P_CON_SHINSEI_UPDATE
			'データ取得
			If Not afMain_ShiftShinsei() Then Exit Sub

		Case P_CON_SHINSEI_CHECK
		'入力チェック
            '表示用社員CDから社員CDを取得
            If Not cfGetNaibuShainCD(aplngLogonKigyoCd, apstrSelShinseiShainCd, apstrNaibuShainCD) Then Exit Sub
			If Not afTourokuCheck_StartTime() Then Exit Sub
			If Not afTourokuCheck_Jufuku() Then Exit Sub
			If Not afTourokuCheck_KinmuKubun() Then Exit Sub
			If Not afTourokuCheck_TenpoBusho() Then Exit Sub

		Case P_CON_SHINSEI_TOUROKU, P_CON_SHINSEI_KOUSHIN, P_CON_SHINSEI_SAKUJO
		'登録処理・更新処理・削除処理
            '表示用社員CDから社員CDを取得
            If Not cfGetNaibuShainCD(aplngLogonKigyoCd, apstrSelShinseiShainCd, apstrNaibuShainCD) Then Exit Sub
			'データ更新処理全般
			If Not afDataMain_ShiftShinsei() Then Exit Sub

	End Select



End Sub
%>

<%
Function afMain_ShiftShinsei()
'************************************************************************
'*  関数名　　　: Function afMain_ShiftShinsei()
'*  機能概要　　: シフト変更申請設定部データ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************

	afMain_ShiftShinsei = False

	If apstrPhase = P_CON_SHINSEI_NEW Then
	'新規作成

		'店舗CDを取得
		If apstrKensakuTenpoIdx <> "0" Then
			If Not afGetTenpoCd(aplngLogonKigyoCd, apstrKensakuTenpoIdx, apstrKensakuTenpoCD) Then Exit Function
		End If

		'対象年月日範囲を取得
		If apstrDateFrom = "" Or apstrDateTo = "" Then
			If apstrKensakuJouken = "1" Then
			'年月日
				apstrDateFrom = apstrSelDateFrom
				apstrDateTo   = apstrSelDateTo
			Else
			'月度
				If Not afSetDateSpan(aplngLogonKigyoCd, apstrSelGatsudo, apstrDateFrom, apstrDateTo) Then Exit Function
			End If
		End If

		'日付リストを取得
		If Not afGetShinseiDateList() Then Exit Function
		'従業員データを取得
		If Not afGetShinseiShainList() Then Exit Function

		'店舗CD・部署CDのデフォルト値を設定
		apstrShinseiTenpoCd = apstrKensakuTenpoCD
		apstrShinseiBushoCd = apstrSelBushoCode
	End If

	'基点日取得
	If Not afGetKitenbi() Then Exit Function
    
	afMain_ShiftShinsei = True

End Function
%>

<%
Function afDataMain_ShiftShinsei()
'************************************************************************
'*  関数名　　　: Function afDataMain_ShiftShinsei()
'*  機能概要　　: シフト変更申請設定部データ更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************

	afDataMain_ShiftShinsei = False


	'応援元店舗・部署を取得
	If Not afGetShozokuTenpoCdBushoCd(aplngLogonKigyoCd, apstrNaibuShainCD, apstrSelShinseiDate, apstrShinseiMotoTenpo, apstrShinseiMotoBusho) Then Exit Function

	If apstrSelShinseiTenpoCd = "0" Then
		'所属店舗CDをセット
		apstrSelShinseiTenpoCd = apstrShinseiMotoTenpo
	End If
	If apstrSelShinseiBushoCd = "0" Then
		'所属部署CDをセット
		apstrSelShinseiBushoCd = apstrShinseiMotoBusho
	End If

	'オマカセの場合
	If apstrSelShinseiKinmu = "a" Then
		'シフト開始時間を取得
		'※働く店舗でマスタを取得する
		If Not afGetShiftMasterStartEndTime(aplngLogonKigyoCd, apstrSelShinseiTenpoCd) Then Exit Function
		'勤務区分・種別・出勤時間・退勤時間を再セット
		apstrSelShinseiKinmu   = 0
		apstrSelShinseiShubetu = 0
		apstrSelShinseiShukkin = apstrShiftStartTime
		apstrSelShinseiTaikin  = apstrShiftEndTime
		apstrSelShinseiShukkinOKFlg = 1
	End If


	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans

	Select Case apstrPhase
		Case P_CON_SHINSEI_TOUROKU
		'登録処理
			If Not afInsert_ShiftShinsei() Then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				Exit Function
			End If
			If Not afUpdateComment_ShiftShinsei() Then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				Exit Function
			End If
			apintErrCd = P_CON_ERR_TOUROKU

		Case P_CON_SHINSEI_KOUSHIN
		'更新処理
			If apstrSelShinseiShukkinOKFlg <> "1" Then
			'勤務区分がオマカセ以外
				If Not afUpdate_ShiftShinsei() Then
					'ﾛｰﾙﾊﾞｯｸ
					objConn.RollbackTrans
					Exit Function
				End If
				If Not afUpdateComment_ShiftShinsei() Then
					'ﾛｰﾙﾊﾞｯｸ
					objConn.RollbackTrans
					Exit Function
				End If
			Else
			'勤務区分がオマカセ
			'⇒全件削除して新規登録
				If Not afInsert_ShiftShinsei() Then
					'ﾛｰﾙﾊﾞｯｸ
					objConn.RollbackTrans
					Exit Function
				End If
				If Not afUpdateComment_ShiftShinsei() Then
					'ﾛｰﾙﾊﾞｯｸ
					objConn.RollbackTrans
					Exit Function
				End If
			End If
			apintErrCd = P_CON_ERR_KOUSHIN

		Case P_CON_SHINSEI_SAKUJO
		'削除処理
			If Not afDelete_ShiftShinsei() Then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				Exit Function
			End If
			apintErrCd = P_CON_ERR_SAKUJO

	End Select

	'ｺﾐｯﾄ
	objConn.CommitTrans


	afDataMain_ShiftShinsei = True

End Function
%>

<%
Function afGetShinseiDateList()
'************************************************************************
'*  関数名　　　: Function afGetShinseiDateList()
'*  機能概要　　: 日付リストデータ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetShinseiDateList = False

	xSql = ""
	xSql = xSql & "SELECT 年月日 "
	xSql = xSql & "     , RIGHT(年月日,5) + '(' + LEFT(DATENAME(weekday, 年月日),1) + ')' AS 表示年月日 "
	xSql = xSql & "  FROM Z_年月日 "
	xSql = xSql & " WHERE 年月日 BETWEEN '" & apstrDateFrom & "' AND '" & apstrDateTo & "' "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngShinseiDateCnt, apstrShinseiDateData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetShinseiDateList(shift_shinsei.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
	End Select


	afGetShinseiDateList = True

End Function
%>

<%
Function afGetShiftMasterStartEndTime(vKigyoCode, vTenpoCode)
'************************************************************************
'*  関数名　　　: Function afGetShiftMasterStartEndTime()
'*  機能概要　　: シフト開始時間・終了時間データ取得処理
'*  引数　　　　: vKigyoCode : 企業CD
'*  　　　　　　: vTenpoCode : 店舗CD
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetShiftMasterStartEndTime = False


	xSql = ""
	xSql = xSql & " SELECT 開始時間 "
	xSql = xSql & "      , 終了時間 "
	xSql = xSql & "   FROM VM_店舗別勤怠設定 "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "    AND 店舗CD = " & vTenpoCode
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetShiftMasterStartEndTime(shift_shinsei.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_M_KINTAI
			Exit Function
	End Select
	'データセット
	apstrShiftStartTime = xData(0,0)
	apstrShiftEndTime = xData(1,0)


	afGetShiftMasterStartEndTime = True

End Function
%>

<%
Function afTourokuCheck_StartTime()
'************************************************************************
'*  関数名　　　: Function afTourokuCheck_StartTime()
'*  機能概要　　: ｼﾌﾄ開始時間またぎチェック
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx

	afTourokuCheck_StartTime = False
	apintErrCd = P_CON_ERR_START_TIME


	'応援元店舗・部署を取得
	If Not afGetShozokuTenpoCdBushoCd(aplngLogonKigyoCd, apstrNaibuShainCD, apstrSelShinseiDate, apstrShinseiMotoTenpo, apstrShinseiMotoBusho) Then Exit Function

	If apstrSelShinseiTenpoCd = "0" Then
		'所属店舗CDをセット
		apstrSelShinseiTenpoCd = apstrShinseiMotoTenpo
	End If
	If apstrSelShinseiBushoCd = "0" Then
		'所属部署CDをセット
		apstrSelShinseiBushoCd = apstrShinseiMotoBusho
	End If

	If apstrSelShinseiShukkin <> "99:99" Then
	'出勤の場合
		'シフト開始時間を取得
		'※働く店舗でマスタを取得する
		If Not afGetShiftMasterStartEndTime(aplngLogonKigyoCd, apstrSelShinseiTenpoCd) Then Exit Function

		If apstrSelShinseiShukkin = apstrSelShinseiTaikin And apstrSelShinseiShukkin <> apstrShiftStartTime Then
			'開始時間=終了時間 AND 開始時間<>シフト開始時間 の場合、跨いでいる
			Exit Function
		End If
		If apstrSelShinseiShukkin <= apstrSelShinseiTaikin Then
			If apstrSelShinseiShukkin < apstrShiftStartTime And apstrShiftStartTime < apstrSelShinseiTaikin Then
				'ｼﾌﾄ開始時間を跨いでいる
				Exit Function
			End If
		Else
			If ( apstrSelShinseiShukkin < apstrShiftStartTime And apstrShiftStartTime <= "24:00" ) _
			   Or _
			   ( "00:00" <= apstrShiftStartTime And apstrShiftStartTime < apstrSelShinseiTaikin ) Then
				'ｼﾌﾄ開始時間を跨いでいる
				Exit Function
			End If
		End If
	End If


	apintErrCd = 0
	afTourokuCheck_StartTime = True

End Function
%>

<%
Function afTourokuCheck_Jufuku()
'************************************************************************
'*  関数名　　　: Function afTourokuCheck_Jufuku()
'*  機能概要　　: E_ｼﾌﾄ申請Fの重複チェック
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*  　　　　    : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount
Dim xData()
Dim xIdx
Dim xShukkin
Dim xTaikin
Dim xDataShukkin
Dim xDataTaikin

	afTourokuCheck_Jufuku = False
	apintErrCd = P_CON_ERR_JUFUKU


	If apstrSelShinseiShukkin <> "99:99" Then
	'出勤の場合
		xSql = ""
		xSql = xSql & " SELECT 出勤時間 "
		xSql = xSql & "      , 退勤時間 "
		xSql = xSql & "      , 氏名 "
		xSql = xSql & "   FROM E_ｼﾌﾄ申請F "
		xSql = xSql & "   LEFT JOIN M_社員 "
		xSql = xSql & "     ON E_ｼﾌﾄ申請F.企業CD = M_社員.企業CD "
		xSql = xSql & "    AND E_ｼﾌﾄ申請F.社員CD = M_社員.社員CD "
		xSql = xSql & "  WHERE E_ｼﾌﾄ申請F.企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "    AND E_ｼﾌﾄ申請F.社員CD = " & apstrNaibuShainCD
		xSql = xSql & "    AND E_ｼﾌﾄ申請F.年月日 = '" & apstrSelShinseiDate & "' "
		If CStr(Trim(Request("hidPhase"))) = P_CON_SHINSEI_UPDATE Then
			'更新処理の場合は、更新前のデータ以外を取得する
			xSql = xSql & " AND 出勤時間 <> '" & apstrShinseiShukkin & "' "
		End If
		If apstrShinseiShukkinOKFlg = "1" Then
			'更新前の勤務区分がオマカセ
			xSql = xSql & " AND E_ｼﾌﾄ申請F.出勤OKﾌﾗｸﾞ = 0 "
		End If
		'SQL実行
		Select Case cfMkArraySearchData(xSql, aplngShinseiRegisterdCount, xData, False)
			Case SQL_NG
				Call csOutputLogTxt(Err.Number, "afTourokuCheck_Jufuku(shift_shinsei.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
			Case SQL_DATA_NONE
			'データ無し時は重複無し

			Case SQL_SUCCESS
			'データ有り時は重複チェック
				'エラー時に表示させるメッセージを作成
				apstrShinseiJufukuErrText = ""
				For xIdx = 0 To Ubound(xData,2)
					If xIdx <> 0 Then
						apstrShinseiJufukuErrText = apstrShinseiJufukuErrText & "\n"
					End If
					apstrShinseiJufukuErrText = apstrShinseiJufukuErrText & xData(0,xIdx) & "～" & xData(1,xIdx)
				Next
				'エラー時に表示させるメッセージを作成②
				apstrShinseiRegisterdData = ""
				apstrShinseiRegisterdData = apstrShinseiRegisterdData & Right(apstrSelShinseiDate,5)
				apstrShinseiRegisterdData = apstrShinseiRegisterdData & "("
				apstrShinseiRegisterdData = apstrShinseiRegisterdData & WeekDayName(WeekDay(apstrSelShinseiDate),True)
				apstrShinseiRegisterdData = apstrShinseiRegisterdData & ")"
				apstrShinseiRegisterdData = apstrShinseiRegisterdData & " ("
				apstrShinseiRegisterdData = apstrShinseiRegisterdData & apstrNaibuShainCD
				apstrShinseiRegisterdData = apstrShinseiRegisterdData & ")"
				apstrShinseiRegisterdData = apstrShinseiRegisterdData & xData(2, 0)

				'エラーチェック処理
				'  入力された時間をチェック用に編集
				xShukkin = apstrSelShinseiShukkin
				xTaikin  = apstrSelShinseiTaikin
				If "00:00" <= xShukkin And xShukkin < apstrShiftStartTime Then
					xShukkin = CStr(CLng(Left(xShukkin,2)) + 24) & Right(xShukkin,3)
				End If
				If "00:00" <= xTaikin And xTaikin <= apstrShiftStartTime Then
					xTaikin  = CStr(CLng(Left(xTaikin,2)) + 24) & Right(xTaikin,3)
				End If
				
				For xIdx = 0 To Ubound(xData,2)
					'時間をチェック用に編集
					xDataShukkin = xData(0,xIdx)
					xDataTaikin  = xData(1,xIdx)
					If "00:00" <= xDataShukkin And xDataShukkin < apstrShiftStartTime Then
						xDataShukkin = CStr(CLng(Left(xDataShukkin,2)) + 24) & Right(xDataShukkin,3)
					End If
					If "00:00" <= xDataTaikin And xDataTaikin <= apstrShiftStartTime Then
						xDataTaikin  = CStr(CLng(Left(xDataTaikin,2)) + 24) & Right(xDataTaikin,3)
					End If

					'①24時間チェック
					'  東麓済みデータがあり、[入力出勤] = [入力退勤]　はエラー
					If xShukkin = xTaikin Then
						Exit Function
					End If
					'②出勤時間 <= [入力出勤] < 退勤時間　はエラー
					If xDataShukkin <= xShukkin And xShukkin < xDataTaikin Then
						Exit Function
					End If
					'③出勤時間 < [入力退勤] <= 退勤時間　はエラー
					If xDataShukkin < xTaikin And xTaikin <= xDataTaikin Then
						Exit Function
					End If
					'④[入力出勤] <= 出勤時間 AND 退勤時間 <= [入力退勤]　はエラー
					If xShukkin <= xDataShukkin And xDataTaikin <= xTaikin Then
						Exit Function
					End If
				Next
		End Select
	End If


	apintErrCd = 0
	afTourokuCheck_Jufuku = True

End Function
%>

<%
Function afTourokuCheck_KinmuKubun()
'************************************************************************
'*  関数名　　　: Function afTourokuCheck_KinmuKubun()
'*  機能概要　　: E_ｼﾌﾄ申請Fの勤務区分チェック
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount
Dim xData()
Dim xIdx

	afTourokuCheck_KinmuKubun = False
	apintErrCd = P_CON_ERR_KINMU_KUBUN


	xSql = ""
	xSql = xSql & " SELECT E_ｼﾌﾄ申請F.勤務区分 "
	xSql = xSql & "      , VM_勤怠基本勤務区分設定.種別 "
	xSql = xSql & "   FROM E_ｼﾌﾄ申請F "
	xSql = xSql & "   LEFT JOIN M_社員 "
	xSql = xSql & "     ON M_社員.企業CD = E_ｼﾌﾄ申請F.企業CD "
	xSql = xSql & "    AND M_社員.社員CD = E_ｼﾌﾄ申請F.社員CD "
	xSql = xSql & "   LEFT JOIN VM_勤怠基本勤務区分設定 "
	xSql = xSql & "     ON VM_勤怠基本勤務区分設定.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND VM_勤怠基本勤務区分設定.店舗CD = CASE WHEN M_社員.新店舗開始日 <= E_ｼﾌﾄ申請F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	xSql = xSql & "    AND VM_勤怠基本勤務区分設定.区分 = E_ｼﾌﾄ申請F.勤務区分 "
	xSql = xSql & "  WHERE E_ｼﾌﾄ申請F.企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND E_ｼﾌﾄ申請F.社員CD = " & apstrNaibuShainCD
	xSql = xSql & "    AND E_ｼﾌﾄ申請F.年月日 = '" & apstrSelShinseiDate & "' "
	If CStr(Trim(Request("hidPhase"))) = P_CON_SHINSEI_UPDATE Then
		'更新処理の場合は、更新前のデータ以外を取得する
		xSql = xSql & " AND 出勤時間 <> '" & apstrShinseiShukkin & "' "
	End If
	If apstrShinseiShukkinOKFlg = "1" Then
		'更新前の勤務区分がオマカセ
		xSql = xSql & " AND E_ｼﾌﾄ申請F.出勤OKﾌﾗｸﾞ = 0 "
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngShinseiRegisterdCount, xData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afTourokuCheck_KinmuKubun(shift_shinsei.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'データ無し時は単一レコード

		Case SQL_SUCCESS
		'データ有り時は複数存在
			'◆１．種別が混在していないか
			For xIdx = 0 To Ubound(xData,2)
				If CStr(apstrSelShinseiShubetu) <> CStr(xData(1,xIdx)) Then
					If CStr(xData(1,xIdx)) = "1" Then
					'『休暇』データが存在するため、『出勤』データ不可
						apintErrCd = P_CON_ERR_KINMU_REST
					Else
					'『出勤』データが存在するため、『休暇』データ不可
						apintErrCd = P_CON_ERR_KINMU_SHUKKIN
					End If
					Exit Function
				End If
			Next

			'◆２．区分が混在していないか
			For xIdx = 0 To Ubound(xData,2)
				If CStr(apstrSelShinseiKinmu) <> CStr(xData(0,xIdx)) Then
					apintErrCd = P_CON_ERR_KINMU_KUBUN
					Exit Function
				End If
			Next
	End Select


	apintErrCd = 0
	afTourokuCheck_KinmuKubun = True

End Function
%>

<%
Function afTourokuCheck_TenpoBusho()
'************************************************************************
'*  関数名　　　: Function afTourokuCheck_TenpoBusho()
'*  機能概要　　: M_店舗部署の紐付けチェック(FC考慮の勤怠基本.部署管理単位が店舗単位の場合のみ)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*              : Rev 15.9.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode
Dim xintFlagManageBusho

	afTourokuCheck_TenpoBusho = False
    apintErrCd = P_CON_ERR_TENPO_BUSHO_NONE

    If ((apstrSelShinseiTenpoCd <> "0") OR (Trim(Session("wk_ComType")) = CON_TENPO)) Then
        '店舗ごとの設定を見るのは1店舗が選択されたときのみ
        xSql = ""
	    xSql = "SELECT"
	    xSql = xSql & " [部署管理単位]"
	    xSql = xSql & " FROM [VM_店舗別勤怠設定] WITH (NOLOCK)"
        xSql = xSql & " INNER JOIN ("
        xSql = xSql & cfGetSelectedTenpoSubQuery(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrSelShinseiDate, aplngLogonKigyoCd, "0")
        xSql = xSql & " ) AS [WK_店舗]"
        xSql = xSql & " ON [VM_店舗別勤怠設定].[企業CD] = [WK_店舗].[企業CD]"
        xSql = xSql & " AND [VM_店舗別勤怠設定].[店舗CD] = [WK_店舗].[店舗CD]"
	    xSql = xSql & " WHERE"
	    xSql = xSql & "  [WK_店舗].[店舗CD] = " & apstrSelShinseiTenpoCd	'店舗CD, Numeric(4)

        'SQL実行
        xResultCode = cfGetSearchData(xSql, xintFlagManageBusho, False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
		Case Else
			Call csOutputLogTxt(Err.Number, "afGetSelectList_Busho(shift_list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
        End Select
    Else
        xintFlagManageBusho = 0
    End If

    '部署管理単位=1のときのみチェック開始
    If CLng(xintFlagManageBusho) = 1 Then
	    xSql = ""
	    xSql = xSql & " SELECT M_店舗部署設定.企業CD "
        xSql = xSql & " FROM M_店舗部署設定 "
        xSql = xSql & " WHERE 企業CD = " & aplngLogonKigyoCd
        xSql = xSql & "   AND 店舗CD = " & apstrSelShinseiTenpoCd
        xSql = xSql & "   AND 部署CD = " & apstrSelShinseiBushoCd
    Else

    End If
    
	'SQL実行
	xResultCode = cfGetSearchData(xSql, xCnt, False)
    Select Case xResultCode
    Case SQL_SUCCESS
	Case Else
		Call csOutputLogTxt(Err.Number, "afGetSelectList_Busho(shift_list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_TENPO_BUSHO_NONE
		Exit Function
    End Select

	apintErrCd = 0
	afTourokuCheck_TenpoBusho = True

End Function
%>

<%
Function afInsert_ShiftShinsei()
'************************************************************************
'*  関数名　　　: Function afInsert_ShiftShinsei()
'*  機能概要　　: E_ｼﾌﾄ申請Fの登録処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 『休暇』の場合は、上書き登録があるため、DELETE AND INSERT で処理する
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              　: Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount

On Error Resume Next

	afInsert_ShiftShinsei = False


	'削除処理
	xSql = ""
	xSql = xSql & " DELETE FROM E_ｼﾌﾄ申請F "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND 社員CD = " & apstrNaibuShainCD
	xSql = xSql & "    AND 年月日 = '" & apstrSelShinseiDate & "' "
	If apstrSelShinseiShukkinOKFlg <> "1" Then
	'勤務区分がオマカセ以外
		xSql = xSql & " AND 出勤時間 = '" & apstrSelShinseiShukkin & "' "
	End If
	'**** 実行 ****
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afInsert_ShiftShinsei(shift_shinsei.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	'登録処理
	xSql = ""
	xSql = xSql & " INSERT INTO E_ｼﾌﾄ申請F "
	xSql = xSql & "      ( 企業CD"
	xSql = xSql & "      , 社員CD "
	xSql = xSql & "      , 年月日 "
	xSql = xSql & "      , 店舗CD "
	xSql = xSql & "      , 部署CD "
	xSql = xSql & "      , 勤務区分 "
	xSql = xSql & "      , 出勤時間 "
	xSql = xSql & "      , 退勤時間 "
	xSql = xSql & "      , 理由 "
	xSql = xSql & "      , 応援元店舗CD "
	xSql = xSql & "      , 応援元部署CD "
	xSql = xSql & "      , 出勤OKﾌﾗｸﾞ "
	xSql = xSql & "      , ﾕｰｻﾞID "
	xSql = xSql & "      , 更新日付 "
	xSql = xSql & "      ) VALUES ( "
	xSql = xSql & "        " & aplngLogonKigyoCd

	xSql = xSql & "      , " & apstrNaibuShainCD
	xSql = xSql & "      , '" & apstrSelShinseiDate & "' "
	xSql = xSql & "      , "  & apstrSelShinseiTenpoCd
	xSql = xSql & "      , "  & apstrSelShinseiBushoCd
	xSql = xSql & "      , "  & apstrSelShinseiKinmu
	xSql = xSql & "      , '" & apstrSelShinseiShukkin & "' "
	xSql = xSql & "      , '" & apstrSelShinseiTaikin & "' "
	xSql = xSql & "      , '" & apstrSelShinseiComment & "' "
	xSql = xSql & "      , "  & apstrShinseiMotoTenpo
	xSql = xSql & "      , "  & apstrShinseiMotoBusho
	xSql = xSql & "      , "  & apstrSelShinseiShukkinOKFlg
	xSql = xSql & "      , '" & apstrLogonUserId & "' "
	xSql = xSql & "      , '" & cfSetDatetime() & "' "
	xSql = xSql & "      ) "
	'**** 実行 ****
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afInsert_ShiftShinsei(shift_shinsei.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If


	afInsert_ShiftShinsei = True

End Function
%>

<%
Function afUpdate_ShiftShinsei()
'************************************************************************
'*  関数名　　　: Function afUpdate_ShiftShinsei()
'*  機能概要　　: E_ｼﾌﾄ申請Fの更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount

On Error Resume Next

	afUpdate_ShiftShinsei = False


	'更新処理
	xSql = ""
	xSql = xSql & " UPDATE E_ｼﾌﾄ申請F "
	xSql = xSql & "    SET 店舗CD = " & apstrSelShinseiTenpoCd
	xSql = xSql & "      , 部署CD = " & apstrSelShinseiBushoCd
	xSql = xSql & "      , 勤務区分 = " & apstrSelShinseiKinmu
	xSql = xSql & "      , 出勤時間 = '" & apstrSelShinseiShukkin & "' "
	xSql = xSql & "      , 退勤時間 = '" & apstrSelShinseiTaikin & "' "
	xSql = xSql & "      , 理由 = '" & apstrSelShinseiComment & "' "
	xSql = xSql & "      , 応援元店舗CD = " & apstrShinseiMotoTenpo
	xSql = xSql & "      , 応援元部署CD = " & apstrShinseiMotoBusho
	xSql = xSql & "      , 出勤OKﾌﾗｸﾞ = " & apstrSelShinseiShukkinOKFlg
	xSql = xSql & "      , ﾕｰｻﾞID = '" & apstrLogonUserId & "' "
	xSql = xSql & "      , 更新日付 = '" & cfSetDatetime() & "' "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND 社員CD = " & apstrNaibuShainCD
	xSql = xSql & "    AND 年月日 = '" & apstrShinseiDate & "' "
	If apstrShinseiShukkinOKFlg <> "1" Then
		xSql = xSql & " AND 出勤時間 = '" & apstrShinseiShukkin & "' "
	Else
		'更新前の勤務区分がオマカセ
		xSql = xSql & " AND 出勤OKﾌﾗｸﾞ = 1 "
	End If
	'**** 実行 ****
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afUpdate_ShiftShinsei(shift_shinsei.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If


	afUpdate_ShiftShinsei = True

End Function
%>

<%
Function afUpdateComment_ShiftShinsei()
'************************************************************************
'*  関数名　　　: Function afUpdateComment_ShiftShinsei()
'*  機能概要　　: E_ｼﾌﾄ申請F.理由,勤務区分の更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount
Dim xMotoTenpoCd
Dim xMotoBushoCd

On Error Resume Next

	afUpdateComment_ShiftShinsei = False

	xSql = ""
	xSql = xSql & " UPDATE E_ｼﾌﾄ申請F "
	xSql = xSql & "    SET 理由 = '" & apstrSelShinseiComment & "' "
	xSql = xSql & "      , 勤務区分 = " & apstrSelShinseiKinmu
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND 社員CD = " & apstrNaibuShainCD
	xSql = xSql & "    AND 年月日 = '" & apstrSelShinseiDate & "' "
	'**** 実行 ****
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afUpdateComment_ShiftShinsei(shift_shinsei.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	afUpdateComment_ShiftShinsei = True

End Function
%>

<%
Function afDelete_ShiftShinsei()
'************************************************************************
'*  関数名　　　: Function afDelete_ShiftShinsei()
'*  機能概要　　: E_ｼﾌﾄ申請Fの削除処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount

On Error Resume Next

	afDelete_ShiftShinsei = False


	xSql = ""
	xSql = xSql & " DELETE FROM E_ｼﾌﾄ申請F "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND 社員CD = " & apstrNaibuShainCD
	xSql = xSql & "    AND 年月日 = '" & apstrShinseiDate & "' "
	If apstrShinseiShukkinOKFlg <> "1" Then
		xSql = xSql & " AND 出勤時間 = '" & apstrShinseiShukkin & "' "
	Else
		'更新前の勤務区分がオマカセ
		xSql = xSql & " AND 出勤OKﾌﾗｸﾞ = 1 "
	End If
	'**** 実行 ****
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afDelete_ShiftShinsei(shift_shinsei.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If


	afDelete_ShiftShinsei = True

End Function
%>

<%
Sub asMakeHtml_ShiftShinsei()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_ShiftShinsei()
'*  機能概要　　: シフト変更申請設定画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
%>
<form name="frmShinsei" onsubmit="return false;">

	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">シフト変更申請設定</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>

	<br>

	<div id="divShinseiMeisai">
<%	If apintErrCd <> 0 Then
	'エラー画面表示
		Call asMakeErrorHtml()
	Else
	'明細画面表示
		Call asMakeHtml_ShiftShinsei_Meisai()
	End If%>
	</div>

</form>

<%
End Sub
%>

<%
Sub asMakeHtml_ShiftShinsei_Meisai()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_ShiftShinsei_Meisai()
'*  機能概要　　: シフト変更申請設定画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 15.9.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xIdx
Dim xDefaultKinmu
%>
	<div class="left" style="width:95%; margin-bottom:5px;">
		<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgSubReset" class="img_button img_right" alt="入力リセット">
	</div>

	<table class="tbl_border" width="95%">
		<tr>
			<td class="cell_header cell_center" width="30%">日付</td>
			<td class="cell_header cell_center" width="35%">出勤時間</td>
			<td class="cell_header cell_center" width="35%">退勤時間</td>
		</tr>
		<tr>
			<td class="cell_field cell_center">
<%		If apstrPhase = P_CON_SHINSEI_NEW And apstrShinseiDate = "" Then %>
				<select name="selShinseiDate" id="idSelShinseiDate" class="sel_100per">
					<%Call csMakeList(apstrShinseiDateData,0,1,"",False,aplngShinseiDateCnt)%>
				</select>
<%		Else%>
				<label><%= Right(apstrShinseiDate,5) %>(<%= WeekDayName(WeekDay(apstrShinseiDate),True) %>)</label>
				<input type="hidden" id="idSelShinseiDate" value="<%= apstrShinseiDate %>">
<%		End If%>
			</td>
			<td class="cell_field cell_center">
				<select id="idSelShinseiShukkinHour" class="selNum3">
					<option value="99" <%If Left(apstrShinseiShukkin,2) = "99" Then Response.Write "selected"%>></option>
<%				For xIdx = 0 To 23%>
					<option value="<%= Right("0" & xIdx, 2) %>"
					 <%If Left(apstrShinseiShukkin,2) = Right("0" & xIdx, 2) Then Response.Write "selected"%>><%= Right("0" & xIdx, 2) %></option>
<%				Next%>
				</select>
				<label>：</label>
				<select id="idSelShinseiShukkinMinute" class="selNum3">
					<option value="99" <%If Right(apstrShinseiShukkin,2) = "99" Then Response.Write "selected"%>></option>
					<option value="00" <%If Right(apstrShinseiShukkin,2) = "00" Then Response.Write "selected"%>>00</option>
					<option value="15" <%If Right(apstrShinseiShukkin,2) = "15" Then Response.Write "selected"%>>15</option>
					<option value="30" <%If Right(apstrShinseiShukkin,2) = "30" Then Response.Write "selected"%>>30</option>
					<option value="45" <%If Right(apstrShinseiShukkin,2) = "45" Then Response.Write "selected"%>>45</option>
				</select>
			</td>
			<td class="cell_field cell_center">
				<select id="idSelShinseiTaikinHour" class="selNum3">
					<option value="99" <%If Left(apstrShinseiTaikin,2) = "99" Then Response.Write "selected"%>></option>
<%				For xIdx = 0 To 23%>
					<option value="<%= Right("0" & xIdx, 2) %>"
					 <%If Left(apstrShinseiTaikin,2) = Right("0" & xIdx, 2) Then Response.Write "selected"%>><%= Right("0" & xIdx, 2) %></option>
<%				Next%>
				</select>
				<label>：</label>
				<select id="idSelShinseiTaikinMinute" class="selNum3">
					<option value="99" <%If Right(apstrShinseiTaikin,2) = "99" Then Response.Write "selected"%>></option>
					<option value="00" <%If Right(apstrShinseiTaikin,2) = "00" Then Response.Write "selected"%>>00</option>
					<option value="15" <%If Right(apstrShinseiTaikin,2) = "15" Then Response.Write "selected"%>>15</option>
					<option value="30" <%If Right(apstrShinseiTaikin,2) = "30" Then Response.Write "selected"%>>30</option>
					<option value="45" <%If Right(apstrShinseiTaikin,2) = "45" Then Response.Write "selected"%>>45</option>
				</select>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" colspan="2">従業員名</td>
			<td class="cell_header cell_center">勤務区分</td>
		</tr>
		<tr>
			<td class="cell_field" colspan="2">
<%		If apstrPhase = P_CON_SHINSEI_NEW And apstrShinseiShainCd = "" Then %>
				<select name="selShinseiShain" id="idSelShinseiShain" class="sel_100per">
					<%Call csMakeList(apstrShinseiShainData,0,1,apstrShainCode,False,aplngShinseiShainCnt)%>
				</select>
<%		Else%>
				<label>（<%= apstrShinseiShainCd %>）<%= apstrShinseiShainNm %></label>
				<input type="hidden" id="idSelShinseiShain" value="<%= apstrShinseiShainCd %>">
<%		End If%>
			</td>
			<td class="cell_field">
				<select name="selShinseiKinmu" id="idSelShinseiKinmu" class="sel_100per"></select>
<%		xDefaultKinmu = apstrShinseiKinmu
		If apstrShinseiShukkinOKFlg = "1" Then
			xDefaultKinmu = "99"
		End If%>
				<input type="hidden" id="idhidShinseiKinmuDefault" value="<%= xDefaultKinmu %>"><%'初期値%>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" colspan="3">店舗名</td>
		</tr>
		<tr>
			<td class="cell_field" colspan="3">
				<select id="idSelShinseiTenpo" class="sel_100per"></select>
				<input type="hidden" id="idhidShinseiTenpoDefault" value="<%= apstrShinseiTenpoCd %>"><%'初期値%>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" colspan="3">部署名</td>
		</tr>
		<tr>
			<td class="cell_field" colspan="3">
				<select id="idSelShinseiBusho" class="sel_100per"></select>
				<input type="hidden" id="idhidShinseiBushoDefault" value="<%= apstrShinseiBushoCd %>"><%'初期値%>
			</td>
		</tr>
<%		If apstrShinseiType <> "1" Then%>
		<tr>
			<td class="cell_header cell_center" colspan="3">コメント</td>
		</tr>
		<tr>
			<td class="cell_field" colspan="3">
				<input type="text" class="txt_100per" maxlength="100" id="idSelShinseiComment" value="<%= apstrShinseiComment %>">
			</td>
		</tr>
<%		End If%>

	</table>

	<%'ボタン%>
	<div style="width:95%; margin-top:10px; margin-bottom:5px;">
		<img src="<%= G_CON_IMG_BTN_SUB_SAVE %>" alt="保存" id="imgSubSave" class="img_right img_button">
<%		If apstrPhase = P_CON_SHINSEI_UPDATE Then %>
		<img src="<%= G_CON_IMG_BTN_SUB_DELETE %>" alt="削除" id="imgSubDelete" class="img_right img_button">
<%		End If%>
	</div>

	<%'入力チェックAjax用%>
	<div id="divShiftShinsei_Check"></div>

	<%'応援可否フラグ%>
	<input type="hidden" id="idhidShinseiOuenEnabled">
	<%'引継項目%>
	<input type="hidden" id="idhidShinseiDate"    value="<%= apstrShinseiDate %>">
	<input type="hidden" id="idhidShinseiShukkin" value="<%= apstrShinseiShukkin %>">
	<input type="hidden" id="idhidShinseiShain"   value="<%= apstrShinseiShainCd %>">
	<input type="hidden" id="idhidPhase" value="<%= apstrPhase %>">
	<input type="hidden" id="idhidShinseiShukkinOKFlg" value="<%= apstrShinseiShukkinOKFlg %>">
<%
Call asMakeHtml_WaitSecond()
%>

<%
End Sub
%>