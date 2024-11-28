<%@ Language=VBScript %>
<% Option Explicit %>
<!-- koushin.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tff130/const.asp"-->
<%
'************************************************************************
'*  ファイル名　　: koushin.asp
'*  機能概要　　　: 更新処理
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>

<%
Response.Charset = "Shift_JIS"

'引継キー項目
Dim apstrhidKigyoCode	'引継企業CD
Dim apstrhidTenpoCode	'引継店舗CD
Dim apstrhidDenpyoNum	'引継伝票番号
Dim apstrhidKounyuDate	'引継購入日
'引継ヘッダ項目
Dim apstrhidKounyuName	'引継購入先名
Dim apstrhidKakuteiFlg	'引継確定フラグ
Dim apstrhidJigyosha	'引継事業者情報
'引継明細項目
Dim apstrhidKamokuCsv	'引継科目名(CSV形式)
Dim apstrhidItemCsv		'引継品目(CSV形式)
Dim apstrhidAmountCsv	'引継数量(CSV形式)
Dim apstrhidKingakuCsv	'引継金額(CSV形式)
Dim apstrhidDeleteCsv	'引継削除フラグ(CSV形式)
Dim apstrhidTaxRateCsv	'引継消費税率(CSV形式)

Dim apstrLastShimeDate	'最終締日
Dim apblnhidBackFlag	'戻るボタンの表示フラグ


	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase

	If apintErrCd <> 0 Then
		'エラー画面表示
		If apintErrCd = P_CON_ERR_DATA_KOUSHIN Then
			Call asMakeErrorHtml()
		Else
			Call asMakeErrorHtmlForOnlyMessage()
		End If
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


	'ｴﾗｰｺｰﾄﾞの設定
	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	Set objBASP = Server.CreateObject("BASP21")
	'引継キー項目
	apstrhidKigyoCode  = CStr(Trim(Request("hidUpdKigyoCode")))		'引継企業CD
	apstrhidTenpoCode  = CStr(Trim(Request("hidUpdTenpoCode")))		'引継店舗CD
	apstrhidDenpyoNum  = CStr(Trim(Request("hidUpdDenpyoCode")))	'引継伝票番号
	apstrhidKounyuDate = CStr(Trim(Request("hidUpdKounyuDate")))	'引継購入日
	'引継ヘッダ項目
	apstrhidKounyuName = objBASP.Base64(Trim(CStr(Request("hidKounyuName"))), 5)	'引継購入先名
	apstrhidKakuteiFlg = CStr(Trim(Request("hidKakuteiFlg")))	'引継確定フラグ
	apstrhidJigyosha   = CStr(Trim(Request("hidJigyosha")))	'引継事業者情報
	'引継明細項目
	apstrhidKamokuCsv  = CStr(Trim(Request("hidKamoku")))	'引継科目名(CSV形式)
	apstrhidItemCsv    = objBASP.Base64(Trim(CStr(Request("hidItem"))), 5)			'引継品目(CSV形式)
	apstrhidAmountCsv  = CStr(Trim(Request("hidAmount")))	'引継数量(CSV形式)
	apstrhidKingakuCsv = CStr(Trim(Request("hidMoney")))	'引継金額(CSV形式)
	apstrhidDeleteCsv  = CStr(Trim(Request("hidDelFlg")))	'引継削除フラグ(CSV形式)
	apstrhidTaxRateCsv  = CStr(Trim(Request("hidTaxRate")))	'引継消費税率(CSV形式)
	'戻るボタン
	apblnhidBackFlag   = CBool(CStr(Trim(Request("hidBackFlag"))))
	Set objBASP = Nothing


	'店舗INDEXから店舗CDを取得
	If Not afGetTenpoCd(apstrhidKigyoCode, apstrhidTenpoCode, apstrhidTenpoCode) Then
		Exit Sub
	End If

	'最終締日を取得
	If Not afGetLastShimeDate(apstrhidKigyoCode, apstrhidTenpoCode, apstrLastShimeDate) Then
		Exit Sub
	End If
	'締日チェック
	If apstrhidKounyuDate <= apstrLastShimeDate Then
		apstrErrMsg = "小口現金締済です。【" & apstrLastShimeDate & "】以前の購入日での入力および修正はできません。"
		apintErrCd  = P_CON_ERR_SHIME_ZUMI
		Exit Sub
	End If

	'確定済チェック
	If Not afCheckKakuteiZumi() Then
		Exit Sub
	End If

	'更新処理
	If Not afTableKoushin() Then
		Exit Sub
	End If

	apintErrCd = P_CON_ERR_DATA_KOUSHIN

	'JavaScript関数
	Call asJavaScript_Koushin()


End Sub
%>


<%
Function afCheckKakuteiZumi()
'************************************************************************
'*  関数名　　: Function afCheckKakuteiZumi()
'*  機能概要　: 確認済みチェック処理
'*  引数　　　: 無し
'*  戻り値　　: True 成功 / False 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xKakuteiFlg

On Error Resume Next

	afCheckKakuteiZumi = False


	'----------------------------------------------
	'　伝票番号取得
	'----------------------------------------------
	If CStr(apstrhidDenpyoNum) <> "" Then
		'新規登録時
		xSql = ""
		xSql = xSql & "SELECT ISNULL(MAX(確定ﾌﾗｸﾞ), 0) "
		xSql = xSql & "  FROM F_小口現金出金F "
		xSql = xSql & " WHERE 企業CD   = "  & apstrhidKigyoCode
		xSql = xSql & "   AND 店舗CD   = "  & apstrhidTenpoCode
		xSql = xSql & "   AND 年月日   = '" & apstrhidKounyuDate & "'"
		xSql = xSql & "   AND 伝票番号 = "  & apstrhidDenpyoNum
		Select Case cfGetSearchData(xSql, xKakuteiFlg, False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(Err.Number,"afCheckKakuteiZumi(koushin.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
			Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
				xKakuteiFlg = 0
		End Select
		'判定
		If CStr(xKakuteiFlg) = "1" Then
			apintErrCd = P_CON_ERR_KAKUTEI_ZUMI
			Exit Function
		End If
	End If


	afCheckKakuteiZumi = True

End Function
%>

<%
Function afTableKoushin()
'************************************************************************
'*  関数名　　: Function afTableKoushin()
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: True 成功 / False 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xSql
Dim xIdx
Dim xRowMax
Dim xRowNum

On Error Resume Next

	afTableKoushin = False


	'----------------------------------------------
	'　伝票番号取得
	'----------------------------------------------
	If CStr(apstrhidDenpyoNum) = "" Then
		'新規登録時
		xSql = ""
		xSql = xSql & "SELECT ISNULL(MAX(伝票番号), 0) "
		xSql = xSql & "  FROM F_小口現金出金F "
		xSql = xSql & " WHERE 企業CD = " & apstrhidKigyoCode
		xSql = xSql & "   AND 店舗CD = " & apstrhidTenpoCode
		Select Case cfGetSearchData(xSql, apstrhidDenpyoNum, False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(Err.Number,"afTableKoushin(koushin.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
			Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
				apstrhidDenpyoNum = 0
		End Select
		'伝票番号セット
		apstrhidDenpyoNum = CCur(apstrhidDenpyoNum) + 1
	End If


	'トランザクション開始
	objConn.BeginTrans

	'----------------------------------------------
	'　削除処理
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " DELETE FROM F_小口現金出金F "
	xSql = xSql & "  WHERE 企業CD   = "  & apstrhidKigyoCode
	xSql = xSql & "    AND 店舗CD   = "  & apstrhidTenpoCode
	xSql = xSql & "    AND 年月日   = '" & apstrhidKounyuDate & "'"
	xSql = xSql & "    AND 伝票番号 = "  & apstrhidDenpyoNum
	'SQL実行
	objConn.execute xSql
	If err<>0 Then
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afTableKoushin(koushin.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If
	'アクションログ作成
	Call csPutActionLog("action_asp", "削除", xSql, Session("PROCID"), "K", aplngLogonKigyoCd)


	'各項目を配列化
	If apstrhidKamokuCsv <> "" Then
		apstrhidKamokuCsv  = Split(apstrhidKamokuCsv, ",")
		apstrhidItemCsv    = Split(apstrhidItemCsv, ",")
		apstrhidAmountCsv  = Split(apstrhidAmountCsv, ",")
		apstrhidKingakuCsv = Split(apstrhidKingakuCsv, ",")
		apstrhidDeleteCsv  = Split(apstrhidDeleteCsv, ",")
		apstrhidTaxRateCsv  = Split(apstrhidTaxRateCsv, ",")
		xRowMax = Ubound(apstrhidKamokuCsv) + 1
	Else
		xRowMax = 0
	End If

	'行の初期値
	xRowNum = 1

	For xIdx = 0 To xRowMax - 1
		If CStr(Trim(apstrhidDeleteCsv(xIdx))) <> "1" Then
			xSql = ""
			xSql = xSql & "INSERT INTO F_小口現金出金F "
			xSql = xSql & "     ( 企業CD "
			xSql = xSql & "     , 店舗CD "
			xSql = xSql & "     , 年月日 "
			xSql = xSql & "     , 伝票番号 "
			xSql = xSql & "     , 行番号 "
			xSql = xSql & "     , 品目 "
			xSql = xSql & "     , 購入先名 "
			xSql = xSql & "     , 科目CD "
			xSql = xSql & "     , 数量 "
			xSql = xSql & "     , 金額 "
			xSql = xSql & "     , 確定ﾌﾗｸﾞ "
			xSql = xSql & "     , 確定企業CD "
			xSql = xSql & "     , 確定ﾕｰｻﾞID "
			xSql = xSql & "     , 事業者情報区分 "
			xSql = xSql & "     , 消費税率区分 "
			xSql = xSql & "     , ﾕｰｻﾞID "
			xSql = xSql & "      ,更新日付"
			xSql = xSql & " ) VALUES ( "
			xSql = xSql &        apstrhidKigyoCode
			xSql = xSql & ","  & apstrhidTenpoCode
			xSql = xSql & ",'" & apstrhidKounyuDate & "'"
			xSql = xSql & ","  & apstrhidDenpyoNum
			xSql = xSql & ","  & xRowNum
			xSql = xSql & ",'" & Trim(apstrhidItemCsv(xIdx)) & "'"
			xSql = xSql & ",'" & apstrhidKounyuName & "'"
			xSql = xSql & ","  & Trim(apstrhidKamokuCsv(xIdx))
			xSql = xSql & ","  & CCur(apstrhidAmountCsv(xIdx))
			xSql = xSql & ","  & CCur(apstrhidKingakuCsv(xIdx))
			xSql = xSql & ","  & apstrhidKakuteiFlg
			xSql = xSql & ", '' "
			xSql = xSql & ", '' "
			xSql = xSql & "," & apstrhidJigyosha
			xSql = xSql & "," & Trim(apstrhidTaxRateCsv(xIdx))
			xSql = xSql & ",'" & apstrLogonUserId & "'"
			xSql = xSql & ",'" & cfSetDatetime() & "'"
			xSql = xSql & " ) "
			'SQL実行
			objConn.execute xSql
			If err<>0 Then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "afTableKoushin(koushin.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
			End If
			'アクションログ作成
			Call csPutActionLog("action_asp", "登録", xSql, Session("PROCID"), "K", aplngLogonKigyoCd)
			
			'行番号のカウントアップ
			xRowNum = xRowNum + 1
		End If
	Next

	'全部削除で更新した場合
	If xRowNum = 1 Then
		'科目CD=0の空ﾚｺｰﾄﾞを登録
		xSql = ""
		xSql = xSql & "INSERT INTO F_小口現金出金F "
		xSql = xSql & "     ( 企業CD "
		xSql = xSql & "     , 店舗CD "
		xSql = xSql & "     , 年月日 "
		xSql = xSql & "     , 伝票番号 "
		xSql = xSql & "     , 行番号 "
		xSql = xSql & "     , 品目 "
		xSql = xSql & "     , 購入先名 "
		xSql = xSql & "     , 科目CD "
		xSql = xSql & "     , 数量 "
		xSql = xSql & "     , 金額 "
		xSql = xSql & "     , 確定ﾌﾗｸﾞ "
		xSql = xSql & "     , 確定企業CD "
		xSql = xSql & "     , 確定ﾕｰｻﾞID "
		xSql = xSql & "     , 事業者情報区分 "
		xSql = xSql & "     , 消費税率区分 "
		xSql = xSql & "     , ﾕｰｻﾞID "
		xSql = xSql & "     , 更新日付 "
		xSql = xSql & " ) VALUES ("
		xSql = xSql &        apstrhidKigyoCode
		xSql = xSql & ","  & apstrhidTenpoCode
		xSql = xSql & ",'" & apstrhidKounyuDate & "'"
		xSql = xSql & ","  & apstrhidDenpyoNum
		xSql = xSql & ", 0 "
		xSql = xSql & ", '' "
		xSql = xSql & ",'" & apstrhidKounyuName & "'"
		xSql = xSql & ", 0 "
		xSql = xSql & ", 0 "
		xSql = xSql & ", 0 "
		xSql = xSql & ","  & apstrhidKakuteiFlg
		xSql = xSql & ", '' "
		xSql = xSql & ", '' "
		xSql = xSql & ", 0 "
		xSql = xSql & ", 0 "
		xSql = xSql & ",'" & Session("LogonID") & "'"
		xSql = xSql & ",'" & cfSetDatetime() & "'"
		xSql = xSql & " )"
		'SQL実行
		objConn.execute xSql
		If err<>0 Then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afTableKoushin(koushin.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		End If
		'アクションログ作成
		Call csPutActionLog("action_asp", "登録", xSql, Session("PROCID"), "K", aplngLogonKigyoCd)
	End If


	'コミット
	objConn.CommitTrans


	afTableKoushin = True

End Function
%>

<%
Sub asJavaScript_Koushin()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Koushin()
'*  機能概要　　: 更新処理のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//更新画面非表示
	$('#divUpdateFrame').hide();
	//メッセージ画面表示
	$('#divKoushinForTouroku').show();
})

//-->
</script>
<%
End Sub
%>