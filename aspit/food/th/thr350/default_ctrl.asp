<!-- default_ctrl.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->

<!--#INCLUDE FILE="../thr350/common_vbs.asp"-->
<!--#INCLUDE FILE="../thr350/default_view.asp"-->
<%

Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名	: default_ctrl.asp
'*	機能概要	: 初期画面表示制御
'*	備考		:
'*	更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
Dim apintSelKensu

	'--- セッションの値設定
	Call cfSessionSet
		
	'--- セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'--- 使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

	'--- 初期処理呼出
	Call asMainInit()
	
	'--- DB接続解除
	Call cfCloseDatabase()

	'--- 初期画面表示
	Call asCreateDefaultHtml()

%>

<%
Sub asMainInit()
'************************************************************************
'*	ファイル名	: Sub asMainInit
'*	機能概要	: 初期処理
'*	備考		:
'*	更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************

	apstrSessionId		= Session.SessionID
	apstrCreateDate		= cfSetDatetime()

	apstrID			= Trim(Cstr(Session("PROCID")))
	apstrUserId		= Trim(CStr(Session("LogonID")))
	apintFcKbn		= CInt(Right(Session("PROCID"),1))
	apintTenpoKbn	= 9

	apstrKigyoCd		= Trim(CStr(Session("wk_ComCD")))
	'--- 店舗CD(店舗ﾛｸﾞｲﾝ時考慮)
	if Cstr(Session("wk_ComType")) = CON_TENPO then
		if Not(afGetTenpoIdx(apstrTenpoCd)) then
			Exit Sub
		end if
	else
		apstrTenpoCd	= Trim(CStr(Request("hidTenpoCd")))
	end if
	apstrShiiresakiCd	= "0"
	apstrHaisoPtnCd		= "99999"
	
	apintSelKensu = Trim(CStr(Request.Cookies("SelKensu")))
	if apintSelKensu = "" then apintSelKensu = 10

	'--- DB接続
	If Not cfConnectDatabase() Then
		apstrMessage = MSG_ERR001
		exit sub
	End If

	'検索条件の日付ﾃﾞｰﾀ取得
	If Not (afGetHiduke) Then
		exit sub
	End if

	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintFcKbn, apstrKigyoCd, apstrUserId, False) Then
		apstrMessage = MSG_ERR001
		exit sub
	End If
	
	'企業リストの存在チェック
	If Not cfIsExsistKigyoList(apintFcKbn, apstrKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenDay, False) Then
		'店舗リストが存在しません
		apstrMessage = Replace(MSG_INF006,"{0}","企業マスタ")
		exit sub
	End If

	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, apstrKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenDay, False) Then
		'店舗リストが存在しません
		apstrMessage = Replace(MSG_INF006,"{0}","店舗マスタ")
		exit sub
	End If

	'■仕入先リストデータの存在チェック
	If Not cfIsExsistShiiresakiList(apintFcKbn, apstrKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenDay, False) Then
		'仕入先リストが存在しません
		apstrMessage = Replace(MSG_INF005, "{0}", "仕入先")
		Exit Sub
	End If
		
''	'■配送パターンリストデータの存在チェック
''	If Not cfIsExsistHaisoPtnList(apintFcKbn, apstrKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenDay, False) Then
''		'配送ﾊﾟﾀｰﾝリストが存在しません
''		apstrMessage = Replace(MSG_INF005, "{0}", "仕入先配送ﾊﾟﾀｰﾝ")
''		Exit Sub
''	End If

end sub
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名		: Function afGetHiduke() 
'*  機能概要	: 決算日取得
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
Dim xSql		
Dim xCnt		
Dim xData()		
Dim xKessanD	'--- 決算日
Dim xKessanM	'--- 決算月
Dim xNendoFlg	'--- 年度ﾌﾗｸﾞ
Dim xGetudoFlg  '--- 月度ﾌﾗｸﾞ
Dim xNendo		'--- 年度
Dim xDefMonth	'--- 月度
Dim xTo
Dim xstrSysDate
    
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate = left(apstrCreateDate,10)
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "		決算月"
	xSql = xSql & "		,決算日"
	xSql = xSql & "		,年度ﾌﾗｸﾞ"
	xSql = xSql & "		,月度ﾌﾗｸﾞ"
	xSql = xSql & " FROM"
	xSql = xSql & "		M_企業"
	xSql = xSql & " WHERE"
	xSql = xSql & "		企業CD = " & apstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetHiduke(default_ctrl.asp)", xSql)

	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetHiduke(default_ctrl.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF009
		exit function
	Case SQL_SUCCESS
	End Select
		
	'決算日を求める
	xKessanD = right("00" & xData(1,0),2)	'決算日
	xKessanM = right("00" & xData(0,0),2)	'決算月
	xNendoFlg = cint(xData(2,0))			'年度ﾌﾗｸﾞ
	xGetudoFlg = cint(xData(3,0))			'月度ﾌﾗｸﾞ
	
	'月度を検索
	Call csGetGetudo(xstrSysDate, xKessanD, xGetudoFlg, xDefMonth)
	'年度を検索
	Call csGetGetudoDate(xDefMonth,xKessanD,xGetudoFlg,apstrKitenDay,xTo)
	'年度を検索
	xNendo = cfGetTaisyoNendo(xDefMonth,xKessanM,xKessanD,xNendoFlg,xGetudoFlg)
	
	afGetHiduke = True

End Function
%>

<%
Function afGetTenpoIdx(ByRef rTenpoCd)
'************************************************************************
'*	関数名		: afGetTenpoIdx 
'*	機能概要	: 表示順を取得
'*	引数		: rTenpoCd	:店舗CD
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xTenpCd
	
	afGetTenpoIdx = false
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     表示順 "
	xSql = xSql & " FROM"
	xSql = xSql & "     MT_店舗選択表示 "
	xSql = xSql & " WHERE"
	xSql = xSql & "     ﾛｸﾞｵﾝ企業CD = " & apstrKigyoCd
	xSql = xSql & " AND 表示店舗CD = " & Session("wk_BrcCD")

	'SQL実行
	Select Case cfGetSearchData(xSql,xTenpCd,true)
	Case SQL_NG
		apstrDetail = "afGetTenpoIdx(default_ctrl.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
		Exit Function
	End Select
	
	rTenpoCd = xTenpCd

	afGetTenpoIdx = true
	
End Function

%>
