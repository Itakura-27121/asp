<%@ Language=VBScript %>
<% Option Explicit %>
<!-- crw.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common/svfAccessor.asp"-->	
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../common/vbs_pageInfomation.asp"-->
<!--#INCLUDE FILE="crw_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 警告者一覧：レポート明細表示
'*  備考        :
'*  更新履歴    : Rev 12.9.10 新規作成 by 佐藤
'*              : Rev 12.9.10 バグ修正、バッチ処理追加 by 高木
'*              : Rev 12.11.9 バグ修正(ワークテーブルdelete処理追加) by 高木
'*              : Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'*              : Rev 14.12.18 バッチファイルのフォルダ構成変更 by 内田
'*              : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 19.3.1   No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'ページ遷移時Wk抽出条件
Dim apstrSelectSysDate      'Wk作成日時
Dim apstrSelectTenpoCd      '明細表示対象店舗CD
Dim apstrSelectTenpoIdx     '明細表示対象店舗Idx
Dim apstrSelectJugyoinCd    '明細表示対象従業員CD

Dim apstrPgID				'TBR250;通常 TBR251;FCｼﾞｰ TBR252;FCｻﾞｰ TBR253;SVR

Dim apintErrCd				'エラーコード
Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
Dim apstrTenpoCd			'ﾛｸﾞｵﾝ店舗CD
Dim apstrSessionID			'SESSIONID
Dim apstrSysDate			'システム日付(帳票作成日付)
Dim apintFcKbn				'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)

'前画面入力値
Dim apstrReqSelKigyoCd		'選択企業CD(0:選択無し その他:選択企業CD)
Dim apstrReqSelTenpoCd		'選択店舗CD(NOSELECT:選択なし、その他:選択店舗CDのCSV)

Dim agstrNengetuDispF		'引継年月From(表示用)
Dim agstrNengetuDispT		'引継年月To(表示用)
Dim agstrNengetuFrom		'引継年月From
Dim agstrNengetuTo			'引継年月To

Dim agintSearch				'検索条件		0:対象日付指定、1:対象月度指定、2:範囲指定
Dim agintJugyoinKbn			'従業員区分		0:社員、1:PA、2:全員
Dim agintJugyoinCd			'従業員CD
Dim agintDispKbn			'表示区分		0:シフト、1:勤怠、2:エラー
Dim apintHyojijun			'表示順			0:従業員順、1:対象期間順
Dim aparrWarningCd			'警告表示条件(警告CD)
Dim apstrWarningName		'警告表示条件(絞り込み名)
Dim objBASP

Dim apstrMeisaiData()       '明細表示用取得データ
Dim apintMeisaiCnt			'明細表示用取得データ件数

Dim apintTenpoKbn			'店舗区分
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
Dim apstrSql                '明細取得用SQL
Dim apintWkCreate
Dim apHeaderDispFlg         '明細作成時、ヘッダ部分を表示するか否か
Dim apstrBaseDate			'基点日

Dim apintTenpoCntAll		'店舗件数(全件)

Dim apstrSelTenpoDataAll()  '店舗セレクトボックス用データ(全件)

Dim apintJugyoinCnt			'従業員件数
Dim apstrSelJugyoinData()   '従業員セレクトボックス用データ


Dim apstrDispKigyoNm

Dim apstrGetudo				'月度
Dim apPageInfomation		'ページ情報


Dim apstrPhase				'-- 処理ﾓｰﾄﾞ（0：検索実行、
							'--			  1：警告再計算（集計）、2：バッチ処理中（集計）、
							'--			  3：警告再計算（チェック）、4：バッチ処理中（チェック）
							'--			  5：警告再計算処理終了
							'--			  6：プレビュー・全データ出力・データ出力
							'--			  7：選択データ出力）
Dim apstrStatusCreateDate	'-- 処理状況作成日時
Dim apstrSelTenpoCd			'-- 選択店舗CD
Dim apstrDateFromCommand		'-- バッチ実行の引数（開始日）
Dim apstrDateToCommand		'-- バッチ実行の引数（終了日）

'帳票関係
Dim apstrPdfType
Dim apstrPdfName		'PDFファイル名

Const P_CON_COL_JUGYOINCD = 0		    '従業員CD
Const P_CON_COL_SHIMEI = 1			    '氏名
Const P_CON_COL_NENGAPPI = 2		    '年月日
Const P_CON_COL_KEIKOKU = 3			    '警告内容
Const P_CON_COL_KIKAN = 4			    '警告内容
Const P_CON_COL_KINTAI_USE_KUBUN = 5    '勤怠使用区分
'ラジオボタン(表示順)
Const P_CON_JUGYOINJUN      = 0
Const P_CON_TAISYOKIKANJUN  = 1

'エラーコード
Const P_CON_ERR_KINTAIKIHON  = 1
Const P_CON_ERR_KINTAISHIME  = 2
Const P_CON_ERR_SAIKEISAN    = 98
Const P_CON_ERR_SQL_NG		= 99
Const P_CON_ERR_SQL_DATA_NONE	= -100

	Set apPageInfomation = New PageInfomation
	
	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	
	Call asMain
	
	'----------------------------------------------
	'　DB接続解除
	'----------------------------------------------
	Call cfCloseDatabase
	
	Set apPageInfomation = Nothing

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain()
'*	機能概要		: ﾒｲﾝ処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.9.10 新規作成 by 佐藤
'*                  : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
	
	'----------------------------------------------
	'　セッションチェック
	'----------------------------------------------
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	
	apintWkCreate    = Request("wkCreateFlg")       'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
	apstrSelectSysDate = Request("wkCreateDate")    'Wk作成日付

	If Trim(Request("hidStatusCreateDate")) = "" or Trim(Request("hidStatusCreateDate")) = "undefined" Then		'-- 処理状況作成日時
		apstrStatusCreateDate = ""
	Else
		apstrStatusCreateDate = Trim(Request("hidStatusCreateDate"))
	End If
	
	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	aplngLogonKigyoCd     = CLng(Trim(CStr(Session("Wk_ComCd"))))
	
	If Trim(Request("hidSessionId")) = "" or Trim(Request("hidSessionId")) = "undefined" Then					'-- SessionID
		apstrSessionID = Session.SessionID
	Else
		apstrSessionID = Trim(Request("hidSessionId"))
	End If
	apstrSysDate		  = cfSetDatetime()						
	apstrSvrUserId		  = Session("LogonId")			'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apstrTenpoCd		  = Trim(CStr(Session("wk_BrcCD")))		'店舗CD


	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------	
	apintTenpoKbn	 = Request("tenpoKbn")					'店舗区分

	apintFcKbn = Right(Trim(CStr(SESSION("PROCID"))), 1)	'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)
	apstrPgID			 = Trim(CStr(SESSION("PROCID")))
	
	apstrReqSelKigyoCd   = CStr(Request("selKigyoList"))	'選択企業CD
	apstrReqSelTenpoCd   = CStr(Request("selTenpoList"))	'選択店舗CD

	apstrSelectTenpoCd = CStr(Request("searchTenpoCd"))			'検索対象店舗CD(明細HTML表示時のみ)
	apstrSelectJugyoinCd = CStr(Request("searchJugyoinCd"))		'検索対象従業員CD(明細HTML表示時のみ)
	If cint(apintWkCreate) = 1 And Request("CurrentTenpo") <> "" Then
		apstrSelectTenpoIdx = CStr(Request("CurrentTenpo"))
		apstrSelectJugyoinCd = CStr(Request("CurrentShainCd"))
	End If
	If (Request.ServerVariables("SERVER_NAME") = "cos100") Then
		Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【apstrSelectTenpoIdx】" & apstrSelectTenpoIdx, "Debug", apstrPgID)
		Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【apstrSelectTenpoCd】" & apstrSelectTenpoCd, "Debug", apstrPgID)
		Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【apstrSelectJugyoinCd】" & apstrSelectJugyoinCd, "Debug", apstrPgID)
	End If

	agintSearch = Cint(request("rdoSearch"))				'検索条件 0:対象日付指定、1:対象月度指定、2:範囲指定
	agintJugyoinKbn = Cint(request("rdoJugyoin"))			'従業員区分	0:社員、1:PA、2:全て
	agintJugyoinCd = request("JyugyoinCd")					'従業員CD
	agintDispKbn = Cint(request("rdoDispKbn"))				'表示区分 0:シフト、1:勤怠、2:エラー
	apintHyojijun = int(request("intHyojijun"))				'表示順 0:従業員順、1:対象期間順
	aparrWarningCd = split(Cstr(request("strWarningCd")),",")	'警告表示条件(警告CD)
	apstrWarningName = objBASP.Base64(Trim(CStr(Request("strSelectWarningName"))), 5)		'警告表示条件(絞り込み名)
	
	If apstrWarningName = "" Then
		apstrWarningName = "全て"
	Else
		apstrWarningName = "絞り込み有　" & apstrWarningName & "　他"
	End If
	
	if (agintSearch <> 1) then
	'日付指定,範囲指定
		'対象期間
		agstrNengetuFrom	= Request("YearF") & "/" & Request("MonthF") & "/" & Request("DayF")
		
		if (agintSearch = 0) then
			agstrNengetuTo		= agstrNengetuFrom
		else
			agstrNengetuTo		= Request("YearT") & "/" & Request("MonthT") & "/" & Request("DayT")
		end if

		agstrNengetuDispF	= Request("YearF") & "年" & Request("MonthF") & "月" & Request("DayF") & "日"
		agstrNengetuDispT	= Request("YearT") & "年" & Request("MonthT") & "月" & Request("DayT") & "日"

	else
	'月度指定
	
		agstrNengetuDispF	= Request("YearF") & "年" & Request("MonthF") & "月度"
		
		apstrGetudo = Request("YearF") & "/" & Request("MonthF")
		
	end if

	
	if (apstrReqSelTenpoCd ="0") or apintTenpoKbn = CON_TENPO then
	'店舗選択なしまたは店舗ログインの場合は基点日は条件に入れない（閉店店舗も表示できるように）
		apstrBaseDate		= ""
	else
		apstrBaseDate		= Request("Kitenbi")
	end if
	
	apstrPhase = Request("ExeMode")
	apstrDateFromCommand	= Request("hidDateFromCommand")	'-- 引数の日付をセット
	apstrDateToCommand	= Request("hidDateToCommand")	'-- 引数の日付をセット
	
	'帳票関係
	apstrPdfType	= Request("strPdfType")
	apstrPdfName	= ""
	
	Set objBASP = Nothing
	
    If CInt(apintWkCreate) = 1 Then
	    '----------------------------------------------
	    'データ取得時アクセスログの出力
	    '----------------------------------------------
        Select Case apstrPhase
            Case "0"
                Call csWriteAccessLog("警告者一覧")
            Case "6"
                Call csWriteAccessLog("警告者一覧（帳票）")
            Case Else
        End Select
    End If

	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	if cfConnectDatabase = false then exit sub
	
	select case apstrPhase
		case "0", "1", "6", "7"
	'-- 社員・PAの締日チェック
		If agintJugyoinCd = "" And agintSearch = 1 And agintJugyoinKbn = 2 Then
			If Not afGetTaisyoKikan() Then
				Exit Sub
			End If
		End If
	End select
	
    select case apstrPhase
	case "1", "3"	
	'-- 警告再計算
        If Not (afExecuteData(apstrPhase)) Then
            Exit Sub
        End If

		Call asMakeMeisaiHTML
        Exit Sub

	case "2", "4"
	'-- 処理状況取得
		If Not afGetProcessingStatus() Then Exit Sub

		Call asMakeMeisaiHTML
        Exit Sub
    End select

	if cstr(apstrSelectSysDate) <> "" then
		'引継時は引継日付を入れる
		apstrSysDate = apstrSelectSysDate
	end if
	
	apHeaderDispFlg = false							'明細ヘッダ非表示
	apintMeisaiCnt = 0
	
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"


	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSysDate)
	end if

	'Wk作成ﾌﾗｸﾞがONの場合のみWk作成処理を実施
	if cint(apintWkCreate) = 1 then

        'ワークテーブルのデータ作成
        If afMakeWk() = False Then
            Exit Sub
        End If

	end if

	'----------------------------------------------
	'　結果表示処理
	'----------------------------------------------
	If apstrPhase = "6" Or apstrPhase = "7" Then
		'プレビュー処理
		If Not(afExecutePreview) Then
			Exit Sub
		End If
		
		'操作監視履歴(検索終了)
	    If PG_KANSHI = "ON" Then
	        Call cfSrchWriteEndLog(False, apstrSysDate)
	    End If
	    
	    Call asSetHidden()
	Else
		'選択なしの場合は、全店舗表示
	    'セレクトボックス用店舗データ取得
	    If Not (afGetTenpoData) Then
	        Exit Sub
		End If

	    'セレクトボックス用従業員データ取得
		If Not (afGetJugyoinData) Then
		    Exit Sub
		End If
			
		'明細の検索部表示ﾌﾗｸﾞON
		apHeaderDispFlg = true
			
		
		'明細取得SQL作成 & 実行
	    If Not (afCreateSQL) Then Exit Sub
	    
	    '操作監視履歴(検索終了)
	    If PG_KANSHI = "ON" Then
	        Call cfSrchWriteEndLog(False, apstrSysDate)
	    End If

		'明細作成
		Call asMakeMeisaiHTML
    End If

    If CInt(apintWkCreate) = 1 Then
	    '----------------------------------------------
	    'データ取得成功時アクセスログの出力
	    '----------------------------------------------
        Select Case apstrPhase
            Case "0"
                Call csWriteAccessLogSuccess("警告者一覧")
            Case "6"
                Call csWriteAccessLogSuccess("警告者一覧（帳票）")
            Case Else
        End Select
    End If

end sub
%>

<%
Function afExecuteData(vPhase)
'************************************************************************
'*  関数名　　　: Function afExecuteData()
'*  機能概要　　: 警告再計算処理実行(バッチの実行)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　:
'*  更新履歴　	: Rev12.9.10 新規作成 by 高木
'*          　	: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'*              : Rev 14.12.18 バッチファイルのフォルダ構成変更 by 内田
'************************************************************************
Dim xDate
Dim xSql
Dim xCommand    '引数
Dim wshShell    'オブジェクト
Dim xPhase
Dim xDispKbn    '表示区分(1:勤怠・エラー、2:シフト)

On Error Resume Next

    afExecuteData = False

	xDate	= cfSetDatetime()

	If agintDispKbn = 0 Then
		xDispKbn = 2
	Else
		xDispKbn = 1
	End If

	'-- 処理状況ワーク作成
	xSql = ""
	xSql = xSql & "INSERT INTO WT_処理状況2"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 処理率"
	xSql = xSql & "     , ﾌｧｲﾙ名"
	xSql = xSql & "     , 保存先ﾊﾟｽ"
	xSql = xSql & "     ) "
	xSql = xSql & "VALUES "
	xSql = xSql & "     ( '" & apstrSessionID & "'"
	xSql = xSql & "     , '" & xDate & "'"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     ) "

	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
	    Call csOutputLogTxt(Err.Number, "afExecuteData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
	    Call asErrorHTML(P_CON_ERR_SQL_NG)
		Exit Function
	End If
	
	apstrSelTenpoCd = ""
	if apstrReqSelTenpoCd <> "0" then
		'選択店舗CD取得
		If Not afGetTenpoCdFromIndex() Then Exit Function
	end if
	
	if vPhase = "1" then

		'-- 引数の日付をセット
		if agintSearch = 0 then
			'-- 検索条件が日別の場合、引数「日付From」のみ設定
			apstrDateFromCommand = agstrNengetuFrom
			apstrDateToCommand = ""
		elseif agintSearch = 1 then
			'-- 検索条件が月度の場合、引数「日付From」「日付To」を取得
			apstrDateFromCommand = apstrGetudo
			apstrDateToCommand = ""
			if Not afGetHiduke(apstrReqSelKigyoCd, apstrDateFromCommand, apstrDateToCommand,agintJugyoinKbn) then Exit Function
		else
			'-- 検索条件が範囲指定の場合、引数「日付From」「日付To」を設定
			apstrDateFromCommand = agstrNengetuFrom
			apstrDateToCommand = agstrNengetuTo
		end if
	
		'■集計バッチ実行処理(TBP280.exe引数文字列を作成)
		xCommand = "BATCH\TBP280\tbp280.exe"
		xCommand = xCommand & " """ & apstrSessionID & """"
		xCommand = xCommand & " """ & xDate & """"
		xCommand = xCommand & " """ & apstrReqSelKigyoCd & """"
		xCommand = xCommand & " """ & xDispKbn & """"
		xCommand = xCommand & " """ & apstrDateFromCommand & """"
		xCommand = xCommand & " """ & apstrDateToCommand & """"
		xCommand = xCommand & " """""
		
		xPhase = "2"		'-- 処理ﾓｰﾄﾞ：バッチ処理中（集計）

	else
				
		'■チェックバッチ実行処理(TBP290.exe引数文字列を作成)
		xCommand = "BATCH\TBP290\tbp290.exe"
		xCommand = xCommand & " """ & apstrSessionID & """"
		xCommand = xCommand & " """ & xDate & """"
		xCommand = xCommand & " """ & apstrReqSelKigyoCd
		If apstrReqSelTenpoCd = "0" Then
			If agintJugyoinCd <> "" Then
				xCommand = xCommand & "::" & agintJugyoinCd
			End If
		Else
			xCommand = xCommand & ":" & apstrSelTenpoCd
			If agintJugyoinCd <> "" Then
				xCommand = xCommand & ":" & agintJugyoinCd
			End If	
		End If
		xCommand = xCommand & """ """ & xDispKbn & """"
		xCommand = xCommand & " """ & apstrDateFromCommand & """"
		xCommand = xCommand & " """ & apstrDateToCommand & """"

		xPhase = "4"		'-- 処理ﾓｰﾄﾞ：バッチ処理中（チェック）

	end if
	
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & xCommand
	Set wshShell = Nothing
	
	apstrPhase				= xPhase
	apstrStatusCreateDate	= xDate

    afExecuteData = True

End Function
%>

<%
Function afGetHiduke(vKigyoCD, ByRef rDateFrom, ByRef rDateTo, ByVal vJugyoinKbn)
'************************************************************************
'*  関数名		: Function afGetHiduke() 
'*  機能概要	: 対象の日付取得
'*  引数		: vKigyoCD		:企業CD
'*				: rDateFrom		:取得日付From
'*				: rDateTo		:取得日付To
'*				: vJugyoinKbn	:従業員区分
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴　	: Rev12.9.10 新規作成 by 高木
'************************************************************************
Dim xSql		
Dim xCnt		
Dim xData()		
Dim xKessanD			'-- 締日
Dim xGetudoFlg			'-- 月度ﾌﾗｸﾞ
Dim xMonth_From			'-- 月度の日付From
Dim xTableNm	
Dim xDateFrom
Dim xDateTo

	if apstrReqSelTenpoCd <> "0" then
		xTableNm = "VM_店舗別勤怠設定"
	else
		xTableNm = "M_勤怠基本"
	end if
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "		日付切替時刻"
	If vJugyoinKbn = 0 Or vJugyoinKbn = 2 Then
	'従業員区分：社員・全員
	xSql = xSql & "		,締日"
	xSql = xSql & "		,月度ﾌﾗｸﾞ"
	Else
	'従業員区分：PA
	xSql = xSql & "		,締日PA"
	xSql = xSql & "		,月度ﾌﾗｸﾞPA"
	End If
	xSql = xSql & " FROM"
	xSql = xSql & "		" & xTableNm
	xSql = xSql & " WHERE"
	xSql = xSql & "			企業CD = " & vKigyoCD
	if apstrReqSelTenpoCd <> "0" then
		xSql = xSql & "		AND	店舗CD = " & apstrSelTenpoCd
	end if

	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetHiduke(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeHtml_Error(99)
		Exit function
	Case SQL_DATA_NONE
		Call asMakeHtml_Error(3)
		exit function
	End Select

	xKessanD	= xData(1,0)
	xGetudoFlg	= xData(2,0)
	
	'-- 月度
	Call csGetGetudo(rDateFrom, xKessanD, xGetudoFlg, xMonth_From)
	'-- 日付Fromの開始日、終了日取得
    Call csGetGetudoDate(xMonth_From, xKessanD, xGetudoFlg, rDateFrom, rDateTo)

	afGetHiduke = True

End Function
%>

<%
Function afGetTenpoCdFromIndex()
'************************************************************************
'*  関数名　　: Function afGetTenpoCdFromIndex()
'*  機能概要　: 店舗INDEXから店舗CDの取得
'*  引数　　　: 
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴  : Rev12.9.10 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetTenpoCdFromIndex = False
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 9, apstrBaseDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
	xSql = xSql & "       ) WK_選択店舗"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTenpoCdFromIndex(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			asMakeHtml_Error(99)
			Exit Function
		Case SQL_DATA_NONE
			asMakeHtml_Error(99)
			Exit Function
		Case SQL_SUCCESS
	End Select

	apstrSelTenpoCd = xData(1,0)			'-- 店舗CDセット
	if apintFcKbn = "3" then				'-- SVRﾛｸﾞｲﾝ時に選択店舗の企業CDセット
		apstrReqSelKigyoCd = xData(0,0)
	end if

	afGetTenpoCdFromIndex = True

End Function
%>

<%
Function afGetProcessingStatus()
'************************************************************************
'*	関数名			: Function afGetProcessingStatus
'*	機能概要		: バッチ処理状況を取得する
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.9.10 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xTempCnt
Dim xTempTbl()
	
On Error Resume Next
	
	afGetProcessingStatus = False
	
	'--------------------------------------------------
	' 処理状況データ取得
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 処理率"
	xSql = xSql & "     , ﾌｧｲﾙ名"
	xSql = xSql & "     , 保存先ﾊﾟｽ"
	xSql = xSql & "  FROM WT_処理状況2"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrStatusCreateDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
	Case SQL_NG
        Call csOutputLogTxt(Err.Number, "afGetProcessingStatus(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
        Call asErrorHTML(P_CON_ERR_SQL_NG)
		Exit Function
	Case SQL_DATA_NONE
        Call csOutputLogTxt(Err.Number, "afGetProcessingStatus(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
        Call asErrorHTML(P_CON_ERR_SQL_NG)	'-- 処理中断
		Exit Function
	End Select
	
	'-- 処理状況結果
	if CLng(Trim(CStr(xTempTbl(0, 0)))) = 100 then
	'-- 処理成功
		if apstrPhase = "2" then
			'-- 集計バッチ処理終了のため、チェックバッチ処理実行
			apstrPhase = "3"
		else
			'-- チェックバッチ処理終了のため、チェックバッチ処理実行
			apstrPhase = "5"
		end if
	elseif CLng(Trim(CStr(xTempTbl(0, 0)))) > 100 then
	'-- 処理中断
        Call asErrorHTML(P_CON_ERR_SAIKEISAN)
		exit function
	else
	'-- 処理中
	end if	
	
	'正常終了
	afGetProcessingStatus = True
	
End Function
%>
<%


Function afGetTaisyoKikan()
'************************************************************************
'*  関数名      : Function afGetTaisyoKikan
'*  機能概要    : 勤怠基本情報取得(月度指定時)
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xTempCnt
	Dim xTempTbl()

	afGetTaisyoKikan = False
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "		 締日"
	xSql = xSql & "		,月度ﾌﾗｸﾞ"
	xSql = xSql & "		,締日PA"
	xSql = xSql & "		,月度ﾌﾗｸﾞPA"
	xSql = xSql & " FROM"
	xSql = xSql & "		VM_店舗別勤怠設定 "
	xSql = xSql & "   INNER JOIN (  "
	xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 9, apstrBaseDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
	xSql = xSql & "       ) WK_選択店舗"
	xSql = xSql & "      ON VM_店舗別勤怠設定.企業CD = WK_選択店舗.企業CD "
	xSql = xSql & "      AND VM_店舗別勤怠設定.店舗CD = WK_選択店舗.店舗CD "

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTaisyoKikan(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asErrorHTML(P_CON_ERR_SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorHTML(P_CON_ERR_KINTAIKIHON)
			Exit Function
		Case Else
			'SQL_SUCCESS
			For xIdx = 0 To (xTempCnt - 1)
				If  Cint(xTempTbl(0,xIdx)) <> Cint(xTempTbl(2,xIdx)) _
			     Or Cint(xTempTbl(1,xIdx)) <> Cint(xTempTbl(3,xIdx)) Then
			     	Call asErrorHTML(P_CON_ERR_KINTAISHIME)
					Exit Function
				End If
			Next
	End Select

	afGetTaisyoKikan = True

End Function

%>
<%
function afMakeWk()
'************************************************************************
'*	関数名			: function afMakeWk()
'*	機能概要		: WKﾃｰﾌﾞﾙ作成
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.9.10 新規作成 by 佐藤
'*					: Rev 12.11.9 バグ修正(ワークテーブルdelete処理追加) by 高木
'*	                : Rev 19.3.1  No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************
	Dim xCnt
	Dim xIdx
	'帳票設定取得用
	Dim xJoinSql
	Dim xItemKigyoL_CD
	Dim xItemKigyoL_NM
	Dim xItemKigyoR_NM
	Dim xItemTenpoNM

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

    afMakeWk = False

	'-- ワークテーブルdelete
	'-- １秒間に検索実行が連打されたら、キー違反のエラーとなるため
	apstrSQL = ""
    apstrSQL = apstrSQL & "DELETE FROM SVB_警告者一覧 "
 	apstrSQL = apstrSQL & " WHERE	SESSIONID = '" & apstrSessionID & "'"
 	apstrSQL = apstrSQL & "	AND 作成日時 = '" & apstrSysDate & "'"
 	apstrSQL = apstrSQL & "	AND ｻｰﾊﾞｰ名 = '" & cfGetServerName() & "'"

    objConn.EXECUTE apstrSQL,xCnt
	
    'HTML作成
    If Err <> 0 Then
    'ﾒｯｾｰｼﾞ表示
        Call csOutputLogTxt(Err.Number, "afMakeWk(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", Session("PROCID"))
        Call asErrorHTML(P_CON_ERR_SQL_NG)
        Exit Function
    End If
	
    '帳票用データ抽出 → ワークテーブルへINSERT
    
    '----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "WK_選択店舗", "企業CD", "店舗CD" _
	                                  ,xJoinSql, xItemKigyoL_CD, xItemKigyoL_NM, xItemKigyoR_NM, xItemTenpoNM, False) Then
		Exit Function
	End If
    
	apstrSQL = ""
    apstrSQL = apstrSQL & "INSERT INTO SVB_警告者一覧 "
    apstrSQL = apstrSQL & "			  (SESSIONID"
    apstrSQL = apstrSQL & "			, 作成日時 "
    apstrSQL = apstrSQL & "			, ｻｰﾊﾞｰ名 "
    apstrSQL = apstrSQL & "			, 企業CD"
    apstrSQL = apstrSQL & "			, 企業CDL"
    apstrSQL = apstrSQL & "			, 企業名称L"
    apstrSQL = apstrSQL & "			, 企業名称R"
    apstrSQL = apstrSQL & "			, 店舗CD"
    apstrSQL = apstrSQL & "			, 店舗名称"
    apstrSQL = apstrSQL & "			, 表示区分名称"
    apstrSQL = apstrSQL & " 		, 従業員CD"
    apstrSQL = apstrSQL & "			, 従業員区分"
    apstrSQL = apstrSQL & "			, 従業員区分名称"
    apstrSQL = apstrSQL & "			, 氏名"
    apstrSQL = apstrSQL & "			, 年月日"
    apstrSQL = apstrSQL & "			, 警告ｶﾃｺﾞﾘCD"
    apstrSQL = apstrSQL & "			, 警告ｶﾃｺﾞﾘ名称"
    apstrSQL = apstrSQL & "			, 警告CD"
    apstrSQL = apstrSQL & "			, 警告内容"
    apstrSQL = apstrSQL & "			, 期間"
    apstrSQL = apstrSQL & "			, 法令区分"
    apstrSQL = apstrSQL & "			, 勤怠使用区分"
    apstrSQL = apstrSQL & ") "
	
	If agintDispKbn = 0 Then
	'【シフト】
	    apstrSQL = apstrSQL & " SELECT '" & apstrSessionID & "'"
	    apstrSQL = apstrSQL & "		, '" & apstrSysDate & "'"
		apstrSQL = apstrSQL & "		, '" & cfGetServerName() & "'"
	    apstrSQL = apstrSQL & "		, シフト.企業CD"
		apstrSQL = apstrSQL & "		, " & xItemKigyoL_CD & " 企業CDL "                          '企業CDL
		apstrSQL = apstrSQL & "		, " & xItemKigyoL_NM & " 企業名称L "                        '企業名称L
		apstrSQL = apstrSQL & "		, " & xItemKigyoR_NM & " 企業名称R "                        '企業名称R
	    apstrSQL = apstrSQL & "		, シフト.店舗CD"
		apstrSQL = apstrSQL & "		, " & xItemTenpoNM & " 店舗名称 "
		select case agintDispKbn
		case 0 'シフト
	 		apstrSQL = apstrSQL & " , 'シフト'"
		case 1 '勤怠
	 		apstrSQL = apstrSQL & " , '勤怠'"
	 	case 2 'エラー
	 		apstrSQL = apstrSQL & " , 'エラー'"
		end select
	    apstrSQL = apstrSQL & " 	, CASE WHEN M_勤怠基本.勤怠使用区分 = 1 THEN シフト.社員CD ELSE M_社員.表示用社員CD END AS 従業員CD"
	    apstrSQL = apstrSQL & "		, M_社員.社員区分"
	    apstrSQL = apstrSQL & "		, CASE WHEN M_社員.社員区分 = 0 THEN '社員'"
	    apstrSQL = apstrSQL & "		       WHEN M_社員.社員区分 = 1 THEN 'パート'"
	    apstrSQL = apstrSQL & "		       ELSE 'アルバイト' END"
	    apstrSQL = apstrSQL & "		, M_社員.氏名"
	    apstrSQL = apstrSQL & "		, シフト.年月日"
	    apstrSQL = apstrSQL & " 	, MNT_警告カテゴリ.カテゴリCD"
	    apstrSQL = apstrSQL & "		, MNT_警告カテゴリ.カテゴリ名称"
	    apstrSQL = apstrSQL & " 	, シフト.警告CD"
	    apstrSQL = apstrSQL & "		, M_警告マスタ.警告内容 "
	    
	    if (agintSearch = 0) then
	    '日付指定
	    	apstrSQL = apstrSQL & " , '" & agstrNengetuFrom & "' as 期間 "
	    elseif (agintSearch = 1) then
	    '月度指定
			apstrSQL = apstrSQL & " , CASE WHEN M_社員.社員区分 = 0 THEN "
			apstrSQL = apstrSQL & " dbo.fn_GetGetsudoHanni2( '" & apstrGetudo & "', VM_店舗別勤怠設定.締日,   VM_店舗別勤怠設定.月度ﾌﾗｸﾞ) ELSE "
			apstrSQL = apstrSQL & " dbo.fn_GetGetsudoHanni2( '" & apstrGetudo & "', VM_店舗別勤怠設定.締日PA, VM_店舗別勤怠設定.月度ﾌﾗｸﾞPA) END AS 期間"
	    else
	    '範囲指定
			apstrSQL = apstrSQL & " , '" &  agstrNengetuFrom & agstrNengetuTo & "' as 期間 "
	    end if
	 	
	 	apstrSQL = apstrSQL & " ,0 as 法令区分 "
        apstrSQL = apstrSQL & " ,M_勤怠基本.勤怠使用区分"
	   
	    apstrSQL = apstrSQL & " FROM E_警告状態_シフト as シフト"
	    
	    apstrSQL = apstrSQL & " INNER JOIN M_社員 "
	    apstrSQL = apstrSQL & " ON  シフト.企業CD = M_社員.企業CD "
	    apstrSQL = apstrSQL & " AND シフト.社員CD = M_社員.社員CD "
	    
	    '店舗絞込み用のｻﾌﾞｸｴﾘ
		apstrSQL = apstrSQL & " INNER JOIN ("
		apstrSQL = apstrSQL &   cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 9, apstrBaseDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
		apstrSQL = apstrSQL & " ) WK_選択店舗 "
		apstrSQL = apstrSQL & " ON "
		apstrSQL = apstrSQL & "		シフト.企業CD = WK_選択店舗.企業CD  "
		apstrSQL = apstrSQL & "	AND	シフト.店舗CD = WK_選択店舗.店舗CD "	
	    
	    apstrSQL = apstrSQL & " LEFT JOIN M_警告マスタ "
	    apstrSQL = apstrSQL & " ON シフト.警告CD = M_警告マスタ.警告CD "
	    
	    apstrSQL = apstrSQL & " LEFT JOIN MNT_警告カテゴリ "
	    apstrSQL = apstrSQL & " ON M_警告マスタ.カテゴリCD = MNT_警告カテゴリ.カテゴリCD "

	    apstrSQL = apstrSQL & " LEFT JOIN VM_店舗別勤怠設定 "
	    apstrSQL = apstrSQL & " ON  シフト.企業CD = VM_店舗別勤怠設定.企業CD "
		apstrSQL = apstrSQL & " AND シフト.店舗CD = VM_店舗別勤怠設定.店舗CD "
    
    	apstrSQL = apstrSQL & " LEFT JOIN M_勤怠基本"
	    apstrSQL = apstrSQL & " ON M_勤怠基本.企業CD = シフト.企業CD "
    	
	 	apstrSQL = apstrSQL &  xJoinSql
		
	    'WHERE条件
	    if (agintSearch = 1) then
	    '月度指定
	 		apstrSQL = apstrSQL  & " WHERE CASE WHEN M_社員.社員区分 = 0 THEN "
			apstrSQL = apstrSQL  & " dbo.fn_GetGetsudo(シフト.年月日, VM_店舗別勤怠設定.締日,   VM_店舗別勤怠設定.月度ﾌﾗｸﾞ) ELSE "
			apstrSQL = apstrSQL  & " dbo.fn_GetGetsudo(シフト.年月日, VM_店舗別勤怠設定.締日PA, VM_店舗別勤怠設定.月度ﾌﾗｸﾞPA) END = '" & apstrGetudo & "'"
	    else
	  		apstrSQL = apstrSQL & " WHERE シフト.年月日 >= '" & agstrNengetuFrom & "'"
	 		apstrSQL = apstrSQL & " and   シフト.年月日 <= '" & agstrNengetuTo & "'"
	    end if
		apstrSQL = apstrSQL & " and シフト.年月日 >= '" & left(apstrSysDate,10) & "' "

		'従業員区分
		select case agintJugyoinKbn
		case 0 '社員
	 		apstrSQL = apstrSQL & " and   シフト.社員区分 = 0"
		case 1 'PA
	 		apstrSQL = apstrSQL & " and   シフト.社員区分 IN (1, 2)"
		end select
		
		'従業員CD
		if (agintJugyoinCd <> "") then
	 		apstrSQL = apstrSQL & " and   CASE WHEN M_勤怠基本.勤怠使用区分 = 1 THEN シフト.社員CD ELSE M_社員.表示用社員CD END = " & Clng(agintJugyoinCd)
		end if
		
		'警告表示条件
		apstrSQL = apstrSQL & " and   シフト.警告CD IN ("
		For xIdx = 0 To Ubound(aparrWarningCd)
			If xIdx <> 0 Then
				apstrSQL = apstrSQL & ", "
			End If
			apstrSQL = apstrSQL & aparrWarningCd(xIdx)
		Next
		apstrSQL = apstrSQL & " ) "
			
	Else
	'【勤怠】
	    apstrSQL = apstrSQL & " SELECT '" & apstrSessionID & "'"
	    apstrSQL = apstrSQL & "		, '" & apstrSysDate & "'"
		apstrSQL = apstrSQL & "		, '" & cfGetServerName() & "'"
	    apstrSQL = apstrSQL & "		, 勤怠.企業CD"
		apstrSQL = apstrSQL & "		, " & xItemKigyoL_CD & " 企業CDL "                          '企業CDL
		apstrSQL = apstrSQL & "		, " & xItemKigyoL_NM & " 企業名称L "                        '企業名称L
		apstrSQL = apstrSQL & "		, " & xItemKigyoR_NM & " 企業名称R "                        '企業名称R
	    apstrSQL = apstrSQL & "		, 勤怠.店舗CD"
	    apstrSQL = apstrSQL & "		, " & xItemTenpoNM & " 店舗名称 "
	    select case agintDispKbn
		case 0 'シフト
	 		apstrSQL = apstrSQL & " , 'シフト'"
		case 1 '勤怠
	 		apstrSQL = apstrSQL & " , '勤怠'"
	 	case 2 'エラー
	 		apstrSQL = apstrSQL & " , 'エラー'"
		end select
	    apstrSQL = apstrSQL & "		, CASE WHEN M_勤怠基本.勤怠使用区分 = 1 THEN 勤怠.社員CD ELSE M_社員.表示用社員CD END AS 従業員CD"
	    apstrSQL = apstrSQL & "		, M_社員.社員区分"
	    apstrSQL = apstrSQL & "		, CASE WHEN M_社員.社員区分 = 0 THEN '社員'"
	    apstrSQL = apstrSQL & "		       WHEN M_社員.社員区分 = 1 THEN 'パート'"
	    apstrSQL = apstrSQL & "		       ELSE 'アルバイト' END"
	    apstrSQL = apstrSQL & "		, M_社員.氏名"
	    apstrSQL = apstrSQL & "		, 勤怠.年月日"
	    apstrSQL = apstrSQL & " 	, MNT_警告カテゴリ.カテゴリCD"
	    apstrSQL = apstrSQL & "		, MNT_警告カテゴリ.カテゴリ名称"
	    apstrSQL = apstrSQL & " 	, 勤怠.警告CD"
	    apstrSQL = apstrSQL & "		, M_警告マスタ.警告内容 "
	    
	     if (agintSearch = 0) then
	    '日付指定
	    	apstrSQL = apstrSQL & " , '" & agstrNengetuFrom & "' as 期間 "
	    elseif (agintSearch = 1) then
	    '月度指定
			apstrSQL = apstrSQL & " , CASE WHEN M_社員.社員区分 = 0 THEN "
			apstrSQL = apstrSQL & " dbo.fn_GetGetsudoHanni2( '" & apstrGetudo & "', VM_店舗別勤怠設定.締日,   VM_店舗別勤怠設定.月度ﾌﾗｸﾞ) ELSE "
			apstrSQL = apstrSQL & " dbo.fn_GetGetsudoHanni2( '" & apstrGetudo & "', VM_店舗別勤怠設定.締日PA, VM_店舗別勤怠設定.月度ﾌﾗｸﾞPA) END AS 期間"
	    else
	    '範囲指定
			apstrSQL = apstrSQL & " , '" &  agstrNengetuFrom & agstrNengetuTo & "' as 期間 "
	    end if
	    
	 	apstrSQL = apstrSQL & " ,法令区分 "
        apstrSQL = apstrSQL & " ,M_勤怠基本.勤怠使用区分 "
	 	
	    apstrSQL = apstrSQL & " FROM B_警告状態_勤怠 as 勤怠 "
	    
	    apstrSQL = apstrSQL & " INNER JOIN M_社員 "
	    apstrSQL = apstrSQL & " ON  勤怠.企業CD = M_社員.企業CD "
	    apstrSQL = apstrSQL & " AND 勤怠.社員CD = M_社員.社員CD "
	    
	    '店舗絞込み用のｻﾌﾞｸｴﾘ
		apstrSQL = apstrSQL & " INNER JOIN ("
		apstrSQL = apstrSQL &   cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 9, apstrBaseDate, apstrReqSelKigyoCd, apstrReqSelTenpoCd)
		apstrSQL = apstrSQL & " ) WK_選択店舗 "
		apstrSQL = apstrSQL & " ON "
		apstrSQL = apstrSQL & "  勤怠.企業CD = WK_選択店舗.企業CD AND "
		apstrSQL = apstrSQL & "  勤怠.店舗CD = WK_選択店舗.店舗CD "	
	    
	    apstrSQL = apstrSQL & " LEFT JOIN M_警告マスタ "
	    apstrSQL = apstrSQL & " ON 勤怠.警告CD = M_警告マスタ.警告CD "
	    
	    apstrSQL = apstrSQL & " LEFT JOIN MNT_警告カテゴリ "
	    apstrSQL = apstrSQL & " ON M_警告マスタ.カテゴリCD = MNT_警告カテゴリ.カテゴリCD "

	    apstrSQL = apstrSQL & " LEFT JOIN VM_店舗別勤怠設定 "
	    apstrSQL = apstrSQL & " ON  勤怠.企業CD = VM_店舗別勤怠設定.企業CD "
		apstrSQL = apstrSQL & " AND 勤怠.店舗CD = VM_店舗別勤怠設定.店舗CD "	

        apstrSQL = apstrSQL & " LEFT JOIN M_勤怠基本"
	    apstrSQL = apstrSQL & " ON M_勤怠基本.企業CD = 勤怠.企業CD "
	    apstrSQL = apstrSQL &  xJoinSql
	    
	    'WHERE条件
	    if (agintSearch = 1) then
	    '対象月度
	 		apstrSQL = apstrSQL  & " WHERE CASE WHEN M_社員.社員区分 = 0 THEN "
			apstrSQL = apstrSQL  & " dbo.fn_GetGetsudo(勤怠.年月日, VM_店舗別勤怠設定.締日,   VM_店舗別勤怠設定.月度ﾌﾗｸﾞ) ELSE "
			apstrSQL = apstrSQL  & " dbo.fn_GetGetsudo(勤怠.年月日, VM_店舗別勤怠設定.締日PA, VM_店舗別勤怠設定.月度ﾌﾗｸﾞPA) END = '" & apstrGetudo & "'"
	    else
	  		apstrSQL = apstrSQL & " WHERE 勤怠.年月日 >= '" & agstrNengetuFrom & "'"
	 		apstrSQL = apstrSQL & " and   勤怠.年月日 <= '" & agstrNengetuTo & "'"
	    end if

		'従業員区分
		select case agintJugyoinKbn
		case 0 '社員
	 		apstrSQL = apstrSQL & " and   勤怠.社員区分 = 0"
		case 1 'PA
	 		apstrSQL = apstrSQL & " and   勤怠.社員区分 IN (1, 2)"
		end select

		'従業員CD
		if (agintJugyoinCd <> "") then
	 		apstrSQL = apstrSQL & " and   CASE WHEN M_勤怠基本.勤怠使用区分 = 1 THEN 勤怠.社員CD ELSE M_社員.表示用社員CD END = " & Clng(agintJugyoinCd)
		end if
		
		'表示区分判断(法令区分)
		If agintDispKbn = 2 Then
			apstrSQL = apstrSQL & " and   勤怠.法令区分 = 1 "
		End If
		
		'警告表示条件
		apstrSQL = apstrSQL & " and   勤怠.警告CD IN ("
		For xIdx = 0 To Ubound(aparrWarningCd)
			If xIdx <> 0 Then
				apstrSQL = apstrSQL & ", "
			End If
			apstrSQL = apstrSQL & aparrWarningCd(xIdx)
		Next
		apstrSQL = apstrSQL & " ) "
	End If

    objConn.EXECUTE apstrSQL,xCnt
    
    'HTML作成
    If Err <> 0 Then
    'ﾒｯｾｰｼﾞ表示
        Call csOutputLogTxt(Err.Number, "afMakeWk(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", Session("PROCID"))
        Call asErrorHTML(P_CON_ERR_SQL_NG)
        Exit Function
    End If
	
	If (xCnt = 0) Then	
        Call asErrorHTML(P_CON_ERR_SQL_DATA_NONE)
        Exit Function
	end if
	
	

    afMakeWk = True
    
end function

Function afCreateSQL()
'************************************************************************
'*	関数名			: Function afCreateSQL()
'*	機能概要		: 警告者一覧明細データ取得処理（apintMeisaiCnt, apstrMeisaiDataに取得）
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.9.10 新規作成 by 佐藤
'*	                : Rev 19.3.1  No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************
Dim xCnt

    '----------------------------------------------
    '　結果表示処理
    '----------------------------------------------
    apstrSQL = ""
    apstrSQL = apstrSQL & "SELECT "
    apstrSQL = apstrSQL & "		従業員CD"
    apstrSQL = apstrSQL & "		,氏名"
    apstrSQL = apstrSQL & "		,年月日"
    apstrSQL = apstrSQL & "		,警告内容"
    apstrSQL = apstrSQL & "		,期間 "
    apstrSQL = apstrSQL & "		,勤怠使用区分 "
    
    apstrSQL = apstrSQL & " FROM SVB_警告者一覧 "
    apstrSQL = apstrSQL & "WHERE SESSIONID = '" & apstrSessionID & "' "
    apstrSQL = apstrSQL & "AND 作成日時 = '" & apstrSysDate & "' "
    apstrSQL = apstrSQL & "AND ｻｰﾊﾞｰ名 = '" & cfGetServerName() & "' "
	apstrSQL = apstrSQL & " and (RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4)) = " & apstrSelectTenpoCd
	If apintHyojijun = P_CON_JUGYOINJUN Then
 '【従業員順に表示】
 		apstrSQL = apstrSQL & " and 従業員CD = " & CLng(apstrSelectJugyoinCd)
 	End If
 	apstrSQL = apstrSQL & " ORDER BY "
 	apstrSQL = apstrSQL & "      CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END "
 	apstrSQL = apstrSQL & "     ,店舗CD "
 	If apintHyojijun = P_CON_JUGYOINJUN Then
 '【従業員順に表示】
 		apstrSQL = apstrSQL & "     , 従業員区分"
 		apstrSQL = apstrSQL & "     , 従業員CD"
 		apstrSQL = apstrSQL & "     , 年月日"
 		apstrSQL = apstrSQL & "     , 警告CD"
 	Else
 '【対象期間順に表示】
 		apstrSQL = apstrSQL & "     , 年月日"
 		apstrSQL = apstrSQL & "     , 従業員区分"
 		apstrSQL = apstrSQL & "     , 従業員CD"
 		apstrSQL = apstrSQL & "     , 警告CD"

 	End If

	If (Request.ServerVariables("SERVER_NAME") = "cos100") Then
		Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Debug", apstrPgID)
	End If
	
    '明細の場合ﾃﾞｰﾀを取得
    Select Case cfMkArraySearchData(apstrSQL, apintMeisaiCnt, apstrMeisaiData, False)
    Case SQL_DATA_NONE
    'データ無し処理
        Call asErrorHTML(P_CON_ERR_SQL_DATA_NONE)
        Exit Function
    Case SQL_NG
    'DBエラー時処理
        Call asErrorHTML(P_CON_ERR_SQL_NG)
        Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", apstrPgID)
        Exit Function
    End Select

    afCreateSQL = True


End function


Function afGetTenpoData()
'************************************************************************
'*	関数名			: Function afGetTenpoData()
'*	機能概要		: 明細の店舗セレクトボックス内容の取得処理（apstrSelTenpoDataAll、apstrSelectTenpoCdに取得）
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.9.10 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult
Dim xNoDataFlg
Dim xTenpoIdx
Dim xIdx
	
	afGetTenpoData = false
	
	'全店舗を取得してセットする
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 表示企業CD"
	xSql = xSql & ",表示店舗CD"
	xSql = xSql & ",表示名称"
	xSql = xSql & ",CASE WHEN wk警告者一覧.店舗CD is null then 0 else 1 end " 
	If apintHyojijun = P_CON_JUGYOINJUN Then
  '【従業員順に表示】
		xSql = xSql & ",ISNULL(従業員CD, 0)"
	Else
  '【対象期間順に表示】
  		xSql = xSql & ",0"
	End If
	xSql = xSql & ",表示順"
	xSql = xSql & "  FROM " & cfGetTargetMasterTableName(apintFcKbn)
	xSql = xSql & "  LEFT JOIN (" 
	If apintHyojijun = P_CON_JUGYOINJUN Then
  '【従業員順に表示】
		xSql = xSql & " select 企業CD,店舗CD,従業員CD from SVB_警告者一覧"
		xSql = xSql & " where SESSIONID  = '" & apstrSessionID & "'"
		xSql = xSql & " and 作成日時 = '" & apstrSysDate & "' "
    	xSql = xSql & " and ｻｰﾊﾞｰ名 = '" & cfGetServerName() & "' "
		xSql = xSql & " GROUP BY 企業CD,店舗CD,従業員CD"
	Else
  '【対象期間順に表示】
		xSql = xSql & " select 企業CD,店舗CD from SVB_警告者一覧" 
		xSql = xSql & " where SESSIONID  = '" & apstrSessionID & "'" 
		xSql = xSql & " and 作成日時 = '" & apstrSysDate & "' "
    	xSql = xSql & " and ｻｰﾊﾞｰ名 = '" & cfGetServerName() & "' "
		xSql = xSql & " GROUP BY 企業CD,店舗CD"
	End If
	xSql = xSql & ") wk警告者一覧"
	xSql = xSql & " on   表示企業CD = wk警告者一覧.企業CD "
	xSql = xSql & " and  表示店舗CD = wk警告者一覧.店舗CD "
	
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngLogonKigyoCd
	If apintFcKbn = "3" Then
		xSql = xSql & " AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrSvrUserId & "'"
	End If
	xSql = xSql & " AND 表示切替日 >= '" & apstrBaseDate & "'"
	If apstrReqSelKigyoCd <> "0" Then
		xSql = xSql & " AND 表示企業CD = " & apstrReqSelKigyoCd
	End If
	If apstrReqSelTenpoCd <> "0" Then
		xSql = xSql & " AND 表示順 = " & apstrReqSelTenpoCd
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & " 表示順"
	
	If apintHyojijun = P_CON_JUGYOINJUN Then
  '【従業員順に表示】
		xSql = xSql & ",従業員CD"
	End if
	If (Request.ServerVariables("SERVER_NAME") = "cos100") Then
		Call csOutputLogTxt(Err.Number, "afGetTenpoData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Debug", apstrPgID)
	End If
	
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrSelTenpoDataAll,false)
	select case xResult
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetTenpoData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		asErrorHTML(P_CON_ERR_SQL_NG)	
		exit function	
	case SQL_DATA_NONE
		asErrorHTML(P_CON_ERR_SQL_DATA_NONE)
		exit function
	end select
	
	'該当データ捜索の処理
	xNoDataFlg = True
	xTenpoIdx = ""
	For xIdx = 0 To UBound(apstrSelTenpoDataAll, 2)
		If (Cint(apstrSelTenpoDataAll(3, xIdx)) = 1) Then
			xNoDataFlg = False
			'先頭データの店舗CDを設定(初回)
			If apstrSelectTenpoCd = "" Then
				apstrSelectTenpoCd = Right("00000000" & apstrSelTenpoDataAll(0,xIdx), 8) & Right("0000" & apstrSelTenpoDataAll(1,xIdx), 4)
			End If
		End If
		If apstrSelectTenpoIdx = "" Then
			If apstrSelectTenpoCd <> "" And Right("00000000" & apstrSelTenpoDataAll(0,xIdx), 8) & Right("0000" & apstrSelTenpoDataAll(1,xIdx), 4) = apstrSelectTenpoCd Then
				xTenpoIdx = CStr(apstrSelTenpoDataAll(5,xIdx))
			End If
		Else
			If CStr(apstrSelTenpoDataAll(5,xIdx)) = apstrSelectTenpoIdx Then
				'画面遷移時は、引き継いだ現在店舗の店舗CDを設定(上書)
				apstrSelectTenpoCd = Right("00000000" & apstrSelTenpoDataAll(0,xIdx), 8) & Right("0000" & apstrSelTenpoDataAll(1,xIdx), 4)
			End If
		End If
	Next
	If xNoDataFlg Then
		'該当データなし
		asErrorHTML(P_CON_ERR_SQL_DATA_NONE)
		exit function
	End If
	If apstrSelectTenpoIdx = "" Then
		apstrSelectTenpoIdx = xTenpoIdx
	End If
	
	
	apintTenpoCntAll = xCnt -1
	
	'ｼﾞｰ・ｻﾞｰの場合は表示企業名称を取得
	if cint(apintFcKbn) = 1 or cint(apintFcKbn) = 2 then
		If Not(afGetKigyoNm(left(apstrSelectTenpoCd, 8))) then
			exit function
		end if
	end if
	
	afGetTenpoData = true
end function

Function afGetJugyoinData()
'************************************************************************
'*	関数名			: Function afGetJugyoinData()
'*	機能概要		: 明細の従業員セレクトボックス内容の取得処理（apstrSelJugyoinData、apstrSelectJugyoinCdに取得）
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.9.10 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult

	
	afGetJugyoinData = false

	'SQL作成
	xSql = "SELECT"
	xSql = xSql & " 従業員CD"
	xSql = xSql & ",氏名"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & " FROM SVB_警告者一覧"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " AND 企業CD = " & Left(apstrSelectTenpoCd, 8)
	xSql = xSql & " AND 店舗CD = " & Right(apstrSelectTenpoCd, 4)
	'表示区分
	Select case agintDispKbn
	Case 0
		'シフト
		xSql = xSql & " and 年月日 >= '" & left(apstrSysDate,10) & "'"
	Case 1
		'勤怠
	Case 2
		'エラー
		xSql = xSql & " and 法令区分 = 1"
	End select
	xSql = xSql & " GROUP BY 企業CD,店舗CD, 従業員CD,氏名"
	xSql = xSql & " ORDER BY 従業員CD"
	
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xCnt,apstrSelJugyoinData,false)
	select case xResult
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetJugyoinData(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		asErrorHTML(P_CON_ERR_SQL_NG)	
		exit function	
	case SQL_DATA_NONE
		apintJugyoinCnt = -1
		apstrSelectJugyoinCd = 0
		afGetJugyoinData = true
		exit function
	end select
	
	apintJugyoinCnt = xCnt -1
	
	if (apstrSelectJugyoinCd = "") then
		apstrSelectJugyoinCd = apstrSelJugyoinData(0,0)
	end if
	
	if (agintJugyoinCd <> "") then
%>

<script language="javascript">
<!--
	$("#idJyugyoinName").text('<%= apstrSelJugyoinData(1,0) %>');
//-->
</script>
<%	
	end if
	afGetJugyoinData = true
	
end function



Function afExecutePreview()
'************************************************************************
'*  関数名　　　: Function afExecutePreview()
'*  機能概要　　: プレビュー実行
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　:
'*  更新履歴　	: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xData()
	Dim objSvfAccessor
	Dim xWhichRpt
	
'On Error Resume Next
	
	afExecutePreview = False

'--------------------------------------------------------
	' ワーク抽出ＳＱＬ構築
	' 【注意】
	'   ワーク抽出SQLはSVFに渡すため、パラメータクエリを使わない。
	'   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
	'--------------------------------------------------------

	'CSVデータ抽出用SQL
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "       * "
	If agintSearch = 0 Then
	    '日付指定
	   	xSql = xSql & " , '"& agstrNengetuDispF &"' AS 対象期間 "
	ElseIf agintSearch = 1 Then
	    '月度指定
			xSql = xSql & " ,'" & agstrNengetuDispF & "'"
			xSql = xSql & "+'['+LEFT(期間,4)+'年'+SUBSTRING(期間,6,2)+'月'+SUBSTRING(期間,9,2)+'日～'"
			xSql = xSql & "+SUBSTRING(期間,11,4)+'年'+SUBSTRING(期間,16,2)+'月'+SUBSTRING(期間,19,2)+'日]' AS 対象期間"
	Else
		'範囲指定
	   	xSql = xSql & " , '"& agstrNengetuDispF &"　～　" & agstrNengetuDispT & "' AS 対象期間 "
    End If
	xSql = xSql & "  ,RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8)"
    xSql = xSql & "+ RIGHT('0000' + CONVERT(VARCHAR,[店舗CD]), 4)"
    xSql = xSql & " AS 改ページキー "
	xSql = xSql & " FROM"
	xSql = xSql & "   SVB_警告者一覧 "
	xSql = xSql & " WHERE"
	xSql = xSql & "   SESSIONID = '" & Session.sessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND ｻｰﾊﾞｰ名 = '" & cfGetServerName() & "'"
	If  apstrPhase = "7" Then
  '【選択データ出力ボタン】
  		xSql = xSql & " AND RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8)"
    	xSql = xSql & "   + RIGHT('0000' + CONVERT(VARCHAR,[店舗CD]), 4) = " & apstrSelectTenpoCd
		If apintHyojijun = P_CON_JUGYOINJUN  Then
	  '【従業員順に表示】
 		xSql = xSql & " AND 従業員CD = " & CLng(apstrSelectJugyoinCd)
	 	End If
	End If
	xSql = xSql & " ORDER BY "
 	xSql = xSql & "      CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END "
 	xSql = xSql & "     ,店舗CD "
 	If apintHyojijun = P_CON_JUGYOINJUN Then
 '【従業員順に表示】
 		xSql = xSql & "     , 従業員区分"
 		xSql = xSql & "     , 従業員CD"
 		xSql = xSql & "     , 年月日"
 		xSql = xSql & "     , 警告CD"
 	Else
 '【対象期間順に表示】
 		xSql = xSql & "     , 年月日"
 		xSql = xSql & "     , 従業員区分"
 		xSql = xSql & "     , 従業員CD"
 		xSql = xSql & "     , 警告CD"
 	End If

	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
			'SQLエラー
			Call csOutputLogTxt(Err.Number, "afExecutePreview(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			asErrorHTML(P_CON_ERR_SQL_NG)	
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			asErrorHTML(P_CON_ERR_SQL_DATA_NONE)
			Exit Function
	End Select

	'--------------------------------------------------------
	' 帳票出力処理実行
	'--------------------------------------------------------
	Set objSvfAccessor = New SvfAccessor
	objSvfAccessor.pLayoutFileName = apstrPdfType & ".xml"
	objSvfAccessor.pSql = xSql
	objSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	objSvfAccessor.AddItemAssign "選択警告表示条件", apstrWarningName

	apstrPdfName = objSvfAccessor.Execute()
	xWhichRpt = CInt(Request.QueryString("cboReport"))
	Call csOutputLogDebug("asMain_Preview(preview_ajax.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, False)
	Set objSvfAccessor = Nothing

	If apstrPdfName = "" Then
		'出力エラー
		asErrorHTML(P_CON_ERR_SQL_NG)	
		Call csInsErrRepLog(err.Description,err.number)
		Call csInsErrLog(1,err.Description)
		Exit Function
	Else
		'正常終了

	End If
	
	afExecutePreview = True
End Function


Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*	関数名			: Function afGetKigyoNm(xKigyoCd)
'*	機能概要		: 企業名取得(ｼﾞｰ・ｻﾞｰのみ)（apstrDispKigyoNmに取得）
'*	引数			: xKigyoCd:企業CD
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.9.10 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
	
	'初期化
	afGetKigyoNm = false
	
	xSql = "SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & CLng(xKigyoCd)
	
	'SQL実行
	select case cfMkArraySearchData(xSql,xCnt,xData,false)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetKigyoNm(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", apstrPgID)
		asErrorHTML(P_CON_ERR_SQL_NG)
		exit function
	case SQL_DATA_NONE
		asErrorHTML(P_CON_ERR_SQL_DATA_NONE)
		exit function
	end select
	
	apstrDispKigyoNm = xData(0,0)
	
	afGetKigyoNm = true
End Function

'**********************************************************************************************************************
'*	ＨＴＭＬ作成部
'**********************************************************************************************************************


Sub asMakeMeisaiHTML()
'************************************************************************
'*	関数名			: Sub asMakeMeisaiHTML()
'*	機能概要		: 明細HTML作成
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.9.10 新規作成 by 佐藤
'************************************************************************
Dim xYearF
Dim xMonthF
Dim xDayF
Dim xYearT
Dim xMonthT
Dim xDayT
Dim xUrl

	'個別JavaScript読み込み
	Call asCreateJavascriptForMeisai
%>
<form name="frmMeisai">
<%

	select case apstrPhase
	case "1", "2", "3", "4", "5"
		'-- hidden項目セット（バッチ処理）
		Call asSetHidden
		%>
		</form>
		<%
		exit sub
		
	case else
		'検索条件部作成
		Call asMakeKensakuInfoHTML
		%>
		<br>
		<div id="divMeisaiTable">
		<%
		'明細部
		Call asMakeMeisaiHTMLDetail()
		%>
		</div>
	<%	
	end select
	%>
</form>
<%
	'画面遷移用パラメータ取得
	Call apPageInfomation.SetItem("KikanJyoken", agintSearch)
	Call apPageInfomation.SetItem("FromY", Request("YearF"))
	Call apPageInfomation.SetItem("FromM", Request("MonthF"))
	Call apPageInfomation.SetItem("FromD", Request("DayF"))
	Call apPageInfomation.SetItem("ToY", Request("YearT"))
	Call apPageInfomation.SetItem("ToM", Request("MonthT"))
	Call apPageInfomation.SetItem("ToD", Request("DayT"))
	Call apPageInfomation.SetItem("Kigyo", apstrReqSelKigyoCd)
	Call apPageInfomation.SetItem("Tenpo", apstrReqSelTenpoCd)
	Call apPageInfomation.SetItem("ShowShainKbn", agintJugyoinKbn)
	Call apPageInfomation.SetItem("ShainCd", agintJugyoinCd)
	Call apPageInfomation.SetItem("DispKbn", agintDispKbn)
	Call apPageInfomation.SetItem("TenpoName", apstrSelectTenpoIdx)
	Call apPageInfomation.SetItem("JyugyoinName", CLng(apstrSelectJugyoinCd))
	
	xUrl = "/aspit/food/tb/tbr25" & apintFcKbn & "/default.asp"
	xYearF  = left(agstrNengetuFrom,4)
	xMonthF = mid(agstrNengetuFrom,6,2)
	xDayF   = right(agstrNengetuFrom,2)
	xYearT  = left(agstrNengetuTo,4)
	xMonthT = mid(agstrNengetuTo,6,2)
	xDayT   = right(agstrNengetuTo,2)
	
	'画面遷移用フォームのパラメータ更新
%>
<script Language="JavaScript">
<!--
	frmMovePage.hidFromY.value = "<% = xYearF %>";
	frmMovePage.hidFromM.value = "<% = xMonthF %>";
	frmMovePage.hidFromD.value = "<% = xDayF %>";
	frmMovePage.hidToY.value = "<% = xYearT %>";
	frmMovePage.hidToM.value = "<% = xMonthT %>";
	frmMovePage.hidToD.value = "<% = xDayT %>";
	frmMovePage.hidKigyoCd.value = "<% = apstrReqSelKigyoCd %>";
	frmMovePage.hidTenpo.value = "<% = apstrReqSelTenpoCd %>";
	frmMovePage.hidShainKbn.value = "<% = cfIIf(agintJugyoinKbn = 2, 9, agintJugyoinKbn) %>";<%' ←勤怠一覧表用に変換 %>
	frmMovePage.hidShainCd.value = "<% = agintJugyoinCd %>";
	frmMovePage.hidCurrentTenpo.value = "<% = apstrSelectTenpoIdx %>";
	frmMovePage.hidCurrentShainCd.value = "<% = CLng(apstrSelectJugyoinCd) %>";
	frmMovePage.hidBackInfo.value = "<% = apPageInfomation.GetStringPageInfo() %>";
-->
</script>
<%
End Sub


Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名      : Sub asMakeKensakuInfoHTML()
'*  機能概要    : 明細HTML作成(検索条件表示部)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.9.10 新規作成 by 佐藤
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim xNextKeyCd						'前のデータのキーCD
Dim xPrevKeyCd						'次のデータのキーCD
Dim xStyleVisibility_PrevButton		'前のデータボタンの表示スタイル
Dim xStyleVisibility_NextButton		'次のデータボタンの表示スタイル
Dim xStyleDisplay_ButtonArea		'ボタン領域の表示スタイル
Dim xClass_AllSelectButtonArea	'全データ出力・選択データ出力ボタンの表示スタイル
Dim xClass_DataButtonArea		'データ出力ボタンの表示スタイル

Dim xDispKikan						'対象期間
Dim xJKubunNm						'従業員区分名
Dim xstrDispKbnNm					'表示区分名

Dim xKikanF		'期間FROM
Dim xKikanT		'期間TO
Dim xVal		'企業CD8桁+店舗CD4桁
Dim xValBefore	'企業CD8桁+店舗CD4桁
Dim xIdx		'ループINDEX

	
	'前のデータ/次のデータボタン表示制御
	Call asGetPrevKeyCdAndNextKeyCd(xPrevKeyCd, xNextKeyCd)
	'初期化
	xStyleVisibility_PrevButton = "hidden"
	xStyleVisibility_NextButton = "hidden"
	xStyleDisplay_ButtonArea = "display:none;"
	xClass_AllSelectButtonArea = "nodisp"
	xClass_DataButtonArea = ""
	
	if (xPrevKeyCd <> "") then
		'「前のデータ」を表示
		xStyleVisibility_PrevButton = "visible"
	end if
	if (xNextKeyCd <> "") then
		'「次のデータ」を表示
		xStyleVisibility_NextButton = "visible"
	end if
	'いずれかのボタンが表示されている場合はボタン領域を表示
	if xStyleVisibility_PrevButton = "visible" or xStyleVisibility_NextButton = "visible" then
		xStyleDisplay_ButtonArea = "display:block;"
		xClass_AllSelectButtonArea = ""
		xClass_DataButtonArea = "nodisp"
	end if
	
	'明細表示データがない場合は、データ出力・全データ出力・選択データ出力ボタンを表示しない
	if apintMeisaiCnt = 0 Then
		xClass_AllSelectButtonArea = "nodisp"
		xClass_DataButtonArea = "nodisp"
	end if
	
	'対象期間の表示情報取得
	if (agintSearch = 0) then
		'日付指定
		xDispKikan = agstrNengetuDispF & "(" & WeekDayName(Weekday(agstrNengetuDispF), True) & ")"
	elseif (agintSearch = 1) then
		'月度指定
		if (Cint(apintMeisaiCnt) = 0) then
			xDispKikan = agstrNengetuDispF
		else
			agstrNengetuFrom = left(apstrMeisaiData(P_CON_COL_KIKAN, 0),10)
			agstrNengetuTo = right(apstrMeisaiData(P_CON_COL_KIKAN, 0),10)
			
			xKikanF = left(agstrNengetuFrom,4) & "年" & mid(agstrNengetuFrom,6,2) & "月" & right(agstrNengetuFrom,2) & "日"
			xKikanT = left(agstrNengetuTo,4) & "年" & mid(agstrNengetuTo,6,2) & "月" & right(agstrNengetuTo,2) & "日"
			
			xDispKikan = agstrNengetuDispF & "　" & xKikanF & "～" & xKikanT
		end if
	else
		'範囲指定
		xDispKikan = agstrNengetuDispF & "～" & agstrNengetuDispT
	end if

	'従業員区分名の取得
	if (agintJugyoinKbn = 0) then
		'社員
		xJKubunNm = "社員"
	elseif (agintJugyoinKbn = 1) then
		'PA
		xJKubunNm = "PA"
	else
		'全て
		xJKubunNm = "全員"
	end if
	
	'表示区分名の取得
	if (agintDispKbn = 0) then
		'シフト
		xstrDispKbnNm = "シフト"
	elseif (agintDispKbn = 1) then
		'勤怠
		xstrDispKbnNm = "勤怠"
	else
		'エラー
		xstrDispKbnNm = "エラー"
	end if

%>
	<%' ページ遷移用hidden %>
	<input type="hidden" name="hidNextCd" value="<%=xNextKeyCd%>">
	<input type="hidden" name="hidBackCd" value="<%=xPrevKeyCd%>">
<div id="divMeisai_jouken" style="width:740px;">
	<br>
	<%' 前のデータ / 次のデータ ボタン %>
	<table style="<%=xStyleDisplay_ButtonArea%>">
		<tr>
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button img_left" id="btnPrevData" alt="前のデータ"
				     onclick="asjBtnMovePage('0','<%=apintHyojijun%>');" style="visibility:<%=xStyleVisibility_PrevButton%>" />
			</td>  
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button img_right" id="btnNextData" alt="次のデータ"
				     onclick="asjBtnMovePage('1','<%=apintHyojijun%>');" style="visibility:<%=xStyleVisibility_NextButton%>" />
			</td>
		</tr>
	</table>
	
	<%' 検索条件表示部 %>
	<div class="divMeisaiFrame">
		<table class="tbl_link">
		<colgroup>
			<col width="80px">
			<col width="350px">
		</colgroup>
		<tr>
			<td>対象期間</td>
			<td>：&nbsp;&nbsp;<%=xDispKikan %></td>
		</tr>
		
		<%
		if (cint(apintFcKbn) = 1 or cint(apintFcKbn) = 2) then
			'FCｼﾞｰ・ｻﾞｰ時、企業名を表示する
		%>
		<tr>
			<td><% = cfIIf(cint(apintFcKbn) = 1, "企業名(R)", "企業名(E)") %></td>
			<td colspan="3">：&nbsp;&nbsp;<%=apstrDispKigyoNm%></td>
		</tr>
		<%
		end if
		%>
		<%
		if (apintTenpoKbn = CON_TENPO) then
			'店舗ログイン時
		%>
		<input type="hidden" id="selTenpo_meisai" name="selTenpoMeisai" value="<%=Right("00000000" & apstrSelTenpoDataAll(0,xIdx), 8) & Right("0000" & apstrSelTenpoDataAll(1,xIdx), 4)%>">
		<%
		else
			'店舗ログイン時以外
		%>
		<tr>
			<td>店舗名</td>
			<td colspan="3">
				：&nbsp;
				<%
				if (apstrReqSelTenpoCd = "0") then
					'店舗名：選択無し時⇒セレクト表示
				%>
				<select id="selTenpo_meisai" name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
					<%
					For xIdx = 0 to apintTenpoCntAll
						'企業CD8桁+店舗CD4桁
						xVal = Right("00000000" & apstrSelTenpoDataAll(0,xIdx), 8) & Right("0000" & apstrSelTenpoDataAll(1,xIdx), 4)
						
						if (xValBefore <> xVal) then
							if  (cstr(apstrSelectTenpoCd) = cstr(xVal)) then
					%>
					<option value="<% = xVal %>" selected><%=apstrSelTenpoDataAll(2, xIdx)%></option>
					<%
							else
					%>
					<option value="<%= xVal%>"><%=apstrSelTenpoDataAll(2, xIdx)%></option>
					<%
							end if
							
							xValBefore = Right("00000000" & apstrSelTenpoDataAll(0,xIdx), 8) & Right("0000" & apstrSelTenpoDataAll(1,xIdx), 4)
						end if
					next
					%>
				</select>
				<%
				else
					'店舗名：選択あり時⇒ラベル表示
				%>
				<%=apstrSelTenpoDataAll(2, 0) %>
				<input type="hidden" id="selTenpo_meisai" name="selTenpoMeisai" value="<%=Right("00000000" & apstrSelTenpoDataAll(0,xIdx), 8) & Right("0000" & apstrSelTenpoDataAll(1,xIdx), 4)%>">
				<%=xJKubunNm %>
				<%
				end if
				%>
			</td>
		</tr>
		<%
		end if
		%>
		<tr>
			<td>従業員区分</td>
			<td>：&nbsp;&nbsp;<%=xJKubunNm %></td>
			<%
			if (agintJugyoinCd <> "") then
				'選択ありの場合はラベル表示
			%>
			<td>従業員</td>
			<td>：&nbsp;&nbsp;
				<%
				If apintJugyoinCnt >= 0 Then
					Response.Write apstrSelJugyoinData(1, 0)
				End If
				%>
			</td>
			<%
			else
				if apintHyojijun = P_CON_JUGYOINJUN then
	 			 '【従業員順に表示】：セレクト表示
			%>
			<td>従業員</td>
			<td colspan="3">
				：&nbsp;
				<%
				If apintJugyoinCnt >= 0 Then
				%>
				<select id="selJugyoin" name="selJugyoin" style="width:170px;" onchange="asjSelMeisaiJugyoinChange(this.value)">
					<%
					for xIdx = 0 to apintJugyoinCnt
						if  (Clng(apstrSelectJugyoinCd) = Clng(apstrSelJugyoinData(0,xIdx))) then
					%>
					<option value="<%= apstrSelJugyoinData(0,xIdx)%>" selected><%=apstrSelJugyoinData(1, xIdx)%></option>
					<%
						else
					%>
					<option value="<%= apstrSelJugyoinData(0,xIdx)%>"><%=apstrSelJugyoinData(1, xIdx)%></option>
					<%
						end if
					next
					%>
				</select>
				<%
				Else
				%>
				<select id="selJugyoin" name="selJugyoin" style="width:170px;">
					<option value=""></option>
				</select>
				<%
				End If
				%>
			</td>
			<%
				end if
			end if
			%>
		</tr>
		<tr>
			<td>表示区分</td>
			<td colspan="3">：&nbsp;&nbsp;<%=xstrDispKbnNm%></td>
		</tr>
		<tr>
			<td>警告表示条件</td>
			<td colspan="3">：&nbsp;&nbsp;<%=apstrWarningName%></td>
		</tr>
		</table>
	</div>
	
	<%' 全データ出力ボタン / 選択データ出力ボタン %>
	<table style="margin-top: 5px;">
		<tr>
			<!-- 全データ出力 -->
			<td class="<%=xClass_AllSelectButtonArea%>">
				<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="全データ出力"
				onclick="asjOutputDataExecute(6);" />
			</td>
			<!-- 選択データ出力 -->
			<td class="<%=xClass_AllSelectButtonArea%>" style="padding-left: 5px;">
				<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnOutPDF" alt="選択データ出力"
				onclick="asjOutputDataExecute(7);" />
			</td>
			<!-- データ出力 -->
			<td class="<%=xClass_DataButtonArea%>">
				<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnOutPDFTenpo" alt="データ出力"
				onclick="asjOutputDataExecute(6)" />
			</td>
		</tr>
	</table>
	<!-- 引継用隠し項目 -->
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSysDate%>">
	<input type="hidden" name="hidselMeisaiTenpo">
	<input type="hidden" name="hidselMeisaiJugyoin">
	<input type="hidden" id="hidErr" value="">

<%
end sub

Sub asGetPrevKeyCdAndNextKeyCd(ByRef rPrevKeyCd, ByRef rNextKeyCd)
'************************************************************************
'*	関数名			: Sub asGetPrevKeyCdAndNextKeyCd
'*	機能概要		: 前のデータ、前のデータのキーCD取得
'*	引数			: rPrevKeyCd:前のデータのキーCD(OUT)
'*					: rNextKeyCd:次のデータのキーCD(OUT)
'*	備考			: 対象期間順の場合、キーCDは企業CD8桁+店舗CD4桁
'*					: 従業員順の場合、キーCDは企業CD8桁+店舗CD4桁+従業員CD8桁
'*  更新履歴		: Rev 12.9.10 新規作成 by 吉村
'************************************************************************
Dim xTmpCd
Dim xIdxAll
Dim xIdxAll2

	If apintHyojijun = P_CON_JUGYOINJUN Then
  '【従業員順に表示】
		'店舗セレクトボックスの現在選択されているデータ位置を取得
		For xIdxAll = 0 To apintTenpoCntAll
			'企業CD8桁+店舗CD4桁
			xTmpCd = Right("00000000" & apstrSelTenpoDataAll(0, xIdxAll), 8) & Right("0000" & apstrSelTenpoDataAll(1, xIdxAll), 4)
			
			If  (CStr(apstrSelectTenpoCd) = CStr(xTmpCd)) and (Clng(apstrSelectJugyoinCd) = Clng(apstrSelTenpoDataAll(4, xIdxAll))) Then
				
				'前のデータ
				For xIdxAll2 = xIdxAll - 1 To 0 step -1
					if (apstrSelTenpoDataAll(3, xIdxAll2) = "1") then
						'該当データありの企業CD+店舗CD+従業員CD
						rPrevKeyCd = Right("00000000" & apstrSelTenpoDataAll(0, xIdxAll2), 8) & Right("0000" & apstrSelTenpoDataAll(1, xIdxAll2), 4) & Right("00000000" & apstrSelTenpoDataAll(4, xIdxAll2),8)'xIdxAll2
						exit for
					end if
				Next
				
				'次のデータ
				For xIdxAll2 = xIdxAll + 1 To apintTenpoCntAll
					if (apstrSelTenpoDataAll(3, xIdxAll2) = "1") then
						'該当データありの企業CD+店舗CD+従業員CD
						rNextKeyCd = Right("00000000" & apstrSelTenpoDataAll(0, xIdxAll2), 8) & Right("0000" & apstrSelTenpoDataAll(1, xIdxAll2), 4) & Right("00000000" & apstrSelTenpoDataAll(4, xIdxAll2),8) 'xIdxAll2
						exit for
					end if
				Next
				
				Exit Sub
			End If
		Next
		
		
	Else
  '【対象期間順に表示】
  		'店舗セレクトボックスの現在選択されているデータ位置を取得
		For xIdxAll = 0 To apintTenpoCntAll
			'企業CD8桁+店舗CD4桁
			xTmpCd = Right("00000000" & apstrSelTenpoDataAll(0, xIdxAll), 8) & Right("0000" & apstrSelTenpoDataAll(1, xIdxAll), 4)
			
			If CStr(xTmpCd) = CStr(apstrSelectTenpoCd) Then
				'前のデータ
				For xIdxAll2 = xIdxAll - 1 To 0 step -1
					if (apstrSelTenpoDataAll(3, xIdxAll2) = "1") then
						'該当データありの企業CD+店舗CD
						rPrevKeyCd = Right("00000000" & apstrSelTenpoDataAll(0, xIdxAll2), 8) & Right("0000" & apstrSelTenpoDataAll(1, xIdxAll2), 4)
						exit for
					end if
				Next
				
				'次のデータ
				For xIdxAll2 = xIdxAll + 1 To apintTenpoCntAll
					if (apstrSelTenpoDataAll(3, xIdxAll2) = "1") then
						'該当データありの企業CD+店舗CD
						rNextKeyCd = Right("00000000" & apstrSelTenpoDataAll(0, xIdxAll2), 8) & Right("0000" & apstrSelTenpoDataAll(1, xIdxAll2), 4)
						exit for
					end if
				Next
				
				Exit Sub
			End If
		Next
	End If
End Sub

Sub asMakeMeisaiHTMLDetail()
'************************************************************************
'*	関数名			: Sub asMakeMeisaiHTMLDetail()
'*	機能概要		: 明細HTML作成(明細表部分)
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.9.10 新規作成 by 佐藤
'*	                : Rev 19.3.1  No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************
Dim xIdx
Dim xkeepHedderInfo
Dim xintLinkVisible
    xintLinkVisible = 1

	If agintDispKbn = 1 Or agintDispKbn = 2 Then
	%>
	<span id="idLinkTBR020" class="forLinkText right nodisp" onclick="afMoveKintaiIchiranhyou();">勤怠一覧表</span>
	<%
	End If
	%>
	<table width="740px" class="tbl_radius tbl_shadow tbl_center">
	<colgroup>
		<col width="230px" />
		<col width="500px" />
	</colgroup>
	<% 'タイトル部 %>
	<tr>
		<%
		If apintHyojijun = P_CON_JUGYOINJUN Then 
	  '【従業員順に表示】
			xkeepHedderInfo = 0
		%>
			<td class="cell_header cell_center">年月日</td>
			<td class="cell_header cell_center">警告内容</td>
		<%
		else
	  '【対象期間順に表示】
	 		xkeepHedderInfo = ""
		%>
			<td class="cell_header cell_center">氏名</td>
			<td class="cell_header cell_center">警告内容</td>
		<%
		end if
		%>
	</tr>
	<%
	'明細データループ
	For xIdx = 0 To UBound(apstrMeisaiData, 2)
		If apintHyojijun = P_CON_JUGYOINJUN Then 
	  '【従業員順に表示】%>
			<tr>
				<td class="cell_field cell_center"><%=apstrMeisaiData(P_CON_COL_NENGAPPI, xIdx)%></td>
				<td class="cell_field cell_left"><%=apstrMeisaiData(P_CON_COL_KEIKOKU, xIdx)%></td>
			</tr>
		<%Else
			If Cstr(xkeepHedderInfo) <> Cstr(apstrMeisaiData(P_CON_COL_NENGAPPI, xIdx)) Then
		   '年月日 %>
			<tr>
				<td class="cell_header3 cell_left" colspan="2"><%=apstrMeisaiData(P_CON_COL_NENGAPPI, xIdx)%></td>
			</tr>
			<%
				xkeepHedderInfo = apstrMeisaiData(P_CON_COL_NENGAPPI, xIdx)
			End If%>
			<tr>
				<td class="cell_field cell_left">
					<table style="width:100%;">
						<tr>
						<td class="cell_right" style="width:70px;"><%=apstrMeisaiData(P_CON_COL_JUGYOINCD, xIdx)%>&nbsp;&nbsp;</td>
						<td class="cell_left"><%=apstrMeisaiData(P_CON_COL_SHIMEI, xIdx)%></td>
						</tr>
					</table>
				</td>
				<td class="cell_field cell_left"><%=apstrMeisaiData(P_CON_COL_KEIKOKU, xIdx)%></td>
			</tr>
	<%	End If

        If apstrMeisaiData(P_CON_COL_KINTAI_USE_KUBUN, xIdx) = "2" Then
            '[M_勤怠基本].[勤怠使用区分]が2(勤怠2018移行済み)である場合、画面遷移リンク非表示
            xintLinkVisible = 0
        End If
	next
	'明細データループ・ここまで
	%>
	</table>
    <input type="hidden" id="hidLinkVisible" value="<%=xintLinkVisible%>">
<%
end sub
%>

<%
Sub asSetHidden()
'************************************************************************
'*  関数名　　　: Sub asSetHidden()
'*  機能概要　　: hidden項目セット
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　	: Rev12.9.10 新規作成 by 高木
'************************************************************************
%>
	<input type="hidden" name="hidSessionId"		id="hidSessionId"			value="<%=apstrSessionID%>">
	<input type="hidden" name="hidStatusCreateDate"	id="hidStatusCreateDate"	value="<%=apstrStatusCreateDate%>">
	<input type="hidden" name="hidDateFromCommand"	id="hidDateFromCommand"		value="<%=apstrDateFromCommand%>">
	<input type="hidden" name="hidDateToCommand"	id="hidDateToCommand"		value="<%=apstrDateToCommand%>">
	<input type="hidden" name="ExeMode"				id="ExeMode"				value="<%=apstrPhase%>">
	<input type="hidden" name="hidPdfType"			id="hidPdfType"				value="<%=apstrPdfType%>">
	<input type="hidden" name="hidPdfName"			id="hidPdfName"				value="<%=apstrPdfName%>">
	<input type="hidden" id="hidErr" value="">
<%
End Sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*	関数名			: Sub asErrorHTML(pErr)
'*	機能概要		: DBエラー時のHTML文作成
'*	引数			: pErr:ｴﾗｰCD
'*	備考			:
'*  更新履歴		: Rev 12.9.10 新規作成 by 佐藤
'*  				: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
Dim xMsg  'エラーメッセージ

	select case pErr
	case P_CON_ERR_SQL_DATA_NONE
	'「検索データはありませんでした」
		xMsg = MSG_INF007
	case P_CON_ERR_KINTAIKIHON
		'「勤怠基本マスタが登録されていません」
		xMsg = Replace(MSG_INF005,"{0}","勤怠基本")
	case P_CON_ERR_KINTAISHIME
		xMsg = "社員とPAで勤怠締の設定が異なるデータを含んでいます。<br>条件を絞るか、期間指定にて再度検索を行ってください。"
	case P_CON_ERR_SAIKEISAN
		xMsg = "警告再計算処理を中断しました。"
	case else
	'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
		xMsg = MSG_ERR001
	end select

	if cint(pErr)<>P_CON_ERR_SQL_NG then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
	end if

	'HTML作成
%>
<body>
    <form name="frmMeisai">
<%
	'明細表示時、ワークからの取得データなしの場合は検索部を表示する
	if apHeaderDispFlg = true and pErr = SQL_DATA_NONE then
		Call asMakeKensakuInfoHTML()
	end if %>
	
	<br>
	<table height="50px" width="80%">
	<tr align="center">
		<td nowrap align="center"><span class="forMessage"><%=xMsg%></span></td></tr>
	</table>
	<input type="hidden" id="hidErr" value="<% = pErr%>">
	<input type="hidden" name="ExeMode"				id="ExeMode"				value="<%=apstrPhase%>">
  </form>

	<script language="javascript">
	<!--
		<%
		if pErr = 98 then
		%>
			//-- Wait画像非表示
			$("#Ajax_divWait").hide();
		<%
		end if
		%>
		
		//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
		asjSetImgKensakuDisplay(1);
		asjSetImgKeisanDisplay(1);		// 警告再計算ボタン
		asjSetImgDownLoadDisplay(0);	// ダウンロードボタン
	//-->
	</script>
<%
end sub
%>
