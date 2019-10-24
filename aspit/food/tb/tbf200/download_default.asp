<!-- default_Control.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../tb/common/vbs_common.asp"-->
<!--#INCLUDE FILE="../tbf200/default_dim.asp"-->
<!--#INCLUDE FILE="../tbf200/default_const.asp"-->
<!--#INCLUDE FILE="../tbf200/download_Control_jyoken.asp"-->
<!--#INCLUDE FILE="../tbf200/download_View.asp"-->
<!--#INCLUDE FILE="../tbf200/download_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: download_default.asp
'*	機能概要		: 勤怠データダウンロード：ダウンロード画面を表示
'*	備考			:
'*  更新履歴		: Rev 11.5.11 新規作成 by 鈴木
'*					: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*                  : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*                  : Rev 16.10.24 No.16_018 アマノタイムプロ連携(#240) by 藤本
'************************************************************************

	'共通変数の初期化
	aplngFcMode				= CLng(Right(Session("PROCID") ,1))
	aplngLogonKigyoCd		= Session("wk_ComCd")
	apstrLogonUserId		= Session("LogonId")
	apstrKitenDay			= ""
	apstrShimeDay			= ""
	aplngGatsudoFlg			= 0

	'ダウンロード条件の初期化
	aplngTargetData		= P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI
	aplngSearchJyoken	= P_CON_RDO_SEARCH_JOKEN_HIDUKE
	aplngTargetKikan	= P_CON_RDO_TARGET_KIKAN_RANGE
	apstrTaishoDateFrom	= cfFormatDateYMD(Now)
	apstrTaishoDateTo	= cfFormatDateYMD(Now)
	apstrKigyo			= "0"
	apstrTenpo			= "0"
	apstrBusho			= "0"
	aplngHyojiTaisho	= P_CON_RDO_HYOJI_TAISHO_INPUT_TENPO
	apIsChkShainKubun1	= True
	apIsChkShainKubun2	= True
	apIsChkShainKubun3	= True
	aplngTaishokuDisp	= P_CON_RDO_TAISHOKUSHA_DISP_ON
	apstrKanriKbn1		= "0"
	apstrKanriKbn2		= "0"
	apstrKanriKbn3		= "0"
	apstrShainCdFrom	= ""
	apstrShainCdTo		= ""
	aplngShainCdKbn		= P_CON_JUGYOIN_CODE_SHITEI_METHOD_RANGE
	apstrShainName		= ""
	aplngShainNameKbn	= G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
    aplngDLTaisho       = P_CON_RDO_DOWNLOAD_ALL    
    apIsChkDLTaisho_Error = False
    apIsChkDLTaisho_ModifyExist = False
    apIsChkDLTaisho_NotExistTimeStamp= False
	apstrDlFileName		= ""
	aplngArchiveType	= Trim(CStr(csLoadCookie("rdoArchiveType", P_CON_RDO_ARCHIVE_TYPE_CAB)))
	
	'初期表示時,検索条件画面表示時
	Call csCollectOperationLog("初期表示,検索条件画面表示")
	Call asMainLogic_Download_jyoken()
		
	'HTMLを作成
	If apstrMessage = "" Then
		apblnShowDownloadBtn = True
	End If

	Call asCreateDownloadHtml()


Sub asMainLogic_Download_jyoken()
'************************************************************************
'*	関数名			: Sub asMainLogic_Download_jyoken()
'*	機能概要		: 勤怠データダウンロード、検索条件画面表示時の処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
	'DB接続
	If cfConnectDatabase = False Then
		apstrMessage = MSG_ERR001
		Exit Sub
	End If
	
	'企業情報(基点日、締日、月度フラグ)を取得
	If Not afGetHiduke() Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnDegugMode) Then
		apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Call cfCloseDatabase
		Exit sub
	End If
	
	If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
		'企業リストの存在チェック
		If Not cfIsExistKigyoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, apblnDegugMode) Then
			apstrMessage = Replace(MSG_INF005, "{0}", "企業")
			Call cfCloseDatabase
			Exit sub
		End If
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, apblnDegugMode) Then
		apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Call cfCloseDatabase
		Exit sub
	End If
	
	'DLパターン一覧を取得
	If Not(afGetDlPatternList()) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'月度時企業選択必須フラグを取得
	If Not(afGetRequireKigyoFlg(apblnRequireKigyoFlg)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, apblnDegugMode, apblnOnlyKigyoBusho) Then
		Call cfCloseDatabase
		Exit Sub
    End If

	'DB接続解除
	Call cfCloseDatabase
End Sub

Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 企業マスタの設定値を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/03/11 Ver 001 版数を001とする by 鈴木
'*			　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'*		      : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrCreateDate
	Dim xstrKessanM		'決算月
	Dim xstrKessanD		'決算日
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintDefDay		'初期日付
	Dim xintGetsudo
	Dim xintDispDefYear		'初期表示年度
	Dim xintDispDefMonth	'初期表示年月度
	Dim xintDispDefDay		'初期表示年月日
    Dim xTemp
    Dim xResultCode
	
	afGetHiduke = False
	
	xstrCreateDate = cfSetDatetime()
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , ISNULL(M_企業修正.売上初期日付, 0)"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & Session("wk_ComCd")

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "afGetHiduke(default_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
			apstrMessage = Replace(MSG_INF005, "{0}", "企業")
			Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apstrMessage = MSG_ERR001
        Else
			apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	'取得企業情報をセット
	xstrKessanD   = Right("00" & xTempTbl(1,0),2)	'決算日
	xstrKessanM   = Right("00" & xTempTbl(0,0),2)	'決算月
	xintNendoFlg  = CLng(xTempTbl(2,0))				'年度ﾌﾗｸﾞ
	xintGetudoFlg = CLng(xTempTbl(3,0))				'月度ﾌﾗｸﾞ
	xintDefDay    = CLng(xTempTbl(4,0))				'初期日付
	
	'基点日の算出
	Call csGetGetudo(xstrCreateDate, xstrKessanD ,xintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, xstrKessanD, xintGetudoFlg, apstrKitenDay, xTemp)
	
	'初期表示年月日を算出
	xintDispDefDay = Format(DateAdd("d", (-1 * xintDefDay), xstrCreateDate), "yyyy/mm/dd")
	'初期表示月度を算出
	Call csGetGetudo(xintDispDefDay, xstrKessanD, xintGetudoFlg, xintDispDefMonth)
	'初期表示年度を算出
	xintDispDefYear = cfGetTaisyoNendo(xintDispDefMonth, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	
	'締日、月度フラグを保持
	apstrShimeDay   = xstrKessanD
	aplngGatsudoFlg = xintGetudoFlg
	
	'正常終了
	afGetHiduke = True
	
End Function
%>
