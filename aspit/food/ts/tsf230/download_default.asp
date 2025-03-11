<!-- download_default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tsf230/download_Control.asp"-->
<!--#INCLUDE FILE="../tsf230/download_js.asp"-->
<!--#INCLUDE FILE="../tsf230/download_default_View.asp"-->
<!--#INCLUDE FILE="../tsf230/download_jyoken_View.asp"-->
<!--#INCLUDE FILE="../tsf230/download_View.asp"-->

<%'■個別includeﾌｧｲﾙの読み込み%>
<!--#INCLUDE FILE="download_include.asp"-->


<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名	: download_default.asp
'*	機能概要	: 会計連携ダウンロード：ダウンロード処理
'*	備考		: 
'*	更新履歴	: Rev 11.11.4  新規作成 by 高木
'*  更新履歴    : Rev 12.3.30 FC企業セレクトボックス表示対象を[店舗]→[店舗+本部]に修正 by 田坂
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'*                : Rev 25.3.5  V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376）by 戸田
'************************************************************************

'■変数宣言
Dim apstrDefMonth		'--- 初期値(システム日付)(月)

Dim apintDefault_FcMode			'FCモード (0:通常、1:ｼﾞｰ本部、2:ｻﾞｰ本部、3:SVR)
Dim apintDefault_ShoriMode		'処理モード (0:初期表示時、1:『条件指定』押下時、2:『ﾊﾟﾀｰﾝ設定』押下時、3:『ﾀﾞｳﾝﾛｰﾄﾞ』押下時)
Dim apstrDefault_KitenDay		'基点日
Dim apstrDefault_ShimeDay		'締日
Dim apintDefault_GatsudoFlg		'月度フラグ
Dim apModuleUserKigyo_Setting '請求書発行システムのモジュールを利用するユーザが存在する企業のユーザ数取得用
Dim apSyoninRoute_Setting     '承認フロー設定を行ったユーザ数取得用

Dim apintReturnFlg		'--- 戻るﾎﾞﾀﾝ押下ﾌﾗｸﾞ

'--- 画面項目
Dim apintSearchJyoken	'--- 検索条件
Dim apintTargetKikan	'--- 対象期間
Dim apselStartY			'--- 開始（年）
Dim apselStartM			'--- 開始（月）
Dim apselStartD			'--- 開始（日）
Dim apselEndY			'--- 終了（年）
Dim apselEndM			'--- 終了（月）
Dim apselEndD			'--- 終了（日）
Dim apSelShiireList		'--- 選択仕入先
Dim apSelFCList			'--- 選択FC企業
Dim apSelTenpoList		'--- 選択店舗
Dim apselDLPattern		'--- DLﾊﾟﾀｰﾝ
Dim apstrDlFileName		'--- DLﾌｧｲﾙ名

Dim apSelFCFlg			'--- FC企業ﾃﾞｰﾀの有無（0：ﾃﾞｰﾀあり、1：ﾃﾞｰﾀなし）
Dim apintDLPatternKbn	'--- DLﾊﾟﾀｰﾝ区分
Dim apSelShiireList_SV	'--- ﾀﾞｳﾝﾛｰﾄﾞ処理中画面での選択仕入先（選択なしの場合の退避用）
Dim apSelFCList_SV		'--- ﾀﾞｳﾝﾛｰﾄﾞ処理中画面での選択FC企業（選択なしの場合の退避用）
Dim apstrSelDLPatternTop'--- DLﾊﾟﾀｰﾝﾘｽﾄのtop	

Dim apintKeihiKbnDispFlg	'--- 経費区分表示フラグ
Dim apintShiiresakiDispFlg	'--- 仕入先表示フラグ
Dim apintFcOwnerDispFlg		'--- FC企業表示フラグ
Dim apintTenpoDispFlg		'--- 店舗表示フラグ
'請求書システム承認データ抽出表示フラグ
Dim apintSeikyuTyusyutsuDispFlg'--- 請求書ｼｽﾃﾑ承認済ﾃﾞｰﾀ抽出表示ﾌﾗｸﾞ= 1 のダウンロードパターン
Dim apintModuleUserKigyoDispFlg'--- 請求書発行システムのモジュールを利用するユーザが存在する企業のユーザ

Dim apintPatternFlg			'--- 検索条件上書きフラグ
Dim aparr_ShiiresakiList()    '--- ダウンロードNGの仕入先リストが格納される
	'共通初期処理を実行
	Call asDownLoadInitialProcess()
	
	'HTMLを作成
	Call asCreateDownLoadDefaultHtml()

Sub asDownLoadInitialProcess()
'************************************************************************
'*  関数名		: Sub asDownLoadInitialProcess()
'*  版数		: 001
'*  機能概要	: ダウンロード共通の初期処理を実行
'*  引数		: 
'*  備考		:
'*  更新履歴　　: Rev 11.11.4 新規作成 by 高木
'*  更新履歴    : Rev 12.3.30 FC企業セレクトボックス表示対象を[店舗]→[店舗+本部]に修正 by 田坂
'*				: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'*                : Rev 25.3.5  V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376）by 戸田
'************************************************************************
	
	'共通変数の初期化
	apintDefault_ShoriMode  = 0
	apintDefault_FcMode     = CInt(Right(Session("PROCID") ,1))
	apstrDefault_KitenDay   = ""
	apstrDefault_ShimeDay   = ""
	apintDefault_GatsudoFlg = 0
	'共通引継値取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintDefault_ShoriMode = CInt(Trim(CStr(Request("hidShoriMode"))))
	End If
	If Trim(CStr(Request("hidFcMode"))) <> "" Then
		apintDefault_FcMode = CInt(Trim(CStr(Request("hidFcMode"))))
	End If
	If Trim(CStr(Request("hidKitenDay"))) <> "" Then
		apstrDefault_KitenDay = Trim(CStr(Request("hidKitenDay")))
	End If
	If Trim(CStr(Request("hidShimeDay"))) <> "" Then
		apstrDefault_ShimeDay = Trim(CStr(Request("hidShimeDay")))
	End If
	If Trim(CStr(Request("hidGatsudoFlg"))) <> "" Then
		apintDefault_GatsudoFlg = Trim(CStr(Request("hidGatsudoFlg")))
	End If
    If Trim(CStr(Request("hidModuleUserKigyoSetting"))) <> "" Then
		apModuleUserKigyo_Setting = Trim(CStr(Request("hidModuleUserKigyoSetting")))
	End If
    If Trim(CStr(Request("hidSyoninRouteSetting"))) <> "" Then
		apSyoninRoute_Setting = Trim(CStr(Request("hidSyoninRouteSetting")))
	End If
	
	apintReturnFlg = Trim(CStr(Request("hidReturnFlg")))
	If apintReturnFlg = "" Then
		apintReturnFlg = 0
	End If
	
	If apintReturnFlg = 0 then
		apSelShiireList	= Trim(CStr(Request("selShiireList")))
		apSelFCList		= Trim(CStr(Request("selFCList")))
		apSelTenpoList	= Trim(CStr(Request("selTenpoList")))
		Call asGetSelectCode(apSelShiireList)
		Call asGetSelectCode(apSelFCList)
		Call asGetSelectCode(apSelTenpoList)
	Else
		apSelShiireList	= Trim(CStr(Request("hidselShiireList")))
		apSelFCList		= Trim(CStr(Request("hidselFCList")))
		apSelTenpoList	= Trim(CStr(Request("hidselTenpoList")))
		Call asGetSelShiireCodeInitValue(apSelShiireList)
		Call asGetSelFCCodeInitValue(apSelFCList, Right(Session("PROCID"), 1))
		Call asGetSelectCode(apSelTenpoList)
	End If	
	If apSelShiireList = "" Then
		apSelShiireList = 0
	End If
	If apSelFCList = "" Then
		apSelFCList = 0
	End If
	If apSelTenpoList = "" Then
		apSelTenpoList = 0
	End If

	apSelShiireList_SV	= apSelShiireList
	apSelFCList_SV		= apSelFCList
	
	apintSearchJyoken	= cfNullToDefault(Trim(CStr(Request("hidSearchJyoken"))), csLoadCookie("rdoSearchJyoken", "2"))
	apintTargetKikan	= cfNullToDefault(Trim(CStr(Request("hidTargetKikan"))), "2")
	apselStartY			= cfNullToDefault(Trim(CStr(Request("hidselStartY"))), Year(Now))
	apselStartM			= cfNullToDefault(Trim(CStr(Request("hidselStartM"))), Month(Now))
	apselStartD			= cfNullToDefault(Trim(CStr(Request("hidselStartD"))), Day(Now))
	apselEndY			= cfNullToDefault(Trim(CStr(Request("hidselEndY"))), Year(Now))
	apselEndM			= cfNullToDefault(Trim(CStr(Request("hidselEndM"))), Month(Now))
	apselEndD			= cfNullToDefault(Trim(CStr(Request("hidselEndD"))), Day(Now))
	apselDLPattern		= cfNullToDefault(Trim(CStr(Request("hidselDLPattern"))), 0)
	apstrDlFileName		= cfNullToDefault(Trim(CStr(Request("hidtxtDlFileName"))), "")

	If apintSearchJyoken = "" Then
		apintSearchJyoken = "2"
	End If
	If apintTargetKikan = "" Then
		apintTargetKikan = "2"
	End If
	If apselStartY = "" Then
		apselStartY = Year(Now)
	End If
	If apselStartM = "" Then
		apselStartM = Month(Now)
	Else
		apselStartM = CInt(apselStartM)
	End If
	If apselStartD = "" Then
		apselStartD = Day(Now)
	Else
		apselStartM = CInt(apselStartM)
	End If
	If apselEndY = "" Then
		apselEndY = Year(Now)
	End If
	If apselEndM = "" Then
		apselEndM = Month(Now)
	Else
		apselStartM = CInt(apselStartM)
	End If
	If apselEndD = "" Then
		apselEndD = Day(Now)
	Else
		apselStartM = CInt(apselStartM)
	End If
	If apselDLPattern = "" Then
		apselDLPattern = 0
	End If
	If apstrDlFileName = "" Then
		apstrDlFileName = ""
	End If

	apintDLPatternKbn = Trim(CStr(Request("hidDLpatternKbn_" & Trim(CStr(Request("selDLPattern"))))))
	If apintDLPatternKbn = "" Then
		apintDLPatternKbn = 0
	End If
	
	apintKeihiKbnDispFlg = cfNullToZero(Trim(CStr(Request("hidKeihiKbnFlg"))))
	apintShiiresakiDispFlg = cfNullToZero(Trim(CStr(Request("hidShiiresakiFlg"))))
	apintFcOwnerDispFlg = cfNullToZero(Trim(CStr(Request("hidFcOwnerFlg"))))
	apintTenpoDispFlg = cfNullToZero(Trim(CStr(Request("hidTenpoFlg"))))
    apintSeikyuTyusyutsuDispFlg = cfNullToZero(Trim(CStr(Request("hidSeikyusyoTyusyutsuFlg"))))
    apintModuleUserKigyoDispFlg = cfNullToZero(Trim(CStr(Request("hidModuleUserKigyoFlg"))))

	'DB接続
	If cfConnectDatabase = False Then
		apstrMessage = MSG_ERR001
		Exit Sub
	End If
	
	apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, P_CON_LOG_NAME, apblnDegugMode)

	Call csMonitorLog("download_Control.asp		", "START")
			
	'処理モード別の処理を実行
	Select Case apintDefault_ShoriMode
		Case 0	'初期表示時
			
			'企業情報を取得
			If Not afGetHiduke() Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
			Dim xTo
	
			'閉店の基点日を取得
			Call csGetGetudoDate(apstrDefMonth,apstrDefault_ShimeDay,apintDefault_GatsudoFlg,apstrDefault_KitenDay,xTo)
	
			'店舗一覧をワークに登録
			If Not cfCheckSelectBoxMaster(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), False) Then
				apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
				Exit sub
			End If
	
			'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
			If Not cfIsExsistTenpoList(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 0, apstrDefault_KitenDay, False) Then
				'店舗リストが存在しません
				apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
				Exit Sub
			End If
			
			'■FCリストデータの存在チェック
			apSelFCFlg = 0
			'--- ｼﾞｰﾛｸﾞｵﾝ時、FCｻﾞｰ企業ﾘｽﾄ
			If Right(Session("PROCID"), 1) = "1" Then
			Else
			'--- 通常本部ﾛｸﾞｵﾝ時、FCｼﾞｰ企業ﾘｽﾄ
				If Not cfIsExsistFCOwnerList(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 1, apstrDefault_KitenDay, False) Then
					'FCｼﾞｰ企業リストが存在しない（表示なし）
					apSelFCFlg = 1
				End If
			End If				
			
			'DLパターン一覧を取得
			If Not afGetDlPatternList() Then
				Call cfCloseDatabase
				Exit Sub
			End If

            ' M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ、M_ﾒﾆｭｰ管理、M_ユーザより必要情報を取得
            If Not afGetModuleUserKigyo() Then	
		        Call cfCloseDatabase
		        Exit Sub
	        End If

            'M_承認ﾙｰﾄ データ存在チェック
            If Not afGetShoninRoute() Then
                Call cfCloseDatabase
                Exit Sub
            End If         

            'ダウンロードできない抽出条件の仕入先リストを抽出
            If Not afAllShiiresakiList() Then
   		        Call cfCloseDatabase
				Exit Sub
			End If

            'ダウンロードできない抽出条件の仕入先リストを抽出
	        If Not afNotDownloadableShiiresakiList() Then
    		    Call cfCloseDatabase
				Exit Sub
			End If

		Case 1	'ダウンロード画面表示時
			
			
			'前画面で入力した検索条件をワークテーブルに登録する
			If Not afInsertDLJyokenToWorkTable() Then
				Call cfCloseDatabase
				Exit Sub
			End If
	
			'検索条件の登録可否をチェック
			If Not afExistsPatternInfo(apintPatternFlg) Then
				Call cfCloseDatabase
				Exit Sub
			End If			

			'ファイル作成バッチを起動
			If Not afExecuteBatch Then
				Call cfCloseDatabase
				Exit Sub
			End If

	End Select

	Call csMonitorLog("download_Control.asp		", "END")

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
'*  更新履歴　: Rev 11.11.4 新規作成 by 高木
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
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_DATA_NONE
			apstrMessage = Replace(MSG_INF005, "{0}", "企業")
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHiduke(default_Control.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apstrMessage = MSG_ERR001
			Exit Function
	End Select
	
	'取得企業情報をセット
	xstrKessanD   = Right("00" & xTempTbl(1,0),2)	'決算日
	xstrKessanM   = Right("00" & xTempTbl(0,0),2)	'決算月
	xintNendoFlg  = CInt(xTempTbl(2,0))				'年度ﾌﾗｸﾞ
	xintGetudoFlg = CInt(xTempTbl(3,0))				'月度ﾌﾗｸﾞ
	xintDefDay    = CInt(xTempTbl(4,0))				'初期日付
	
	'基点日の算出
	Call csGetGetudo(xstrCreateDate, xstrKessanD ,xintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, xstrKessanD, xintGetudoFlg, apstrDefault_KitenDay, xTemp)
	
	'初期表示年月日を算出
	xintDispDefDay = Format(DateAdd("d", (-1 * xintDefDay), xstrCreateDate), "yyyy/mm/dd")
	'初期表示月度を算出
	Call csGetGetudo(xintDispDefDay, xstrKessanD, xintGetudoFlg, xintDispDefMonth)
	'初期表示年度を算出
	xintDispDefYear = cfGetTaisyoNendo(xintDispDefMonth, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	
	'締日、月度フラグを保持
	apstrDefault_ShimeDay   = xstrKessanD
	apintDefault_GatsudoFlg = xintGetudoFlg
	apstrDefMonth			= xintDispDefMonth
	
	'正常終了
	afGetHiduke = True
	
End Function
%>