<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'エラーコード
	Dim apintDefault_ErrCd

	'処理モード
	Dim apintDefault_ShoriMode
	
	'利用者区分
	Dim apstrComType
	
	'ログ出力用名称
	Dim apstrLogName

	'■変数宣言
	Dim apintFcMode					'FC区分
	Dim aplngLogonKigyoCd			'ログオン企業CD
	Dim apstrLogonUserId			'ログオンユーザID
	Dim apintTenpoKbn				'店舗区分
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
	
	Dim aparrDisplayCount(6)		'表示件数
	aparrDisplayCount(0) = 5
	aparrDisplayCount(1) = 10
	aparrDisplayCount(2) = 15
	aparrDisplayCount(3) = 20
	aparrDisplayCount(4) = 25
	aparrDisplayCount(5) = 50
	aparrDisplayCount(6) = 100


Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default() 
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	
	
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_SEARCH
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintDefault_ShoriMode = CInt(Trim(CStr(Request("hidShoriMode"))))
	End If
	
	'--------------------------------------------------
	' 共用変数初期化
	'--------------------------------------------------
	apintDefault_ErrCd = 0
	apstrComType		= Trim(Session("ComType"))
	apintFcMode			= G_CON_FC_MODE_NORMAL
	aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogonUserId	= Trim(Session("LogonId"))
	apintTenpoKbn		= G_CON_TENPO_KBN_ALL
	apstrLogName		= SESSION("PROCID")
	
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_SEARCH
				'初期表示画面の表示前処理を実行
				asInitialize_Search()
			Case P_CON_SHORI_MODE_MENU_MEISAI
				'メニュー別明細画面の表示前処理を実行
				asInitialize_MenuMeisai()
			Case P_CON_SHORI_MODE_HACCHU_BUNRUI_MEISAI
				'発注分類明細画面の表示前処理を実行
				asInitialize_HacchuBunruiMeisai()
			Case P_CON_SHORI_MODE_OB_PATTERN
				'ＯＢ登録パターン明細画面の表示前処理を実行
				asInitialize_ObMeisai()
		End Select
		
		'DB接続解除
		Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = 99
	End If
	
	
	'--------------------------------------------------
	' HTML生成処理実行
	'--------------------------------------------------
	Call asCreateHtml_Default()
	
	
End Sub

Function afRequestToDate(ByVal vIdYear, ByVal vIdMonth, ByVal vIdDay, ByVal vDefault)
'************************************************************************
'*  関数名      : Sub afRequestToDate()
'*  機能概要    : Requestからの年月日の取得
'*  引数        : ByVal vIdYear  : 年のID
'*              : ByVal vIdMonth : 月のID
'*              : ByVal vIdDay   : 日のID
'*              : ByVal vDefault : デフォルト日付
'*  戻り値      : 年月日
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
Dim xYear
Dim xMonth
Dim xDay
	xYear  = cfNullToDefault(CStr(Request(vIdYear)), "")
	xMonth = cfNullToDefault(CStr(Request(vIdMonth)), "")
	xDay   = cfNullToDefault(CStr(Request(vIdDay)), "")
	If xYear = "" Or xYear = "" Or xYear = "" Then
		'Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", _
		'	"afRequestToDate(" & vIdYear & ", " & vIdMonth & ", " & vIdDay & ")=vDefault=" & vDefault, apblnConst_DebugMode)
		afRequestToDate = vDefault
	Else
		xYear  = cfRequestToCStr(vIdYear)
		xMonth = cfRequestToCStr(vIdMonth)
		xDay   = cfRequestToCStr(vIdDay)
		'Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", _
		'	"afRequestToDate(" & vIdYear & ", " & vIdMonth & ", " & vIdDay & ")=afFormatDate(" & xYear & ", " & xMonth & ", " & xDay & ")", apblnConst_DebugMode)
		afRequestToDate = afFormatDate(xYear, xMonth, xDay)
	End If
	
End Function

Function afFormatDate(ByVal vYear, ByVal vMonth, ByVal vDay)
'************************************************************************
'*  関数名      : Sub afFormatDate()
'*  機能概要    : 年月日の取得
'*  引数        : ByVal vYear  : 年
'*              : ByVal vMonth : 月
'*              : ByVal vDay   : 日
'*  戻り値      : 年月日
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	If vYear = "" Or vMonth = "" Or vDay = "" Then
		afFormatDate = "    /  /  "
	Else
		afFormatDate = Right("0000" & vYear, 4) & "/" & Right("00" & vMonth, 2) & "/" & Right("00" & vDay, 2)
	End If
End Function

Function afGetHacchuBunruiTaniName(ByVal vintHacchuBunruiTani)
'************************************************************************
'*  関数名      : Sub afGetHacchuBunruiTaniName()
'*  機能概要    : 発注分類設定単位名称の取得
'*  引数        : ByVal vintHacchuBunruiTani : 発注分類設定単位
'*  戻り値      : 発注分類設定単位名称
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Select Case vintHacchuBunruiTani
	Case P_CON_HACCHU_BUNRUI_TANI_GYOTAI
		afGetHacchuBunruiTaniName = "業態"
	Case P_CON_HACCHU_BUNRUI_TANI_TENPO
		afGetHacchuBunruiTaniName = "店舗"
	End Select
End Function

Function afGetSupportTaniName(ByVal vintHacchuBunruiTani, ByVal vintSupportTani)
'************************************************************************
'*  関数名      : Sub afGetSupportTaniName()
'*  機能概要    : 支援単位名称の取得
'*  引数        : ByVal vintHacchuBunruiTani : 発注分類設定単位
'*              : ByVal vintSupportTani      : 支援単位
'*  戻り値      : 支援単位名称
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Select Case vintSupportTani
	Case P_CON_SUPPORT_TANI_INDIVIDUAL
		Select Case vintHacchuBunruiTani
		Case P_CON_HACCHU_BUNRUI_TANI_GYOTAI
			afGetSupportTaniName = "業態個別"
		Case P_CON_HACCHU_BUNRUI_TANI_TENPO
			afGetSupportTaniName = "店舗個別"
		End Select
	Case P_CON_SUPPORT_TANI_COMMON
		Select Case vintHacchuBunruiTani
		Case P_CON_HACCHU_BUNRUI_TANI_GYOTAI
			afGetSupportTaniName = "業態共通"
		Case P_CON_HACCHU_BUNRUI_TANI_TENPO
			afGetSupportTaniName = "店舗共通"
		End Select
	End Select
End Function

Function afGetSupportPatternName(ByVal vintSupportPattern, ByVal vintRegistMethod)
'************************************************************************
'*  関数名      : Sub afGetSupportPatternName()
'*  機能概要    : 支援パターン名称の取得
'*  引数        : ByVal vintSupportPattern   : 支援パターン
'*              : ByVal vintRegistMethod     : 登録方法
'*  戻り値      : 支援単位名称
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Select Case vintSupportPattern
	Case P_CON_SUPPORT_PATTERN_NYUSHUKKO
		Select Case vintRegistMethod
		Case P_CON_REGIST_METHOD_ADD
			afGetSupportPatternName = "入出庫棚卸実績（追加）"
		Case P_CON_REGIST_METHOD_DELETE
			afGetSupportPatternName = "入出庫棚卸実績（削除）"
		Case P_CON_REGIST_METHOD_ADD_DEL
			afGetSupportPatternName = "入出庫棚卸実績（追加＋削除）"
		End Select
	Case P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS
		Select Case vintRegistMethod
		Case P_CON_REGIST_METHOD_ADD
			afGetSupportPatternName = "入出庫棚卸実績（理論在庫＞０）（追加）"
		Case P_CON_REGIST_METHOD_DELETE
			afGetSupportPatternName = "入出庫棚卸実績（理論在庫＞０）（削除）"
		Case P_CON_REGIST_METHOD_ADD_DEL
			afGetSupportPatternName = "入出庫棚卸実績（理論在庫＞０）（追加＋削除）"
		End Select
	Case P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI
		Select Case vintRegistMethod
		Case P_CON_REGIST_METHOD_ADD
			afGetSupportPatternName = "レシピ登録食材（追加）"
		Case P_CON_REGIST_METHOD_DELETE
			afGetSupportPatternName = "レシピ登録食材（削除）"
		Case P_CON_REGIST_METHOD_ADD_DEL
			afGetSupportPatternName = "レシピ登録食材（追加＋削除）"
		End Select
	End Select
End Function
%>
