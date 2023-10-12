<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'エラーコード
	Dim apintDefault_ErrCd
	apintDefault_ErrCd = 0
	'　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
	'　　（登録処理エラー等の場合は各画面にて）

	'メイン処理モード
	Dim apintRecipePhase	'ﾚｼﾋﾟﾌｪｰｽﾞ(0:ﾒﾆｭｰﾚｼﾋﾟ 1:半製品ﾚｼﾋﾟ)
	'ログ出力用名称
	Dim apstrLogName
	
	Dim apintErrFlg				'ｴﾗｰﾌﾗｸﾞ
	Dim apintFcKbn				'FC区分
	Dim aplngKigyoCd			'所属企業ｺｰﾄﾞ
	Dim aplngGyotaiCd			'引継業態コード
	Dim aplngTenpoCd			'店舗ｺｰﾄﾞ
	Dim apstrLogonId			'ﾛｸﾞｲﾝﾕｰｻﾞID
	Dim apstrSysDate			'ｼｽﾃﾑ日付
	Dim apstrKiten				'基点日
	Dim apstrGetudo				'月度
	Dim apstrKessanD			'決算日
	Dim apstrKessanM			'決算月
	Dim apintKbn				'店舗区分
	Dim apstrNendo				'年度
	Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
	Dim apstrSessionId			'セッションID
	Dim apStrSyoriTime			'ﾜｰｸ作成日時
	Dim apStrTaisyoBi			'対象日(検索画面)
	Dim apstrDefYear			'システム日付-xTemp日(年)
	Dim apstrDefMonth			'システム日付-xTemp日(月)
	Dim apstrDefDay				'システム日付-xTemp日(日)
	Dim apstrDateGetsudoTo		'対象月度
	Dim apintPhase				'処理フェーズ
	Dim apintHanseihinKanriKbn	'半製品管理区分 0:企業単位 1:店舗単位
	Dim apstrSeniSyokuzaiCode   '遷移食材コード

	Dim apintHyojiKensu				'表示件数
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
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 23.10.11 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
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
	if Trim(CStr(Request("hidMenuPhase"))) <> "" then
	  apintRecipePhase   = cint(Request("hidMenuPhase"))
	else
	  apintRecipePhase		   = 0	  
	end if
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then

		'変数初期化
		apintErrFlg  = 0
		aplngKigyoCd = Session("wk_ComCD")
		aplngTenpoCd = Session("wk_BrcCD")
		apstrLogonId = Session("LOGONID")
		apintFcKbn   = CInt(Right(Session("PROCID"),1))
		apstrSysDate = Left(cfSetDatetime(),10)
		apstrSeniSyokuzaiCode   = Trim(CStr(Request("seniSyokuzaiCodeFrom")))

		apstrLogName = SESSION("PROCID")
		
		'明細検索・表示画面の表示前処理を実行
		asInitialize_Meisai()
		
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


Function afCommaEdit(rValue)
'************************************************************************
'*  関数名　　: Function afCommaEdit() 
'*  機能概要　: カンマ編集処理
'*  引数　　　: rValue:編集対象値
'*  戻り値　　: カンマ編集後の値
'*  備考　　　: 
'*  更新履歴  : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xValue
Dim xStrTmp
Dim xCurTmp
Dim xIntTmp

	xStrTmp = CStr(rValue)
	
	If xStrTmp = "" then
		afCommaEdit = xStrTmp
	Else
		xValue = Split(xStrTmp,".")
		If Ubound(xValue) = 1 Then
			xCurTmp = CCur(xStrTmp)
			xIntTmp = Fix(xCurTmp)
			'整数部
			afCommaEdit = cfChgKingaku(xIntTmp) & "." & xValue(1)
			
		Else
			afCommaEdit = cfChgKingaku(xValue(0))
		End If
	End If

End Function

%>
