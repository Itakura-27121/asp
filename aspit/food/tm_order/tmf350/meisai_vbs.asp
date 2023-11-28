<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	
	Dim apintMaxCount				'データ表示件数
	Dim aplngRcdNumber				'データレコード位置
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'*              : Rev 16.2.22 No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 23.10.3  V2A9-509 未取引企業名の非表示対応について(s-1222)  by 鷺山
'************************************************************************

	'--------------------------------------------------
	'【tmf350】前画面からの引継値を取得
	'--------------------------------------------------
	'表示件数
	apintMaxCount	= cfRequestToCInt("selMaxCount", P_CON_MAX_COUNT_DEFAULT)
	aplngRcdNumber	= 0
	aplngRequest_StartMode  = cfRequestToCLng("hidStartKubun", P_CON_START_MODE_NORMAL)
	
	'--------------------------------------------------
	'【tmf350】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param_4(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, P_CON_FlAG_ONLY_KIGYO, 0, 1, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If
		
End Sub
%>
