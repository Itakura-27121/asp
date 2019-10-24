<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 16.3.15  仕入先存在チェック時に企業仕入先マスタのみを見るよう修正 by 森川
'************************************************************************

	'--------------------------------------------------
	'【prototype】前画面からの引継値を取得
	'--------------------------------------------------	
	aplngRequest_StartMode  = cfTryCLng(Trim(CStr(Request("hidStartKubun"))), P_CON_START_MODE_NORMAL)
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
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
	
	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param_2(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, P_CON_FLAG_REFINE_ONLY_KIGYO, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 3
		Exit Sub
	End If
	
	'大分類リストの存在チェック
	If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If
		
End Sub
%>
