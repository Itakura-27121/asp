<!-- sample2_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	

Sub asInitialize_Sample_2()
'************************************************************************
'*  関数名      : Function asInitialize_Sample_2()
'*  機能概要    : 共通部品使用サンプル画面2の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------
	'【prototype】前画面からの引継値を取得
	'--------------------------------------------------
	
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'営業所リストの存在チェック
	If Not cfIsExistEigyoshoList_Shiiresaki(aplngLogonShiiresakiCd, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "営業所リスト", apblnConst_DebugMode)
	End If
	
	'起点日を取得
	If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
End Sub
%>
