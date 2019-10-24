<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	

Sub asInitialize_Pattern()
'************************************************************************
'*  関数名      : Function asInitialize_Pattern()
'*  機能概要    : 発注点数量ﾊﾟﾀｰﾝ設定画面の初期処理
'*  引数        : 無し
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	
	'--------------------------------------------------
	'【prototype】変数初期化処理
	'--------------------------------------------------
	apstrCodeFrom		= ""
	apstrCodeTo		= ""
	apintCodeMethod	= G_CON_SHITEI_METHOD_VALUE
	apstrName			= ""
	apintDisplayCount			= P_CON_MAX_COUNT_DEFAULT
	apstrShiiresakiCd			= ""
	apintSettei = 1
	
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'発注点数量パターンデータ取得
	If Not afGetHacchutenSuryouPattern() Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
		
End Sub

%>
