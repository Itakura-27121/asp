<!-- kokubu_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintGyoshaDaiBunrui
	Dim apintGyoshaChuBunrui
	Dim apintGyoshaShoBunrui
	Dim aplngHacchuMotoShiiresaki
	Dim apintHacchuMotoShiiresakiEigyosho
	Dim aplngShiiresakiHacchuKigyo
	Dim aplngShiiresakiHacchuTenpo
	Dim apstrHacchuSakiShiiresakiText
	Dim aplngHacchuSakiShiiresaki

Sub asInitialize_Kokubu()
'************************************************************************
'*  関数名      : Function asInitialize_Kokubu()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------
	'【prototype】前画面からの引継値を取得
	'--------------------------------------------------
	apintGyoshaDaiBunrui = 0
	apintGyoshaChuBunrui = 0
	apintGyoshaShoBunrui = 0
	aplngHacchuMotoShiiresaki = 0
	apintHacchuMotoShiiresakiEigyosho = 0
	aplngShiiresakiHacchuKigyo = 0
	aplngShiiresakiHacchuTenpo = 0
	apstrHacchuSakiShiiresakiText = ""
	aplngHacchuSakiShiiresaki = 0
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'起点日を取得
	If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
End Sub
%>
