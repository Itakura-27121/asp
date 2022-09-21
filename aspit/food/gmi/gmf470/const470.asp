<%
'***************************************************
' 企業食材マスタ用　定数宣言
'***************************************************

'フェーズ用定数

'画面フェーズ
	'企業食材登録
	Const P_SKADD = 10			'新規登録
	Const P_CKADD = 11			'新規登録ｷｬﾝｾﾙ
	Const P_FKADD = 12			'複写登録
	Const P_UKUPD = 13			'更新
	Const P_CKUPD = 14			'更新ｷｬﾝｾﾙ
	Const P_DKDEL = 15			'削除
	Const P_GNUPD = 16			'更新(業者食材変更不可)
	Const P_CNUPD = 17			'更新ｷｬﾝｾﾙ(業者食材変更不可)
	
	'業者企業食材登録
	Const P_SGADD = 20			'新規登録
	Const P_CGADD = 21			'新規登録ｷｬﾝｾﾙ
	Const P_UGUPD = 30			'更新
	Const P_CGUPD = 31			'更新ｷｬﾝｾﾙ
	Const P_DGDEL = 32			'削除
	Const P_DGDSP = 33          '表示
	
'実行フェーズ
	'企業食材登録
	Const P_KADD = 50			'新規登録
	Const P_KUPD = 51			'更新
	Const P_KDEL = 52			'削除
	Const P_CUPD = 53			'更新(業者食材変更不可)

	'業者企業食材登録
	Const P_GADD = 60			'新規登録
	Const P_GUPD = 61			'更新
	Const P_GDEL = 62			'削除
	
	Const P_ADEL = 52			'削除
%>