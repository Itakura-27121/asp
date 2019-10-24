<!-- vbs_clsShainSetting Rev 15.6.25 -->
<%

Class clsShainSetting
'************************************************************************
'*  クラス名	: clsShainSetting
'*  機能概要	: 社員設定クラス
'*  備考		: 
'*  更新履歴	: Rev 2011/12/12 新規作成 by 鈴木
'*              : Rev 15.3.24  退勤時間まるめ分[新、旧]を追加 by 田坂
'*              : Rev 15.6.25  応援交通費対応 交通費加算区分[新、旧]を追加 by 田中
'************************************************************************	
	
	'------------------------------------------------------------
	' メンバ変数
	'------------------------------------------------------------
	'M_社員のデータ(年月日によって変動する値はPrivateとしておいてプロパティからアクセスする)
	Public KigyoCd					'企業CD
	Public ShainCd					'社員CD
	Public ShainKubun				'社員区分(0:社員 1:パート 2:アルバイト)
	Public KyuyoKubun				'給与区分(0:月給 1:日給 2:時給)
	Private m_NewTankaStartYMD		'新単価開始日
	Private m_Gekkyu(1)				'月給[新、旧]
	Private m_Nikkyu(1)				'日給[新、旧]
	Private m_BaseTanka(1)			'基本単価[新、旧]
	Private m_Tanka1(1)				'単価1[新、旧]
	Private m_Tanka2(1)				'単価2[新、旧]
	Private m_Tanka3(1)				'単価3[新、旧]
	Private m_Tanka4(1)				'単価4[新、旧]
	Private m_TankaUpKubun(1)		'単価UP区分[新、旧](0:基本設定に準拠 1:単価UP適用 2:単価UP適用しない) ※単価時間設定の特定単価UP区分の適用の仕方
	Private m_ShukkinKubun(7)		'出勤区分[0～7](0:出勤 1:公休)
	Private m_ShukkinTimeStart(7)	'出勤時間開始[0～7]
	Private m_ShukkinTimeEnd(7)		'出勤時間終了[0～7]
	Private m_BaseTimeStart(7)		'基本開始時間[0～7]
	Private m_BaseTimeEnd(7)		'基本終了時間[0～7]
	Private m_BaseKinmuTime(7)		'基本勤務時間[0～7]
	Private m_KyukeiTimeStart(7)	'休憩開始時間[0～7]
	Private m_KyukeiTimeEnd(7)		'休憩終了時間[0～7]
	Public KotsuhiKubun				'交通費区分(0:月単位 1:日単位 2:日単位(上限有り))
	Public Kotsuhi					'交通費
	
	
	Public m_KotsuhiLimit			'交通費上限
	Private m_NewTenpoStartYMD		'新店舗開始日
	Private m_TenpoCd(1)			'店舗CD[新、旧]
	Private m_BushoCd(1)			'部署CD[新、旧]
	Private m_GyotaiCd(1)			'業態CD[新、旧]
	Private m_FCOwnerKigyoCd(1)		'FCｵｰﾅｰ企業CD[新、旧]
	Private m_ShimeDay(1)			'締日[新、旧]
	Private m_GatsudoFlag(1)		'月度ﾌﾗｸﾞ[新、旧]
	Private m_DateChangeTime(1)		'日付切替時刻[新、旧]
	Private m_KingakuHasu(1)		'金額端数計算[新、旧](0:切上 1:切捨 2:四捨五入)
	Private m_ShukkinMarumeMin(1)	'出勤時間まるめ分[新、旧]
	Private m_ShukkinMarumeKbn(1)	'出勤時間まるめ区分[新、旧]	
	Private m_KyukeiMarumeMin(1)	'休憩時間まるめ分[新、旧]
	Private m_KyukeiMarumeKbn(1)	'休憩時間まるめ区分[新、旧](0:前後 1:前 2:後)
	Private m_JinkenhiMarume(1)		'人件費まるめ区分[新、旧](0:まるめ 1:まるめなし)
	Private m_JinkenhiKubun(1)		'人件費適用区分[新、旧](0:所属店舗情報 1:応援先店舗情報)
	Private m_GekkyuKeijyo(1)		'月給計上[新、旧](0:対象月の日数で日割　1:月末日に一括計上)
	Private m_KotsuhiKeijyo(1)		'交通費計上[新、旧](0:対象月の日数で日割　1:月末日に一括計上)
	Private m_KintaiKihonKotsuhi(1)	'交通費上限(勤怠基本)[新、旧]
	Private m_Count1Tanka(1)		'ｶｳﾝﾄ1単価[新、旧]
	Private m_Count2Tanka(1)		'ｶｳﾝﾄ2単価[新、旧]
	Private m_Count3Tanka(1)		'ｶｳﾝﾄ3単価[新、旧]
	Private m_KintaiKakuninKubun(1)	'勤怠確認区分[新、旧]()
	Private m_KintaiOuenKubun(1)	'勤怠応援区分[新、旧](0:最新応援ﾃﾞｰﾀ優先 1:勤怠休憩含 2:前応援込 3:後応援込)
	Private m_TaikinMarumeMin(1)	'退勤時間まるめ分[新、旧]
	Private m_KotuhiKasanKubun(1)	'交通費加算区分[新、旧]
	'その他
	Public KijyunDate				'基準日
	Public KijyunDateSyukusaiFlag	'基準日の祝祭日ﾌﾗｸﾞ(0:祝祭日ではない、1:祝祭日)
	
	
	'------------------------------------------------------------
	' プロパティ
	'------------------------------------------------------------
	'新旧単価インデックス
	Private Property Get NewOldTankaIndex
		If m_NewTankaStartYMD <= KijyunDate Then
			NewOldTankaIndex = 1
		Else
			NewOldTankaIndex = 0
		End If
	End Property
	'曜日インデックス
	Private Property Get WeekDayIndex
		If CStr(KijyunDateSyukusaiFlag) = "1" Then
			WeekDayIndex = 7
		Else
			WeekDayIndex = WeekDay(KijyunDate) - 1
		End If
	End Property
	'新旧店舗インデックス
	Private Property Get NewOldTenpoIndex
		If m_NewTenpoStartYMD <= KijyunDate Then
			NewOldTenpoIndex = 1
		Else
			NewOldTenpoIndex = 0
		End If
	End Property
	'月給(基準日時点)
	Public Property Get Gekkyu
        Gekkyu = m_Gekkyu(NewOldTankaIndex)
    End Property
	'日給(基準日時点)
	Public Property Get Nikkyu
        Nikkyu = m_Nikkyu(NewOldTankaIndex)
    End Property
	'基本単価(基準日時点)
	Public Property Get BaseTanka
        BaseTanka = m_BaseTanka(NewOldTankaIndex)
    End Property
	'単価1(基準日時点)
	Public Property Get Tanka1
        Tanka1 = m_Tanka1(NewOldTankaIndex)
    End Property
	'単価2(基準日時点)
	Public Property Get Tanka2
        Tanka2 = m_Tanka2(NewOldTankaIndex)
    End Property
	'単価3(基準日時点)
	Public Property Get Tanka3
        Tanka3 = m_Tanka3(NewOldTankaIndex)
    End Property
	'単価4(基準日時点)
	Public Property Get Tanka4
        Tanka4 = m_Tanka4(NewOldTankaIndex)
    End Property
    '単価配列
	Public Property Get TankaArray
		Dim xArray(3)
		xArray(0) = Tanka1
		xArray(1) = Tanka2
		xArray(2) = Tanka3
		xArray(3) = Tanka4
        TankaArray = xArray
    End Property
    '単価UP区分(基準日時点)
	Public Property Get TankaUpKubun
        TankaUpKubun = m_TankaUpKubun(NewOldTankaIndex)
    End Property
    '出勤時間開始(基準日時点)
    Public Property Get ShukkinTimeStart
		ShukkinTimeStart = m_ShukkinTimeStart(WeekDayIndex)
    End Property
    '出勤時間開始(基準日時点)
    Public Property Get ShukkinTimeEnd
        ShukkinTimeEnd = m_ShukkinTimeEnd(WeekDayIndex)
    End Property
    '基本開始時間(基準日時点)
    Public Property Get BaseTimeStart
        BaseTimeStart = m_BaseTimeStart(WeekDayIndex)
    End Property
    '基本終了時間(基準日時点)
    Public Property Get BaseTimeEnd
        BaseTimeEnd = m_BaseTimeEnd(WeekDayIndex)
    End Property
    '基本勤務時間(基準日時点)
    Public Property Get BaseKinmuTime
        BaseKinmuTime = m_BaseKinmuTime(WeekDayIndex)
    End Property    
    '休憩開始時間(基準日時点)
    Public Property Get KyukeiTimeStart
		KyukeiTimeStart = m_KyukeiTimeStart(WeekDayIndex)
    End Property
    '休憩終了時間(基準日時点)
    Public Property Get KyukeiTimeEnd
        KyukeiTimeEnd = m_KyukeiTimeEnd(WeekDayIndex)
    End Property
    '交通費上限
    Public Property Get KotsuhiLimit
		If CCur(m_KotsuhiLimit) <> 0 Then
			KotsuhiLimit = m_KotsuhiLimit
		Else
			KotsuhiLimit = KintaiKihonKotsuhi
		End If
    End Property
	'店舗CD(基準日時点)
	Public Property Get TenpoCd
        TenpoCd = m_TenpoCd(NewOldTenpoIndex)
    End Property
	'部署CD(基準日時点)
	Public Property Get BushoCd
        BushoCd = m_BushoCd(NewOldTenpoIndex)
    End Property
    '業態CD(基準日時点)
	Public Property Get GyotaiCd
        GyotaiCd = m_GyotaiCd(NewOldTenpoIndex)
    End Property
	'FCｵｰﾅｰ企業CD(基準日時点)
	Public Property Get FCOwnerKigyoCd
        FCOwnerKigyoCd = m_FCOwnerKigyoCd(NewOldTenpoIndex)
    End Property
    '締日(基準日時点)
	Public Property Get ShimeDay
        ShimeDay = m_ShimeDay(NewOldTenpoIndex)
    End Property
    '月度ﾌﾗｸﾞ(基準日時点)
	Public Property Get GatsudoFlag
        GatsudoFlag = m_GatsudoFlag(NewOldTenpoIndex)
    End Property
    '日付切替時刻(基準日時点)
	Public Property Get DateChangeTime
        DateChangeTime = m_DateChangeTime(NewOldTenpoIndex)
    End Property
    '金額端数計算(基準日時点)
	Public Property Get KingakuHasu
        KingakuHasu = m_KingakuHasu(NewOldTenpoIndex)
    End Property
    '出勤時間まるめ分(基準日時点)
	Public Property Get ShukkinMarumeMin
        ShukkinMarumeMin = m_ShukkinMarumeMin(NewOldTenpoIndex)
    End Property
    '休憩時間まるめ分(基準日時点)
	Public Property Get KyukeiMarumeMin
        KyukeiMarumeMin = m_KyukeiMarumeMin(NewOldTenpoIndex)
    End Property
    '休憩時間まるめ区分(基準日時点)
	Public Property Get KyukeiMarumeKbn
        KyukeiMarumeKbn = m_KyukeiMarumeKbn(NewOldTenpoIndex)
    End Property
    '人件費まるめ区分(基準日時点)
	Public Property Get JinkenhiMarume
        JinkenhiMarume = m_JinkenhiMarume(NewOldTenpoIndex)
    End Property
    '人件費適用区分(基準日時点)
	Public Property Get JinkenhiKubun
        JinkenhiKubun = m_JinkenhiKubun(NewOldTenpoIndex)
    End Property
	'月給計上(基準日時点)
	Public Property Get GekkyuKeijyo
        GekkyuKeijyo = m_GekkyuKeijyo(NewOldTenpoIndex)
    End Property
    '共通費計上(基準日時点)
	Public Property Get KotsuhiKeijyo
        KotsuhiKeijyo = m_KotsuhiKeijyo(NewOldTenpoIndex)
    End Property
    '勤怠基本交通費
	Public Property Get KintaiKihonKotsuhi
        KintaiKihonKotsuhi = m_KintaiKihonKotsuhi(NewOldTenpoIndex)
    End Property
    'ｶｳﾝﾄ1単価(基準日時点)
	Public Property Get Count1Tanka
        Count1Tanka = m_Count1Tanka(NewOldTenpoIndex)
    End Property
    'ｶｳﾝﾄ2単価(基準日時点)
	Public Property Get Count2Tanka
        Count2Tanka = m_Count2Tanka(NewOldTenpoIndex)
    End Property
    'ｶｳﾝﾄ3単価(基準日時点)
	Public Property Get Count3Tanka
        Count3Tanka = m_Count3Tanka(NewOldTenpoIndex)
    End Property
    '勤怠確認区分(基準日時点)
	Public Property Get KintaiKakuninKubun
        KintaiKakuninKubun = m_KintaiKakuninKubun(NewOldTenpoIndex)
    End Property
    '勤怠応援区分(基準日時点)
	Public Property Get KintaiOuenKubun
        KintaiOuenKubun = m_KintaiOuenKubun(NewOldTenpoIndex)
    End Property
    '退勤時間まるめ分(基準日時点)
	Public Property Get TaikinMarumeMin
        TaikinMarumeMin = m_TaikinMarumeMin(NewOldTenpoIndex)
    End Property
    '交通費加算区分(基準日時点)
	Public Property Get KotuhiKasanKubun
        KotuhiKasanKubun = m_KotuhiKasanKubun(NewOldTenpoIndex)
    End Property
    
	'------------------------------------------------------------
	' メソッド
	'------------------------------------------------------------
	Function GetShainSetting(xKigyoCd, xShainCd)
	'************************************************************************
	'*  関数名		: Function GetShainSetting() 
	'*  機能概要	: 社員設定取得
	'*  引数		: xKigyoCd : 企業CD
	'*				: xShainCd : 社員CD
	'*  戻り値		: SQL_SUCCESS, SQL_NG, SQL_DATA_NONE
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
    '*              : Rev 15.3.24  退勤時間まるめ分[新、旧]を追加 by 田坂
    '*              : Rev 15.6.25  応援交通費対応 交通費加算区分[新、旧]を追加 by 田中
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xTempSql
		Dim xTempCnt
		Dim xTempTbl()
		
	On Error Resume Next
		
		GetShainSetting = SQL_NG
		
		'SQL生成
		xSql = ""
		xSql = xSql & "SELECT VM_社員設定.企業CD"
		xSql = xSql & "     , VM_社員設定.社員CD"
		xSql = xSql & "     , VM_社員設定.社員区分"
		xSql = xSql & "     , VM_社員設定.給与区分"
		xSql = xSql & "     , VM_社員設定.新単価開始日"
		For xIdx = 0 To 1
			xTempSql = ""
			If xIdx = 1 Then
				xTempSql = "新"
			End If
			xSql = xSql & "     , VM_社員設定." & xTempSql & "月給"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "日給"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "基本単価"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "単価1"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "単価2"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "単価3"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "単価4"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "単価UP適用区分"
		Next
		For xIdx = 0 To 7
			xSql = xSql & "     , VM_社員設定.出勤区分" & xIdx
			xSql = xSql & "     , VM_社員設定.出勤時間開始" & xIdx
			xSql = xSql & "     , VM_社員設定.出勤時間終了" & xIdx
			xSql = xSql & "     , VM_社員設定.基本開始時間" & xIdx
			xSql = xSql & "     , VM_社員設定.基本終了時間" & xIdx
			xSql = xSql & "     , VM_社員設定.基本勤務時間" & xIdx
			xSql = xSql & "     , VM_社員設定.休憩開始時間" & xIdx
			xSql = xSql & "     , VM_社員設定.休憩終了時間" & xIdx
		Next
		xSql = xSql & "     , VM_社員設定.交通費区分"
		xSql = xSql & "     , VM_社員設定.交通費"
		xSql = xSql & "     , VM_社員設定.交通費上限"
		xSql = xSql & "     , VM_社員設定.新店舗開始日"
		For xIdx = 0 To 1
			xTempSql = ""
			If xIdx = 1 Then
				xTempSql = "新"
			End If
			xSql = xSql & "     , VM_社員設定." & xTempSql & "店舗CD"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "部署CD"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "業態CD"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "FCｵｰﾅｰ企業CD"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "締日"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "月度ﾌﾗｸﾞ"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "日付切替時刻"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "金額計算端数"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "出勤時間まるめ分"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "休憩時間まるめ分"
			
			xSql = xSql & "     , VM_社員設定." & xTempSql & "休憩時間まるめ区分"
			
			xSql = xSql & "     , VM_社員設定." & xTempSql & "人件費まるめ区分"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "人件費適用区分"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "月給計上"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "交通費計上"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "勤怠基本交通費"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "ｶｳﾝﾄ1単価"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "ｶｳﾝﾄ2単価"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "ｶｳﾝﾄ3単価"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "勤怠確認区分"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "勤怠応援区分"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "退勤時間まるめ分"
			xSql = xSql & "     , VM_社員設定." & xTempSql & "交通費加算区分"
		Next
		xSql = xSql & "  FROM VM_社員設定"
		xSql = xSql & " WHERE VM_社員設定.企業CD = " & xKigyoCd
		xSql = xSql & "   AND VM_社員設定.社員CD = " & xShainCd
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Exit Function
			Case SQL_DATA_NONE
				GetShainSetting = SQL_NG
				Exit Function
		End Select
		
		'取得データをメンバ変数に格納
		KigyoCd            = cfKintaiCommon_CStr(xTempTbl( 0, 0))
		ShainCd            = cfKintaiCommon_CStr(xTempTbl( 1, 0))
		ShainKubun         = cfKintaiCommon_CStr(xTempTbl( 2, 0))
		KyuyoKubun         = cfKintaiCommon_CStr(xTempTbl( 3, 0))
		m_NewTankaStartYMD = cfKintaiCommon_CStr(xTempTbl( 4, 0))
		For xIdx = 0 To 1
			m_Gekkyu(xIdx)         = cfKintaiCommon_CStr(xTempTbl( 5 + (xIdx * 8), 0))
			m_Nikkyu(xIdx)         = cfKintaiCommon_CStr(xTempTbl( 6 + (xIdx * 8), 0))
			m_BaseTanka(xIdx)      = cfKintaiCommon_CStr(xTempTbl( 7 + (xIdx * 8), 0))
			m_Tanka1(xIdx)         = cfKintaiCommon_CStr(xTempTbl( 8 + (xIdx * 8), 0))
			m_Tanka2(xIdx)         = cfKintaiCommon_CStr(xTempTbl( 9 + (xIdx * 8), 0))
			m_Tanka3(xIdx)         = cfKintaiCommon_CStr(xTempTbl(10 + (xIdx * 8), 0))
			m_Tanka4(xIdx)         = cfKintaiCommon_CStr(xTempTbl(11 + (xIdx * 8), 0))
			m_TankaUpKubun(xIdx)   = cfKintaiCommon_CStr(xTempTbl(12 + (xIdx * 8), 0))
		Next
		For xIdx = 0 To 7
			m_ShukkinKubun(xIdx)     = cfKintaiCommon_CStr(xTempTbl(21 + (xIdx * 8), 0))
			m_ShukkinTimeStart(xIdx) = cfKintaiCommon_CStr(xTempTbl(22 + (xIdx * 8), 0))
			m_ShukkinTimeEnd(xIdx)   = cfKintaiCommon_CStr(xTempTbl(23 + (xIdx * 8), 0))
			m_BaseTimeStart(xIdx)    = cfKintaiCommon_CStr(xTempTbl(24 + (xIdx * 8), 0))
			m_BaseTimeEnd(xIdx)      = cfKintaiCommon_CStr(xTempTbl(25 + (xIdx * 8), 0))
			m_BaseKinmuTime(xIdx)    = cfKintaiCommon_CStr(xTempTbl(26 + (xIdx * 8), 0))
			m_KyukeiTimeStart(xIdx)  = cfKintaiCommon_CStr(xTempTbl(27 + (xIdx * 8), 0))
			m_KyukeiTimeEnd(xIdx)    = cfKintaiCommon_CStr(xTempTbl(28 + (xIdx * 8), 0))
		Next
		KotsuhiKubun        = cfKintaiCommon_CStr(xTempTbl(85, 0))
		Kotsuhi             = cfKintaiCommon_CStr(xTempTbl(86, 0))
		m_KotsuhiLimit      = cfKintaiCommon_CStr(xTempTbl(87, 0))
		m_NewTenpoStartYMD  = cfKintaiCommon_CStr(xTempTbl(88, 0))
		For xIdx = 0 To 1
			m_TenpoCd(xIdx)            = cfKintaiCommon_CStr(xTempTbl( 89 + (xIdx * 23), 0))
			m_BushoCd(xIdx)            = cfKintaiCommon_CStr(xTempTbl( 90 + (xIdx * 23), 0))
			m_GyotaiCd(xIdx)           = cfKintaiCommon_CStr(xTempTbl( 91 + (xIdx * 23), 0))
			m_FCOwnerKigyoCd(xIdx)     = cfKintaiCommon_CStr(xTempTbl( 92 + (xIdx * 23), 0))
			m_ShimeDay(xIdx)           = cfKintaiCommon_CStr(xTempTbl( 93 + (xIdx * 23), 0))
			m_GatsudoFlag(xIdx)        = cfKintaiCommon_CStr(xTempTbl( 94 + (xIdx * 23), 0))
			m_DateChangeTime(xIdx)     = cfKintaiCommon_CStr(xTempTbl( 95 + (xIdx * 23), 0))
			m_KingakuHasu(xIdx)        = cfKintaiCommon_CStr(xTempTbl( 96 + (xIdx * 23), 0))
			m_ShukkinMarumeMin(xIdx)   = cfKintaiCommon_CStr(xTempTbl( 97 + (xIdx * 23), 0))
			m_KyukeiMarumeMin(xIdx)    = cfKintaiCommon_CStr(xTempTbl( 98 + (xIdx * 23), 0))
			m_KyukeiMarumeKbn(xIdx)    = cfKintaiCommon_CStr(xTempTbl( 99 + (xIdx * 23), 0))
			m_JinkenhiMarume(xIdx)     = cfKintaiCommon_CStr(xTempTbl(100 + (xIdx * 23), 0))
			m_JinkenhiKubun(xIdx)      = cfKintaiCommon_CStr(xTempTbl(101 + (xIdx * 23), 0))
			m_GekkyuKeijyo(xIdx)       = cfKintaiCommon_CStr(xTempTbl(102 + (xIdx * 23), 0))
			m_KotsuhiKeijyo(xIdx)      = cfKintaiCommon_CStr(xTempTbl(103 + (xIdx * 23), 0))
			m_KintaiKihonKotsuhi(xIdx) = cfKintaiCommon_CStr(xTempTbl(104 + (xIdx * 23), 0))
			m_Count1Tanka(xIdx)        = cfKintaiCommon_CStr(xTempTbl(105 + (xIdx * 23), 0))
			m_Count2Tanka(xIdx)        = cfKintaiCommon_CStr(xTempTbl(106 + (xIdx * 23), 0))
			m_Count3Tanka(xIdx)        = cfKintaiCommon_CStr(xTempTbl(107 + (xIdx * 23), 0))
			m_KintaiKakuninKubun(xIdx) = cfKintaiCommon_CStr(xTempTbl(108 + (xIdx * 23), 0))
			m_KintaiOuenKubun(xIdx)    = cfKintaiCommon_CStr(xTempTbl(109 + (xIdx * 23), 0))
			m_TaikinMarumeMin(xIdx)    = cfKintaiCommon_CStr(xTempTbl(110 + (xIdx * 23), 0))
			m_KotuhiKasanKubun(xIdx)   = cfKintaiCommon_CStr(xTempTbl(111 + (xIdx * 23), 0))
		Next
		'正常終了
		GetShainSetting = SQL_SUCCESS
		
	End Function
	
	
	Sub SetKijyunYMD(xYMD)
	'************************************************************************
	'*  関数名		: SetKijyunYMD(xYMD)
	'*  機能概要	: 基準日を設定
	'*  引数		: xYMD : 基準日
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
	On Error Resume Next
		KijyunDate = xYMD
		KijyunDateSyukusaiFlag = 0
		'SQL生成
		xSql = ""
		xSql = xSql & "SELECT *"
		xSql = xSql & "  FROM M_祝祭日"
		xSql = xSql & " WHERE 年月日 = '" & xYMD & "'"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_SUCCESS
				KijyunDateSyukusaiFlag = 1
		End Select
	End Sub
	
	
End Class


%>
