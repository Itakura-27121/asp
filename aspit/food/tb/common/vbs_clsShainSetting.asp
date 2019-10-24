<!-- vbs_clsShainSetting Rev 17.9.12 -->
<%

Class clsShainSetting
'************************************************************************
'*  クラス名	: clsShainSetting
'*  機能概要	: 社員設定クラス
'*  備考		: 
'*  更新履歴	: Rev 2011/12/12 新規作成 by 鈴木
'*              : Rev 15.3.24  退勤時間まるめ分[新、旧]を追加 by 田坂
'*              : Rev 15.6.25  応援交通費対応 交通費加算区分[新、旧]を追加 by 田中
'*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 17.9.12  No.16_070 【その他】サーバ負荷とエラー対策(s-9) by 吉村
'*              :              ・VM_社員設定の展開
'*              :              ・祝祭日マスタを配列にキャッシュ by 吉村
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

	Private m_NewKotsuhiStartYMD	'新交通費開始日
	Private m_Kotsuhi(1)	        '交通費[新、旧]


	'その他
	Public KijyunDate				'基準日
	Public KijyunDateSyukusaiFlag	'基準日の祝祭日ﾌﾗｸﾞ(0:祝祭日ではない、1:祝祭日)
	
    Private m_HolidaysCached        '祝祭日キャッシュ済フラグ
    Private m_HolidaysYearList()    '祝祭日キャッシュ年リスト
    Private m_HolidaysList()        '祝祭日キャッシュリスト
    Public Sub Class_Initialize()   '初期化処理
        m_HolidaysCached = False
    End Sub
    
    Public Sub Class_Terminate()    '後処理
        Erase m_HolidaysYearList
        Erase m_HolidaysList
    End Sub
	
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

	'新旧交通費インデックス
	Private Property Get NewOldKotsuhiIndex
		If m_NewKotsuhiStartYMD <= KijyunDate Then
			NewOldKotsuhiIndex = 1
		Else
			NewOldKotsuhiIndex = 0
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
	'交通費(基準日時点)
	Public Property Get Kotsuhi
        Kotsuhi = m_Kotsuhi(NewOldKotsuhiIndex)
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
    '*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
    '*              : Rev 17.9.12  No.16_070 【その他】サーバ負荷とエラー対策(s-9)・VM_社員設定の展開 by 吉村
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xParameterList
		Dim xTempSql
		Dim xTempCnt
		Dim xTempTbl()
        Dim xResultCode
		
		GetShainSetting = G_CON_RESULT_CODE_NG
		
		'SQL生成
        Set xParameterList = New ParameterList
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & "     [M_社員].[企業CD]"
        xSql = xSql & "    ,[M_社員].[社員CD]"
        xSql = xSql & "    ,[M_社員].[社員区分]"
        xSql = xSql & "    ,[M_社員].[給与区分]"
        xSql = xSql & "    ,[M_社員].[新単価開始日]"
        xSql = xSql & "    ,[M_社員].[月給]"
        xSql = xSql & "    ,[M_社員].[日給]"
        xSql = xSql & "    ,[M_社員].[基本単価]"
        xSql = xSql & "    ,[M_社員].[単価1]"
        xSql = xSql & "    ,[M_社員].[単価2]"
        xSql = xSql & "    ,[M_社員].[単価3]"
        xSql = xSql & "    ,[M_社員].[単価4]"
        xSql = xSql & "    ,[M_社員].[単価UP適用区分]"
        xSql = xSql & "    ,[M_社員].[新月給]"
        xSql = xSql & "    ,[M_社員].[新日給]"
        xSql = xSql & "    ,[M_社員].[新基本単価]"
        xSql = xSql & "    ,[M_社員].[新単価1]"
        xSql = xSql & "    ,[M_社員].[新単価2]"
        xSql = xSql & "    ,[M_社員].[新単価3]"
        xSql = xSql & "    ,[M_社員].[新単価4]"
        xSql = xSql & "    ,[M_社員].[新単価UP適用区分]"
        xSql = xSql & "    ,[M_社員].[出勤区分0]"
        xSql = xSql & "    ,[M_社員].[出勤時間開始0]"
        xSql = xSql & "    ,[M_社員].[出勤時間終了0]"
        xSql = xSql & "    ,[M_社員].[基本開始時間0]"
        xSql = xSql & "    ,[M_社員].[基本終了時間0]"
        xSql = xSql & "    ,[M_社員].[基本勤務時間0]"
        xSql = xSql & "    ,[M_社員].[休憩開始時間0]"
        xSql = xSql & "    ,[M_社員].[休憩終了時間0]"
        xSql = xSql & "    ,[M_社員].[出勤区分1]"
        xSql = xSql & "    ,[M_社員].[出勤時間開始1]"
        xSql = xSql & "    ,[M_社員].[出勤時間終了1]"
        xSql = xSql & "    ,[M_社員].[基本開始時間1]"
        xSql = xSql & "    ,[M_社員].[基本終了時間1]"
        xSql = xSql & "    ,[M_社員].[基本勤務時間1]"
        xSql = xSql & "    ,[M_社員].[休憩開始時間1]"
        xSql = xSql & "    ,[M_社員].[休憩終了時間1]"
        xSql = xSql & "    ,[M_社員].[出勤区分2]"
        xSql = xSql & "    ,[M_社員].[出勤時間開始2]"
        xSql = xSql & "    ,[M_社員].[出勤時間終了2]"
        xSql = xSql & "    ,[M_社員].[基本開始時間2]"
        xSql = xSql & "    ,[M_社員].[基本終了時間2]"
        xSql = xSql & "    ,[M_社員].[基本勤務時間2]"
        xSql = xSql & "    ,[M_社員].[休憩開始時間2]"
        xSql = xSql & "    ,[M_社員].[休憩終了時間2]"
        xSql = xSql & "    ,[M_社員].[出勤区分3]"
        xSql = xSql & "    ,[M_社員].[出勤時間開始3]"
        xSql = xSql & "    ,[M_社員].[出勤時間終了3]"
        xSql = xSql & "    ,[M_社員].[基本開始時間3]"
        xSql = xSql & "    ,[M_社員].[基本終了時間3]"
        xSql = xSql & "    ,[M_社員].[基本勤務時間3]"
        xSql = xSql & "    ,[M_社員].[休憩開始時間3]"
        xSql = xSql & "    ,[M_社員].[休憩終了時間3]"
        xSql = xSql & "    ,[M_社員].[出勤区分4]"
        xSql = xSql & "    ,[M_社員].[出勤時間開始4]"
        xSql = xSql & "    ,[M_社員].[出勤時間終了4]"
        xSql = xSql & "    ,[M_社員].[基本開始時間4]"
        xSql = xSql & "    ,[M_社員].[基本終了時間4]"
        xSql = xSql & "    ,[M_社員].[基本勤務時間4]"
        xSql = xSql & "    ,[M_社員].[休憩開始時間4]"
        xSql = xSql & "    ,[M_社員].[休憩終了時間4]"
        xSql = xSql & "    ,[M_社員].[出勤区分5]"
        xSql = xSql & "    ,[M_社員].[出勤時間開始5]"
        xSql = xSql & "    ,[M_社員].[出勤時間終了5]"
        xSql = xSql & "    ,[M_社員].[基本開始時間5]"
        xSql = xSql & "    ,[M_社員].[基本終了時間5]"
        xSql = xSql & "    ,[M_社員].[基本勤務時間5]"
        xSql = xSql & "    ,[M_社員].[休憩開始時間5]"
        xSql = xSql & "    ,[M_社員].[休憩終了時間5]"
        xSql = xSql & "    ,[M_社員].[出勤区分6]"
        xSql = xSql & "    ,[M_社員].[出勤時間開始6]"
        xSql = xSql & "    ,[M_社員].[出勤時間終了6]"
        xSql = xSql & "    ,[M_社員].[基本開始時間6]"
        xSql = xSql & "    ,[M_社員].[基本終了時間6]"
        xSql = xSql & "    ,[M_社員].[基本勤務時間6]"
        xSql = xSql & "    ,[M_社員].[休憩開始時間6]"
        xSql = xSql & "    ,[M_社員].[休憩終了時間6]"
        xSql = xSql & "    ,[M_社員].[出勤区分7]"
        xSql = xSql & "    ,[M_社員].[出勤時間開始7]"
        xSql = xSql & "    ,[M_社員].[出勤時間終了7]"
        xSql = xSql & "    ,[M_社員].[基本開始時間7]"
        xSql = xSql & "    ,[M_社員].[基本終了時間7]"
        xSql = xSql & "    ,[M_社員].[基本勤務時間7]"
        xSql = xSql & "    ,[M_社員].[休憩開始時間7]"
        xSql = xSql & "    ,[M_社員].[休憩終了時間7]"
        xSql = xSql & "    ,[M_社員].[交通費区分]"
        xSql = xSql & "    ,[M_社員].[交通費]"
        xSql = xSql & "    ,[M_社員].[交通費上限]"
        xSql = xSql & "    ,[M_社員].[新店舗開始日]"
        xSql = xSql & "    ,[M_社員].[店舗CD]"
        xSql = xSql & "    ,[M_社員].[部署CD]"
        xSql = xSql & "    ,旧店舗.[業態CD]"
        xSql = xSql & "    ,旧店舗.[FCｵｰﾅｰ企業CD]"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN (CASE WHEN [M_社員].[社員区分] = 0 THEN 旧FC勤怠基本.[締日] ELSE 旧FC勤怠基本.[締日PA] END)"
        xSql = xSql & "     ELSE (CASE WHEN [M_社員].[社員区分] = 0 THEN 所属勤怠基本.[締日] ELSE 所属勤怠基本.[締日PA] END)"
        xSql = xSql & "     END AS 締日"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN (CASE WHEN [M_社員].[社員区分] = 0 THEN 旧FC勤怠基本.[月度ﾌﾗｸﾞ] ELSE 旧FC勤怠基本.[月度ﾌﾗｸﾞPA] END)"
        xSql = xSql & "     ELSE (CASE WHEN [M_社員].[社員区分] = 0 THEN 所属勤怠基本.[月度ﾌﾗｸﾞ] ELSE 所属勤怠基本.[月度ﾌﾗｸﾞPA] END)"
        xSql = xSql & "     END AS 月度ﾌﾗｸﾞ"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 旧FC勤怠基本.[日付切替時刻]"
        xSql = xSql & "     ELSE 所属勤怠基本.[日付切替時刻]"
        xSql = xSql & "     END AS 日付切替時刻"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 旧FC勤怠基本.[金額計算端数]"
        xSql = xSql & "     ELSE 所属勤怠基本.[金額計算端数]"
        xSql = xSql & "     END AS 金額計算端数"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 旧FC勤怠基本.[出勤時間]"
        xSql = xSql & "     ELSE 所属勤怠基本.[出勤時間]"
        xSql = xSql & "     END AS 出勤時間まるめ分"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 旧FC勤怠基本.[休憩時間]"
        xSql = xSql & "     ELSE 所属勤怠基本.[休憩時間]"
        xSql = xSql & "     END AS 休憩時間まるめ分"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 旧FC勤怠基本.[休憩時間まるめ区分]"
        xSql = xSql & "     ELSE 所属勤怠基本.[休憩時間まるめ区分]"
        xSql = xSql & "     END AS 休憩時間まるめ区分"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 旧FC勤怠基本.[人件費まるめ区分]"
        xSql = xSql & "     ELSE 所属勤怠基本.[人件費まるめ区分]"
        xSql = xSql & "     END AS 人件費まるめ区分"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 旧FC勤怠基本.[人件費適用区分]"
        xSql = xSql & "     ELSE 所属勤怠基本.[人件費適用区分]"
        xSql = xSql & "     END AS 人件費適用区分"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 旧FC勤怠基本.[月給計上]"
        xSql = xSql & "     ELSE 所属勤怠基本.[月給計上]"
        xSql = xSql & "     END AS 月給計上"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 旧FC勤怠基本.[交通費計上]"
        xSql = xSql & "     ELSE 所属勤怠基本.[交通費計上]"
        xSql = xSql & "     END AS 交通費計上"
        xSql = xSql & "    ,ISNULL(旧店舗勤怠基本交通費.[交通費],"
        xSql = xSql & "            ISNULL(CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "                   THEN 旧店舗FC勤怠基本交通費.[交通費]"
        xSql = xSql & "                   ELSE 所属企業勤怠基本交通費.[交通費]"
        xSql = xSql & "                   END, 0)"
        xSql = xSql & "     ) AS 勤怠基本交通費"
        xSql = xSql & "    ,ISNULL(旧店舗カウント単価設定.[ｶｳﾝﾄ1単価],"
        xSql = xSql & "            ISNULL(CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "                   THEN 旧店舗FCカウント単価設定.[ｶｳﾝﾄ1単価]"
        xSql = xSql & "                   ELSE 所属企業カウント単価設定.[ｶｳﾝﾄ1単価]"
        xSql = xSql & "                   END, 0)"
        xSql = xSql & "     ) AS ｶｳﾝﾄ1単価"
        xSql = xSql & "    ,ISNULL(旧店舗カウント単価設定.[ｶｳﾝﾄ2単価],"
        xSql = xSql & "            ISNULL(CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "                   THEN 旧店舗FCカウント単価設定.[ｶｳﾝﾄ2単価]"
        xSql = xSql & "                   ELSE 所属企業カウント単価設定.[ｶｳﾝﾄ2単価]"
        xSql = xSql & "                   END, 0)"
        xSql = xSql & "     ) AS ｶｳﾝﾄ2単価"
        xSql = xSql & "    ,ISNULL(旧店舗カウント単価設定.[ｶｳﾝﾄ3単価],"
        xSql = xSql & "            ISNULL(CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "                   THEN 旧店舗FCカウント単価設定.[ｶｳﾝﾄ3単価]"
        xSql = xSql & "                   ELSE 所属企業カウント単価設定.[ｶｳﾝﾄ3単価]"
        xSql = xSql & "                   END, 0)"
        xSql = xSql & "     ) AS ｶｳﾝﾄ3単価"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 旧店舗FC企業修正.[勤怠確認区分]"
        xSql = xSql & "     ELSE 所属企業修正.[勤怠確認区分]"
        xSql = xSql & "     END AS 勤怠確認区分"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 旧店舗FC企業修正.[勤怠応援区分]"
        xSql = xSql & "     ELSE 所属企業修正.[勤怠応援区分]"
        xSql = xSql & "     END AS 勤怠応援区分"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 旧FC勤怠基本.[退勤時間]"
        xSql = xSql & "     ELSE 所属勤怠基本.[退勤時間]"
        xSql = xSql & "     END AS 退勤時間まるめ分"
        xSql = xSql & "    ,CASE WHEN 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 旧FC勤怠基本.[交通費加算区分]"
        xSql = xSql & "     ELSE 所属勤怠基本.[交通費加算区分]"
        xSql = xSql & "     END AS 交通費加算区分"
        xSql = xSql & "    ,[M_社員].[交通費]"
        xSql = xSql & "    ,[M_社員].[新店舗CD]"
        xSql = xSql & "    ,[M_社員].[新部署CD]"
        xSql = xSql & "    ,新店舗.業態CD AS 新業態CD"
        xSql = xSql & "    ,新店舗.FCｵｰﾅｰ企業CD AS 新FCｵｰﾅｰ企業CD"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN (CASE WHEN [M_社員].[社員区分] = 0 THEN 新FC勤怠基本.[締日] ELSE 新FC勤怠基本.[締日PA] END)"
        xSql = xSql & "     ELSE (CASE WHEN [M_社員].[社員区分] = 0 THEN 所属勤怠基本.[締日] ELSE 所属勤怠基本.[締日PA] END)"
        xSql = xSql & "     END AS 新締日"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN (CASE WHEN [M_社員].[社員区分] = 0 THEN 新FC勤怠基本.[月度ﾌﾗｸﾞ] ELSE 新FC勤怠基本.[月度ﾌﾗｸﾞPA] END)"
        xSql = xSql & "     ELSE (CASE WHEN [M_社員].[社員区分] = 0 THEN 所属勤怠基本.[月度ﾌﾗｸﾞ] ELSE 所属勤怠基本.[月度ﾌﾗｸﾞPA] END)"
        xSql = xSql & "     END AS 新月度ﾌﾗｸﾞ"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 新FC勤怠基本.[日付切替時刻]"
        xSql = xSql & "     ELSE 所属勤怠基本.[日付切替時刻]"
        xSql = xSql & "     END AS 新日付切替時刻"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 新FC勤怠基本.[金額計算端数]"
        xSql = xSql & "     ELSE 所属勤怠基本.[金額計算端数]"
        xSql = xSql & "     END AS 新金額計算端数"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 新FC勤怠基本.[出勤時間]"
        xSql = xSql & "     ELSE 所属勤怠基本.[出勤時間]"
        xSql = xSql & "     END AS 新出勤時間まるめ分"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 新FC勤怠基本.[休憩時間]"
        xSql = xSql & "     ELSE 所属勤怠基本.[休憩時間]"
        xSql = xSql & "     END AS 新休憩時間まるめ分"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 新FC勤怠基本.[休憩時間まるめ区分]"
        xSql = xSql & "     ELSE 所属勤怠基本.[休憩時間まるめ区分]"
        xSql = xSql & "     END AS 新休憩時間まるめ区分"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 新FC勤怠基本.[人件費まるめ区分]"
        xSql = xSql & "     ELSE 所属勤怠基本.[人件費まるめ区分]"
        xSql = xSql & "     END AS 新人件費まるめ区分"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 新FC勤怠基本.[人件費適用区分]"
        xSql = xSql & "     ELSE 所属勤怠基本.[人件費適用区分]"
        xSql = xSql & "     END AS 新人件費適用区分"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 新FC勤怠基本.[月給計上]"
        xSql = xSql & "     ELSE 所属勤怠基本.[月給計上]"
        xSql = xSql & "     END AS 新月給計上"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 新FC勤怠基本.[交通費計上]"
        xSql = xSql & "     ELSE 所属勤怠基本.[交通費計上]"
        xSql = xSql & "     END AS 新交通費計上"
        xSql = xSql & "    ,ISNULL(新店舗勤怠基本交通費.[交通費],"
        xSql = xSql & "            ISNULL(CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "                   THEN 新店舗FC勤怠基本交通費.[交通費]"
        xSql = xSql & "                   ELSE 所属企業勤怠基本交通費.[交通費]"
        xSql = xSql & "                   END, 0)"
        xSql = xSql & "     ) AS 新勤怠基本交通費"
        xSql = xSql & "    ,ISNULL(新店舗カウント単価設定.[ｶｳﾝﾄ1単価],"
        xSql = xSql & "            ISNULL(CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "                   THEN 新店舗FCカウント単価設定.[ｶｳﾝﾄ1単価]"
        xSql = xSql & "                   ELSE 所属企業カウント単価設定.[ｶｳﾝﾄ1単価]"
        xSql = xSql & "                   END, 0)"
        xSql = xSql & "     ) AS 新ｶｳﾝﾄ1単価"
        xSql = xSql & "    ,ISNULL(新店舗カウント単価設定.[ｶｳﾝﾄ2単価],"
        xSql = xSql & "            ISNULL(CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "                   THEN 新店舗FCカウント単価設定.[ｶｳﾝﾄ2単価]"
        xSql = xSql & "                   ELSE 所属企業カウント単価設定.[ｶｳﾝﾄ2単価]"
        xSql = xSql & "                   END, 0)"
        xSql = xSql & "     ) AS 新ｶｳﾝﾄ2単価"
        xSql = xSql & "    ,ISNULL(新店舗カウント単価設定.[ｶｳﾝﾄ3単価],"
        xSql = xSql & "            ISNULL(CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "                   THEN 新店舗FCカウント単価設定.[ｶｳﾝﾄ3単価]"
        xSql = xSql & "                   ELSE 所属企業カウント単価設定.[ｶｳﾝﾄ3単価]"
        xSql = xSql & "                   END, 0)"
        xSql = xSql & "     ) AS 新ｶｳﾝﾄ3単価"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 新店舗FC企業修正.[勤怠確認区分]"
        xSql = xSql & "     ELSE 所属企業修正.[勤怠確認区分]"
        xSql = xSql & "     END AS 新勤怠確認区分"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 新店舗FC企業修正.[勤怠応援区分]"
        xSql = xSql & "     ELSE 所属企業修正.[勤怠応援区分]"
        xSql = xSql & "     END AS 新勤怠応援区分"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 新FC勤怠基本.[退勤時間]"
        xSql = xSql & "     ELSE 所属勤怠基本.[退勤時間]"
        xSql = xSql & "     END AS 新退勤時間まるめ分"
        xSql = xSql & "    ,CASE WHEN 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "     THEN 新FC勤怠基本.[交通費加算区分]"
        xSql = xSql & "     ELSE 所属勤怠基本.[交通費加算区分]"
        xSql = xSql & "     END AS 新交通費加算区分"
        xSql = xSql & "    ,[M_社員].[新交通費]"
        xSql = xSql & "    ,[M_社員].[新交通費開始日]"
        xSql = xSql & "  FROM [M_社員] WITH(NOLOCK)"
        xSql = xSql & "  LEFT JOIN [M_店舗]"
        xSql = xSql & "    AS 旧店舗 WITH(NOLOCK)"
        xSql = xSql & "    ON 旧店舗.[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & "   AND 旧店舗.[店舗CD] = [M_社員].[店舗CD]"
        xSql = xSql & "  LEFT JOIN [M_店舗]"
        xSql = xSql & "    AS 新店舗 WITH(NOLOCK)"
        xSql = xSql & "    ON 新店舗.[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & "   AND 新店舗.[店舗CD] = [M_社員].[新店舗CD]"
        xSql = xSql & "  LEFT JOIN [M_企業修正]"
        xSql = xSql & "    AS 所属企業修正 WITH(NOLOCK)"
        xSql = xSql & "    ON 所属企業修正.[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & "  LEFT JOIN [M_企業修正]"
        xSql = xSql & "    AS 旧店舗FC企業修正 WITH(NOLOCK)"
        xSql = xSql & "    ON 旧店舗FC企業修正.[企業CD] = 旧店舗.[FCｵｰﾅｰ企業CD]"
        xSql = xSql & "  LEFT JOIN [M_企業修正]"
        xSql = xSql & "    AS 新店舗FC企業修正 WITH(NOLOCK)"
        xSql = xSql & "    ON 新店舗FC企業修正.[企業CD] = 新店舗.[FCｵｰﾅｰ企業CD]"
        xSql = xSql & "  LEFT JOIN [M_勤怠基本]"
        xSql = xSql & "    AS 所属勤怠基本 WITH(NOLOCK)"
        xSql = xSql & "    ON 所属勤怠基本.[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & "  LEFT JOIN [M_勤怠基本]"
        xSql = xSql & "    AS 旧FC勤怠基本 WITH(NOLOCK)"
        xSql = xSql & "    ON 旧FC勤怠基本.[企業CD] = 旧店舗FC企業修正.[企業CD]"
        xSql = xSql & "   AND 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "  LEFT JOIN [M_勤怠基本]"
        xSql = xSql & "    AS 新FC勤怠基本 WITH(NOLOCK)"
        xSql = xSql & "    ON 新FC勤怠基本.[企業CD] = 新店舗FC企業修正.[企業CD]"
        xSql = xSql & "   AND 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "  LEFT JOIN [M_勤怠基本交通費]"
        xSql = xSql & "    AS 旧店舗勤怠基本交通費 WITH(NOLOCK)"
        xSql = xSql & "    ON 旧店舗勤怠基本交通費.[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & "   AND 旧店舗勤怠基本交通費.[店舗CD] = [M_社員].[店舗CD]"
        xSql = xSql & "  LEFT JOIN [M_勤怠基本交通費]"
        xSql = xSql & "    AS 新店舗勤怠基本交通費 WITH(NOLOCK)"
        xSql = xSql & "    ON 新店舗勤怠基本交通費.[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & "   AND 新店舗勤怠基本交通費.[店舗CD] = [M_社員].[新店舗CD]"
        xSql = xSql & "  LEFT JOIN [M_勤怠基本交通費]"
        xSql = xSql & "    AS 所属企業勤怠基本交通費 WITH(NOLOCK)"
        xSql = xSql & "    ON 所属企業勤怠基本交通費.[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & "   AND 所属企業勤怠基本交通費.[店舗CD] = 0"
        xSql = xSql & "  LEFT JOIN [M_勤怠基本交通費]"
        xSql = xSql & "    AS 旧店舗FC勤怠基本交通費 WITH(NOLOCK)"
        xSql = xSql & "    ON 旧店舗FC勤怠基本交通費.[企業CD] = 旧店舗FC企業修正.[企業CD]"
        xSql = xSql & "   AND 旧店舗FC勤怠基本交通費.[店舗CD] = 0"
        xSql = xSql & "   AND 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "  LEFT JOIN [M_勤怠基本交通費]"
        xSql = xSql & "    AS 新店舗FC勤怠基本交通費 WITH(NOLOCK)"
        xSql = xSql & "    ON 新店舗FC勤怠基本交通費.[企業CD] = 新店舗FC企業修正.[企業CD]"
        xSql = xSql & "   AND 新店舗FC勤怠基本交通費.[店舗CD] = 0"
        xSql = xSql & "   AND 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "  LEFT JOIN [M_勤怠基本ｶｳﾝﾄ単価設定]"
        xSql = xSql & "    AS 旧店舗カウント単価設定 WITH(NOLOCK)"
        xSql = xSql & "    ON 旧店舗カウント単価設定.[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & "   AND 旧店舗カウント単価設定.[店舗CD] = [M_社員].[店舗CD]"
        xSql = xSql & "  LEFT JOIN [M_勤怠基本ｶｳﾝﾄ単価設定]"
        xSql = xSql & "    AS 新店舗カウント単価設定 WITH(NOLOCK)"
        xSql = xSql & "    ON 新店舗カウント単価設定.[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & "   AND 新店舗カウント単価設定.[店舗CD] = [M_社員].[新店舗CD]"
        xSql = xSql & "  LEFT JOIN [M_勤怠基本ｶｳﾝﾄ単価設定]"
        xSql = xSql & "    AS 所属企業カウント単価設定 WITH(NOLOCK)"
        xSql = xSql & "    ON 所属企業カウント単価設定.[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & "   AND 所属企業カウント単価設定.[店舗CD] = 0"
        xSql = xSql & "  LEFT JOIN [M_勤怠基本ｶｳﾝﾄ単価設定]"
        xSql = xSql & "    AS 旧店舗FCカウント単価設定 WITH(NOLOCK)"
        xSql = xSql & "    ON 旧店舗FCカウント単価設定.[企業CD] = 旧店舗FC企業修正.[企業CD]"
        xSql = xSql & "   AND 旧店舗FCカウント単価設定.[店舗CD] = 0"
        xSql = xSql & "   AND 旧店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "  LEFT JOIN [M_勤怠基本ｶｳﾝﾄ単価設定]"
        xSql = xSql & "    AS 新店舗FCカウント単価設定 WITH(NOLOCK)"
        xSql = xSql & "    ON 新店舗FCカウント単価設定.[企業CD] = 新店舗FC企業修正.[企業CD]"
        xSql = xSql & "   AND 新店舗FCカウント単価設定.[店舗CD] = 0"
        xSql = xSql & "   AND 新店舗FC企業修正.[FC店舗設定] = 1"
        xSql = xSql & "  WHERE [M_社員].[企業CD] = ?"
        xSql = xSql & "    AND [M_社員].[社員CD] = ?"
        Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(xShainCd, 8, 0)  '社員CD, numeric(8, 0)
        xParameterList.RecompileOption = G_CON_RECOMPILE_FORCE   '改修前準拠のためRECOMPILEあり
        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "GetShainSetting(vbs_clsShainSetting.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            GetShainSetting = SQL_DATA_NONE
            Set xParameterList = Nothing
            Exit Function
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                GetShainSetting = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                GetShainSetting = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        Set xParameterList = Nothing

		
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
		m_KotsuhiLimit      = cfKintaiCommon_CStr(xTempTbl(87, 0))
		m_NewTenpoStartYMD  = cfKintaiCommon_CStr(xTempTbl(88, 0))
		For xIdx = 0 To 1
			m_TenpoCd(xIdx)            = cfKintaiCommon_CStr(xTempTbl( 89 + (xIdx * 24), 0))
			m_BushoCd(xIdx)            = cfKintaiCommon_CStr(xTempTbl( 90 + (xIdx * 24), 0))
			m_GyotaiCd(xIdx)           = cfKintaiCommon_CStr(xTempTbl( 91 + (xIdx * 24), 0))
			m_FCOwnerKigyoCd(xIdx)     = cfKintaiCommon_CStr(xTempTbl( 92 + (xIdx * 24), 0))
			m_ShimeDay(xIdx)           = cfKintaiCommon_CStr(xTempTbl( 93 + (xIdx * 24), 0))
			m_GatsudoFlag(xIdx)        = cfKintaiCommon_CStr(xTempTbl( 94 + (xIdx * 24), 0))
			m_DateChangeTime(xIdx)     = cfKintaiCommon_CStr(xTempTbl( 95 + (xIdx * 24), 0))
			m_KingakuHasu(xIdx)        = cfKintaiCommon_CStr(xTempTbl( 96 + (xIdx * 24), 0))
			m_ShukkinMarumeMin(xIdx)   = cfKintaiCommon_CStr(xTempTbl( 97 + (xIdx * 24), 0))
			m_KyukeiMarumeMin(xIdx)    = cfKintaiCommon_CStr(xTempTbl( 98 + (xIdx * 24), 0))
			m_KyukeiMarumeKbn(xIdx)    = cfKintaiCommon_CStr(xTempTbl( 99 + (xIdx * 24), 0))
			m_JinkenhiMarume(xIdx)     = cfKintaiCommon_CStr(xTempTbl(100 + (xIdx * 24), 0))
			m_JinkenhiKubun(xIdx)      = cfKintaiCommon_CStr(xTempTbl(101 + (xIdx * 24), 0))
			m_GekkyuKeijyo(xIdx)       = cfKintaiCommon_CStr(xTempTbl(102 + (xIdx * 24), 0))
			m_KotsuhiKeijyo(xIdx)      = cfKintaiCommon_CStr(xTempTbl(103 + (xIdx * 24), 0))
			m_KintaiKihonKotsuhi(xIdx) = cfKintaiCommon_CStr(xTempTbl(104 + (xIdx * 24), 0))
			m_Count1Tanka(xIdx)        = cfKintaiCommon_CStr(xTempTbl(105 + (xIdx * 24), 0))
			m_Count2Tanka(xIdx)        = cfKintaiCommon_CStr(xTempTbl(106 + (xIdx * 24), 0))
			m_Count3Tanka(xIdx)        = cfKintaiCommon_CStr(xTempTbl(107 + (xIdx * 24), 0))
			m_KintaiKakuninKubun(xIdx) = cfKintaiCommon_CStr(xTempTbl(108 + (xIdx * 24), 0))
			m_KintaiOuenKubun(xIdx)    = cfKintaiCommon_CStr(xTempTbl(109 + (xIdx * 24), 0))
			m_TaikinMarumeMin(xIdx)    = cfKintaiCommon_CStr(xTempTbl(110 + (xIdx * 24), 0))
			m_KotuhiKasanKubun(xIdx)   = cfKintaiCommon_CStr(xTempTbl(111 + (xIdx * 24), 0))
			m_Kotsuhi(xIdx)            = cfKintaiCommon_CStr(xTempTbl(112 + (xIdx * 24), 0))
		Next
		m_NewKotsuhiStartYMD  = cfKintaiCommon_CStr(xTempTbl(137, 0))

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
    '*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
    '*              : Rev 17.9.12  No.16_070 【その他】サーバ負荷とエラー対策(s-9)・祝祭日マスタを配列にキャッシュ by 吉村
	'************************************************************************
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
        Dim xResultCode
        Dim xParameterList
        Dim xYearF
        Dim xYearT
        Dim xIdx
        Dim xTempIdx
        
		KijyunDate = xYMD
		KijyunDateSyukusaiFlag = 0
        
        If m_HolidaysCached Then
            '基準日の年の祝祭日キャッシュがなければキャッシュ更新（1年）
            xYearF = CLng(Left(xYMD, 4))
            xYearT = xYearF
            For xIdx = 0 To UBound(m_HolidaysYearList)
                If m_HolidaysYearList(xIdx) = xYearF Then
                    xYearF = 0
                    Exit For
                End If
            Next
        Else
            '初回は祝祭日キャッシュ更新（5年）
            xYearF = CLng(Left(xYMD, 4)) - 2
            xYearT = xYearF + 4
        End If
        If xYearF > 0 Then
            Set xParameterList = New ParameterList
            'SQL生成(祝祭日キャッシュ更新)
            xSql = ""
            xSql = xSql & "SELECT 年月日"
            xSql = xSql & "  FROM M_祝祭日 WITH(NOLOCK)"
            xSql = xSql & " WHERE 年月日 BETWEEN ? AND ?"
            Call xParameterList.AddVarchar(xYearF & "/01/01", 10)   '年月日, varchar(10)
            Call xParameterList.AddVarchar(xYearT & "/12/31", 10)   '年月日, varchar(10)
            
            xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "SetKijyunYMD(vbs_clsShainSetting.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
                If m_HolidaysCached Then
                    xIdx = UBound(m_HolidaysYearList) + 1
                    ReDim Preserve m_HolidaysYearList(xIdx)
                    m_HolidaysYearList(xIdx) = xYearF
                    
                    xIdx = UBound(m_HolidaysList)
                    ReDim Preserve m_HolidaysList(xIdx + xTempCnt - 1)
                Else
                    ReDim m_HolidaysYearList(4)
                    For xIdx = 0 To 4
                        m_HolidaysYearList(xIdx) = xYearF + xIdx
                    Next
                    xIdx = 0
                    ReDim m_HolidaysList(xTempCnt - 1)
                End If
                For xTempIdx = 0 To UBound(xTempTbl, 2)
                    m_HolidaysList(xIdx + xTempIdx) = xTempTbl(0, xTempIdx)
                Next
            Case Else
                'SQL_NG,SQL_DATA_NONE
            End Select
            
            m_HolidaysCached = True
        End If
        
        '祝祭日判定
        For xIdx = 0 To UBound(m_HolidaysList)
            If m_HolidaysList(xIdx) = xYMD Then
                KijyunDateSyukusaiFlag = 1
                Exit For
            End If
        Next
	End Sub
	
End Class


%>
