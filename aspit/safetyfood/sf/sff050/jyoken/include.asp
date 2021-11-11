<!-- Rev 21.11.11 include.asp -->
<%
'************************************************************************
'*  ファイル名  : include.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 20.7.31）
'*  更新履歴    : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'*              : Rev 21.11.11 【保守対応】「ネット通販サイン」ラベル変更のお願い by 鈴木
'************************************************************************
Response.Charset = "Shift_JIS"
	
	'■定数宣言
	'検索条件インデックス
	Const P_CON_JYOKEN_ID                       = 0		'検索ID
	Const P_CON_JYOKEN_KKSHNCODE_FROM           = 1		'KK商品コードFrom
	Const P_CON_JYOKEN_KKSHNCODE_TO             = 2		'KK商品コードTo
	Const P_CON_JYOKEN_KKSHNCODE_KUBUN          = 3		'KK商品コード区分
	Const P_CON_JYOKEN_JANCODE_FROM             = 4		'JANコードFrom
	Const P_CON_JYOKEN_JANCODE_TO               = 5		'JANコードTo
	Const P_CON_JYOKEN_JANCODE_KUBUN            = 6		'JANコード区分
	Const P_CON_JYOKEN_JICODE_FROM              = 7		'JIコードFrom
	Const P_CON_JYOKEN_JICODE_TO                = 8		'JIコードTo
	Const P_CON_JYOKEN_JICODE_KUBUN             = 9		'JIコード区分
	Const P_CON_JYOKEN_MKPBCODE_FROM            = 10	'メーカープライベートコードFrom
	Const P_CON_JYOKEN_MKPBCODE_TO              = 11	'メーカープライベートコードTo
	Const P_CON_JYOKEN_MKPBCODE_KUBUN           = 12	'メーカープライベートコード区分
	Const P_CON_JYOKEN_SHNNM                    = 13	'商品名称
	Const P_CON_JYOKEN_SHNNM_KUBUN              = 14	'商品名称区分
	Const P_CON_JYOKEN_KIKAKU                   = 15	'規格
	Const P_CON_JYOKEN_KIKAKU_KUBUN             = 16	'規格区分
	Const P_CON_JYOKEN_PBSHN_FLAG               = 17	'PB商品フラグ
	Const P_CON_JYOKEN_KIJYUNDATE               = 18	'基準日
	Const P_CON_JYOKEN_SHOHINBUMON              = 19	'商品部門
	Const P_CON_JYOKEN_TOUKEIBUMON              = 20	'統計部門
	Const P_CON_JYOKEN_JANMKCODE                = 21	'JANメーカーコード
	Const P_CON_JYOKEN_JANMKNAME                = 22	'JANメーカー名
	Const P_CON_JYOKEN_JANMKNAME_KUBUN          = 23	'JANメーカー名区分
	Const P_CON_JYOKEN_MKCODE                   = 24	'メーカーコード
	Const P_CON_JYOKEN_MKNAME                   = 25	'メーカー名
	Const P_CON_JYOKEN_MKNAME_KUBUN             = 26	'メーカー名区分
	Const P_CON_JYOKEN_TOUKEICODE               = 27	'統計コード
	Const P_CON_JYOKEN_GYOMUYO_KUBUN            = 28	'業務用区分
	Const P_CON_JYOKEN_CATEGORI_DAI             = 29	'カテゴリ(大)
	Const P_CON_JYOKEN_CATEGORI_CHU             = 30	'カテゴリ(中)
	Const P_CON_JYOKEN_CATEGORI_SHO             = 31	'カテゴリ(小)
	Const P_CON_JYOKEN_CATEGORI_SHOHIN          = 32	'カテゴリ商品群
	Const P_CON_JYOKEN_YOSAN_GROUP              = 33	'予算グループコード
	Const P_CON_JYOKEN_YOSAN_KANRI              = 34	'予算管理コード
	Const P_CON_JYOKEN_YOURYO_FROM              = 35	'容量From
	Const P_CON_JYOKEN_YOURYO_TO                = 36	'容量To
	Const P_CON_JYOKEN_YOURYO_KUBUN             = 37	'容量区分
	Const P_CON_JYOKEN_YOUKIKEITAI              = 38	'容器形態
	Const P_CON_JYOKEN_HOZONHOUHOU              = 39	'保存方法
	Const P_CON_JYOKEN_IRISU_FROM               = 40	'入数From
	Const P_CON_JYOKEN_IRISU_TO                 = 41	'入数To
	Const P_CON_JYOKEN_IRISU_KUBUN              = 42	'入数区分
	Const P_CON_JYOKEN_HUTEIKAN                 = 43	'不定貫
	Const P_CON_JYOKEN_SPSPEC_KUBUN             = 44	'SPスペック区分
	Const P_CON_JYOKEN_ENDSALE_FLAG             = 45	'終売品フラグ
	Const P_CON_JYOKEN_RENEWAL_SHOHIN_FLAG      = 46	'リニューアル商品フラグ
	Const P_CON_JYOKEN_URIBA_BUMON              = 47	'売場部門
	Const P_CON_JYOKEN_KIBOUKOURIKAKAKU_FROM    = 48	'希望小売価格From
	Const P_CON_JYOKEN_KIBOUKOURIKAKAKU_TO      = 49	'希望小売価格To
	Const P_CON_JYOKEN_KIBOUKOURIKAKAKU_KUBUN   = 50	'希望小売価格区分
	Const P_CON_JYOKEN_KAIKEITANNI              = 51	'会計単位
	Const P_CON_JYOKEN_SHIIRESAKICODE           = 52	'仕入先コード
	Const P_CON_JYOKEN_SHIIRESAKINAME           = 53	'仕入先名
	Const P_CON_JYOKEN_SHIIRETANKA_FROM         = 54	'仕入単価From
	Const P_CON_JYOKEN_SHIIRETANKA_TO           = 55	'仕入単価To
	Const P_CON_JYOKEN_SHIIRETANKA_KUBUN        = 56	'仕入単価区分
	Const P_CON_JYOKEN_KOURITANKA_FROM          = 57	'小売単価From
	Const P_CON_JYOKEN_KOURITANKA_TO            = 58	'小売単価To
	Const P_CON_JYOKEN_KOURITANKA_KUBUN         = 59	'小売単価区分
	Const P_CON_JYOKEN_SHURUI_TASTE             = 60	'酒類味
	Const P_CON_JYOKEN_SHUBETSU_DOSU            = 61	'種別度数
	Const P_CON_JYOKEN_SHURUI_TYPE1             = 62	'酒類タイプⅠ
	Const P_CON_JYOKEN_JII_SHURUI_BUNRUI        = 63	'JII酒類分類
	Const P_CON_JYOKEN_SHURUI_TYPE2             = 64	'酒類タイプⅡ
	Const P_CON_JYOKEN_KEYWORD1                 = 65	'キーワード１
	Const P_CON_JYOKEN_KEYWORD1_FLAG            = 66	'キーワード１フラグ
	Const P_CON_JYOKEN_KEYWORD1_TARGET          = 67	'キーワード１対象
	Const P_CON_JYOKEN_KEYWORD2                 = 68	'キーワード２
	Const P_CON_JYOKEN_KEYWORD2_FLAG            = 69	'キーワード２フラグ
	Const P_CON_JYOKEN_KEYWORD2_TARGET          = 70	'キーワード２対象
	Const P_CON_JYOKEN_ALLERGEN                 = 71	'アレルゲン
	Const P_CON_JYOKEN_ALLERGEN_KUBUN           = 72	'アレルゲン区分
	Const P_CON_JYOKEN_ALLERGEN_FLAG            = 73	'アレルゲンフラグ
	Const P_CON_JYOKEN_GENSANKOKU               = 74	'原産国
	Const P_CON_JYOKEN_GENSANKOKU_KUBUN         = 75	'原産国区分
	Const P_CON_JYOKEN_GENZAIRYO                = 76	'原材料
	Const P_CON_JYOKEN_GENZAIRYO_FLAG           = 77	'原材料フラグ
	Const P_CON_JYOKEN_GENZAIRYOGENSANCHI       = 78	'原材料原産地
	Const P_CON_JYOKEN_GENZAIRYOGENSANCHI_KUBUN = 79	'原材料原産地
	Const P_CON_JYOKEN_SEISANTODOUHUKEN         = 80	'生産都道府県
	Const P_CON_JYOKEN_SEISANTODOUHUKEN_KUBUN   = 81	'生産都道府県
	Const P_CON_JYOKEN_RICETRACEABILITY         = 82	'米トレーサビリティ
	Const P_CON_JYOKEN_RICEDENGIMU              = 83	'伝達義務対象原材料名
	Const P_CON_JYOKEN_RICESANCHIMETHOD         = 84	'産地情報伝達方法
	Const P_CON_JYOKEN_RICESANCHI               = 85	'米原料産地情報
	Const P_CON_JYOKEN_KIKAN_FROM               = 86	'期間From
	Const P_CON_JYOKEN_KIKAN_TO                 = 87	'期間To
	Const P_CON_JYOKEN_KIKAN_KUBUN_HATSUBAI_DATE      = 88	'期間区分_発売日
	Const P_CON_JYOKEN_KIKAN_KUBUN_TOUROKU_DATE       = 89	'期間区分_登録日
	Const P_CON_JYOKEN_KIKAN_KUBUN_RENEWAL_DATE       = 90	'期間区分_ﾘﾆｭｰｱﾙ日
	Const P_CON_JYOKEN_KIKAN_KUBUN_SYUBAI_DATE        = 91	'期間区分_終売日
	Const P_CON_JYOKEN_KIKAN_KUBUN_KAKAKU_KAITEI_DATE = 92	'期間区分_価格改定日
	Const P_CON_JYOKEN_ALCOHOL_DOSU_FROM              = 93	'アルコール度数From
	Const P_CON_JYOKEN_ALCOHOL_DOSU_TO                = 94	'アルコール度数To
	Const P_CON_JYOKEN_DELICA_SIGN                    = 95	'デリカサイン
	Const P_CON_JYOKEN_NET_TSUHAN_SIGN                = 96	'ネット通販サイン
	Const P_CON_JYOKEN_FROTIL_SIGN                    = 97	'フロチルサイン
	Const P_CON_JYOKEN_DELICA_SIGN_FLAG               = 98	'デリカサインフラグ
	Const P_CON_JYOKEN_NET_TSUHAN_SIGN_FLAG           = 99	'ネット通販サインフラグ
	Const P_CON_JYOKEN_FROTIL_SIGN_FLAG               = 100	'フロチルサインフラグ
	Const P_CON_JYOKEN_GROUP_CD                       = 101	'グループコード
	
	'■変数宣言
	'ワークの検索条件保持配列
	' 列0 : 入力条件
	Dim apintJyoken_WorkJyokenCnt
	Dim aparrJyoken_WorkJyokenTbl()
	apintJyoken_WorkJyokenCnt = 0
	
%>

<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="jyoken_A1_01_KKShnCode.asp"-->
<!--#INCLUDE FILE="jyoken_A1_02_JANCode.asp"-->
<!--#INCLUDE FILE="jyoken_A1_03_JICode.asp"-->
<!--#INCLUDE FILE="jyoken_A1_04_MkPbCode.asp"-->
<!--#INCLUDE FILE="jyoken_A1_05_JanMakerCode.asp"-->
<!--#INCLUDE FILE="jyoken_A1_06_JanMakerName.asp"-->
<!--#INCLUDE FILE="jyoken_A1_07_MakerCode.asp"-->
<!--#INCLUDE FILE="jyoken_A1_08_MakerName.asp"-->
<!--#INCLUDE FILE="jyoken_A1_09_ShnName.asp"-->
<!--#INCLUDE FILE="jyoken_A1_10_Kikaku.asp"-->
<!--#INCLUDE FILE="jyoken_A1_11_PbShnFlag.asp"-->
<!--#INCLUDE FILE="jyoken_A1_12_KijyunDate.asp"-->

<!--#INCLUDE FILE="jyoken_A2_01_ShohinBumon.asp"-->
<!--#INCLUDE FILE="jyoken_A2_02_ToukeiBumon.asp"-->
<!--#INCLUDE FILE="jyoken_A2_07_ToukeiCode.asp"-->
<!--#INCLUDE FILE="jyoken_A2_08_GyoumuyoKubun.asp"-->
<!--#INCLUDE FILE="jyoken_A2_09_CategoryDai.asp"-->
<!--#INCLUDE FILE="jyoken_A2_10_CategoryChu.asp"-->
<!--#INCLUDE FILE="jyoken_A2_11_CategorySho.asp"-->
<!--#INCLUDE FILE="jyoken_A2_12_CategoryShohin.asp"-->
<!--#INCLUDE FILE="jyoken_A2_13_YosanGroup.asp"-->
<!--#INCLUDE FILE="jyoken_A2_14_YosanKanri.asp"-->

<!--#INCLUDE FILE="jyoken_A3_01_TourokuDate.asp"-->
<!--#INCLUDE FILE="jyoken_A3_02_Youryo.asp"-->
<!--#INCLUDE FILE="jyoken_A3_03_YoukiKeitai.asp"-->
<!--#INCLUDE FILE="jyoken_A3_04_HozonHouhou.asp"-->
<!--#INCLUDE FILE="jyoken_A3_05_Irisu.asp"-->
<!--#INCLUDE FILE="jyoken_A3_06_Huteikan.asp"-->
<!--#INCLUDE FILE="jyoken_A3_07_SPSpec.asp"-->
<!--#INCLUDE FILE="jyoken_A3_08_EndSaleFlag.asp"-->
<!--#INCLUDE FILE="jyoken_A3_09_RenewalShohinFlag.asp"-->
<!--#INCLUDE FILE="jyoken_A3_10_UribaBumon.asp"-->
<!--#INCLUDE FILE="jyoken_A3_11_KibouKouriKakaku.asp"-->
<!--#INCLUDE FILE="jyoken_A3_12_KikanDate.asp"-->
<!--#INCLUDE FILE="jyoken_A3_13_DelicaSign.asp"-->
<!--#INCLUDE FILE="jyoken_A3_14_NetTuhanSign.asp"-->
<!--#INCLUDE FILE="jyoken_A3_15_FrotilSign.asp"-->

<!--#INCLUDE FILE="jyoken_A4_01_KaikeiTanni.asp"-->
<!--#INCLUDE FILE="jyoken_A4_02_ShiiresakiCode.asp"-->
<!--#INCLUDE FILE="jyoken_A4_03_ShiiresakiName.asp"-->
<!--#INCLUDE FILE="jyoken_A4_04_ShiireTanka.asp"-->
<!--#INCLUDE FILE="jyoken_A4_05_KakakuKaiteiDate.asp"-->
<!--#INCLUDE FILE="jyoken_A4_06_KouriKakaku.asp"-->

<!--#INCLUDE FILE="jyoken_A5_01_ShuruiTaste.asp"-->
<!--#INCLUDE FILE="jyoken_A5_02_ShubetsuDosu.asp"-->
<!--#INCLUDE FILE="jyoken_A5_03_ShuruiType1.asp"-->
<!--#INCLUDE FILE="jyoken_A5_04_JiiShuruiBunrui.asp"-->
<!--#INCLUDE FILE="jyoken_A5_05_ShuruiType2.asp"-->
<!--#INCLUDE FILE="jyoken_A5_06_AlcoholDosu.asp"-->

<!--#INCLUDE FILE="jyoken_B1_01_KeyWord1.asp"-->
<!--#INCLUDE FILE="jyoken_B1_02_KeyWord1Target.asp"-->
<!--#INCLUDE FILE="jyoken_B2_01_KeyWord2.asp"-->
<!--#INCLUDE FILE="jyoken_B2_02_KeyWord2Target.asp"-->

<!--#INCLUDE FILE="jyoken_C1_01_Allergen.asp"-->

<!--#INCLUDE FILE="jyoken_C2_01_Gensankoku.asp"-->
<!--#INCLUDE FILE="jyoken_C2_02_Genzairyo.asp"-->
<!--#INCLUDE FILE="jyoken_C2_03_GenzairyoGensanchi.asp"-->
<!--#INCLUDE FILE="jyoken_C2_04_SeisanTodouhuken.asp"-->

<!--#INCLUDE FILE="jyoken_C3_01_RiceTraceability.asp"-->
<!--#INCLUDE FILE="jyoken_C3_02_RiceDenGimu.asp"-->
<!--#INCLUDE FILE="jyoken_C3_03_RiceSanchiMethod.asp"-->
<!--#INCLUDE FILE="jyoken_C3_04_RiceSanchi.asp"-->

<!--#INCLUDE FILE="jyoken_Z9_99_Temp.asp"-->


<%
'全条件の入力画面表示用の初期処理
Function afInitialize_Jyoken_AllJyoken(xSessionId, xWorkDateTime, xIndex)
	Dim xSql
	
	afInitialize_Jyoken_AllJyoken = False
	
	'ワークから初期表示用検索条件を取得する
	xSql = "   AND 検索ID    = " & xIndex
	If Not afGetWorkJyoken(xSessionId, xWorkDateTime, xSql) Then
		Exit Function
	End If
	
	'A1
	If afInitialize_Jyoken_KKShnCode          = False Then Exit Function
	If afInitialize_Jyoken_JANCode            = False Then Exit Function
	If afInitialize_Jyoken_JICode             = False Then Exit Function
	If afInitialize_Jyoken_MkPbCode           = False Then Exit Function
	If afInitialize_Jyoken_ShnName            = False Then Exit Function
	If afInitialize_Jyoken_Kikaku             = False Then Exit Function
	If afInitialize_Jyoken_PbShnFlag(xIndex)  = False Then Exit Function
	If afInitialize_Jyoken_KijyunDate         = False Then Exit Function
	'A2
	If afInitialize_Jyoken_ShohinBumon        = False Then Exit Function
	If afInitialize_Jyoken_ToukeiBumon        = False Then Exit Function
	If afInitialize_Jyoken_JanMakerCode       = False Then Exit Function
	If afInitialize_Jyoken_JanMakerName       = False Then Exit Function
	If afInitialize_Jyoken_MakerCode          = False Then Exit Function
	If afInitialize_Jyoken_MakerName          = False Then Exit Function
	If afInitialize_Jyoken_ToukeiCode         = False Then Exit Function
	If afInitialize_Jyoken_GyoumuyoKubun      = False Then Exit Function
	If afInitialize_Jyoken_CategoryDai        = False Then Exit Function
	If afInitialize_Jyoken_CategoryChu        = False Then Exit Function
	If afInitialize_Jyoken_CategorySho        = False Then Exit Function
	If afInitialize_Jyoken_CategoryShohin     = False Then Exit Function
	If afInitialize_Jyoken_YosanGroup(xIndex) = False Then Exit Function
	If afInitialize_Jyoken_YosanKanri         = False Then Exit Function
	'A3
	If afInitialize_Jyoken_KikanDate          = False Then Exit Function
	If afInitialize_Jyoken_Youryo             = False Then Exit Function
	If afInitialize_Jyoken_YoukiKeitai        = False Then Exit Function
	If afInitialize_Jyoken_HozonHouhou        = False Then Exit Function
	If afInitialize_Jyoken_Irisu              = False Then Exit Function
	If afInitialize_Jyoken_Huteikan           = False Then Exit Function
	If afInitialize_Jyoken_SPSpec             = False Then Exit Function
	If afInitialize_Jyoken_DelicaSign         = False Then Exit Function
	If afInitialize_Jyoken_NetTuhanSign       = False Then Exit Function
	If afInitialize_Jyoken_FrotilSign         = False Then Exit Function
	If afInitialize_Jyoken_EndSaleFlag(xIndex) = False Then Exit Function
	If afInitialize_Jyoken_RenewalShohinFlag(xIndex) = False Then Exit Function
	If afInitialize_Jyoken_UribaBumon         = False Then Exit Function
	If afInitialize_Jyoken_KibouKouriKakaku   = False Then Exit Function
	'A4
	If afInitialize_Jyoken_KaikeiTanni        = False Then Exit Function
	If afInitialize_Jyoken_ShiiresakiCode     = False Then Exit Function
	If afInitialize_Jyoken_ShiiresakiName     = False Then Exit Function
	If afInitialize_Jyoken_ShiireTanka        = False Then Exit Function
	If afInitialize_Jyoken_KouriKakaku        = False Then Exit Function
	'A5
	If afInitialize_Jyoken_ShuruiTaste        = False Then Exit Function
	If afInitialize_Jyoken_ShubetsuDosu       = False Then Exit Function
	If afInitialize_Jyoken_ShuruiType1        = False Then Exit Function
	If afInitialize_Jyoken_JiiShuruiBunrui    = False Then Exit Function
	If afInitialize_Jyoken_ShuruiType2        = False Then Exit Function
    If afInitialize_Jyoken_AlcoholDosu        = False Then Exit Function
	'B1
	If afInitialize_Jyoken_KeyWord1           = False Then Exit Function
	If afInitialize_Jyoken_KeyWord1Target     = False Then Exit Function
	'B2
	If afInitialize_Jyoken_KeyWord2           = False Then Exit Function
	If afInitialize_Jyoken_KeyWord2Target     = False Then Exit Function
	'C1
	If afInitialize_Jyoken_Allergen           = False Then Exit Function
	'C2
	If afInitialize_Jyoken_Gensankoku         = False Then Exit Function
	If afInitialize_Jyoken_Genzairyo          = False Then Exit Function
	If afInitialize_Jyoken_GenzairyoGensanchi = False Then Exit Function
	If afInitialize_Jyoken_SeisanTodouhuken   = False Then Exit Function
	'C3
	If afInitialize_Jyoken_RiceTraceability   = False Then Exit Function
	If afInitialize_Jyoken_RiceDenGimu        = False Then Exit Function
	If afInitialize_Jyoken_RiceSanchiMethod   = False Then Exit Function
	If afInitialize_Jyoken_RiceSanchi         = False Then Exit Function
	
	'入力対象となる検索インデックスの既存データを削除
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WM_DFS検索条件"
	xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & xWorkDateTime & "'"
	xSql = xSql & "   AND 検索ID = " & xIndex
	objConn.execute(xSql)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInitialize_Jyoken_AllJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	End If
	
	'ワークから入力済み検索条件を取得する
	xSql = "   AND 検索ID    < " & xIndex
	If Not afGetWorkJyoken(xSessionId, xWorkDateTime, xSql) Then
		Exit Function
	End If
	
	'正常終了
	afInitialize_Jyoken_AllJyoken = True
	
End Function
%>

<%
'検索条件を登録する
Function afRegistWorkJyoken(xSessionId, xWorkDateTime, xJyokenId)
	Dim objBASP
	Dim xSql
	Dim xintTemp
	Dim xarrTemp()
	Dim xIdx
	Dim xGroupCd
	
On Error Resume Next
	
	afRegistWorkJyoken = False
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'----------------------------------------------
	' 検索キーワードを登録(エラー無視)
	'----------------------------------------------
	afRegistKensakuWord(objBASP.Base64(Trim(CStr(Request("hidShnName"    ))), 5))	'商品名
	afRegistKensakuWord(objBASP.Base64(Trim(CStr(Request("hidGenzairyo"  ))), 5))	'原材料
	afRegistKensakuWord(objBASP.Base64(Trim(CStr(Request("hidKeyWord1"   ))), 5))	'キーワード１
	afRegistKensakuWord(objBASP.Base64(Trim(CStr(Request("hidKeyWord2"   ))), 5))	'キーワード２
	afRegistKensakuWord(objBASP.Base64(Trim(CStr(Request("hidRiceDenGimu"))), 5))	'伝達義務対象原材料
	afRegistKensakuWord(objBASP.Base64(Trim(CStr(Request("hidRiceSanchi" ))), 5))	'米原材料産地情報
	err.Clear()
	
	
	'--------------------------------------------------------
	' ① グループコードの取得
	'--------------------------------------------------------
	xGroupCd = ""
	xSql = ""
	xSql = xSql & "SELECT グループコード"
	xSql = xSql & "  FROM UM_K会計単位マスタ WITH(NOLOCK)"
	xSql = xSql & " WHERE 仕入先CD = " & Session("wk_ComCd")
	xSql = xSql & "   AND 会計単位 = '" & Trim(CStr(Request("hidKaikeiTanni"))) & "'"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, xintTemp, xarrTemp, False)
		Case SQL_SUCCESS
			xGroupCd = xarrTemp(0, 0)
		Case SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):会計単位マスタ無し", "Error", SESSION("PROCID"))
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Exit Function
	End Select
	
	
	'--------------------------------------------------------
	' ① 『WM_DFS検索条件』の登録
	'--------------------------------------------------------
	'DELETE
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WM_DFS検索条件"
	xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & xWorkDateTime & "'"
	xSql = xSql & "   AND 検索ID = " & xJyokenId	
	objConn.execute(xSql)
	If err <> 0 Then			
    Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	End If
	'INSERT
	xSql = ""
	xSql = xSql & "INSERT INTO WM_DFS検索条件"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 検索ID"
	xSql = xSql & "     , KK商品コードFrom"
	xSql = xSql & "     , KK商品コードTo"
	xSql = xSql & "     , KK商品コード区分"
	xSql = xSql & "     , JANコードFrom"
	xSql = xSql & "     , JANコードTo"
	xSql = xSql & "     , JANコード区分"
	xSql = xSql & "     , JIコードFrom"
	xSql = xSql & "     , JIコードTo"
	xSql = xSql & "     , JIコード区分"
	xSql = xSql & "     , メーカープライベートコードFrom"
	xSql = xSql & "     , メーカープライベートコードTo"
	xSql = xSql & "     , メーカープライベートコード区分"
	xSql = xSql & "     , 商品名称"
	xSql = xSql & "     , 商品名称区分"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 規格区分"
	xSql = xSql & "     , PB商品フラグ"
	xSql = xSql & "     , 基準日"
	xSql = xSql & "     , 商品部門"
	xSql = xSql & "     , 統計部門"
	xSql = xSql & "     , JANメーカーコード"
	xSql = xSql & "     , JANメーカー名"
	xSql = xSql & "     , JANメーカー区分"
	xSql = xSql & "     , メーカーコード"
	xSql = xSql & "     , メーカー名"
	xSql = xSql & "     , メーカー区分"
	xSql = xSql & "     , 統計コード"
	xSql = xSql & "     , 業務用区分"
	xSql = xSql & "     , カテゴリ大"
	xSql = xSql & "     , カテゴリ中"
	xSql = xSql & "     , カテゴリ小"
	xSql = xSql & "     , カテゴリ商品群"
	xSql = xSql & "     , 予算グループコード"
	xSql = xSql & "     , 予算管理コード"
	xSql = xSql & "     , 容量From"
	xSql = xSql & "     , 容量To"
	xSql = xSql & "     , 容量区分"
	xSql = xSql & "     , 容器形態"
	xSql = xSql & "     , 保存方法"
	xSql = xSql & "     , 入数From"
	xSql = xSql & "     , 入数To"
	xSql = xSql & "     , 入数区分"
	xSql = xSql & "     , 不定貫"
	xSql = xSql & "     , SPスペック区分"
	xSql = xSql & "     , デリカサイン"
	xSql = xSql & "     , ネット通販サイン"
	xSql = xSql & "     , フロチルサイン"
	xSql = xSql & "     , デリカサインフラグ"
	xSql = xSql & "     , ネット通販サインフラグ"
	xSql = xSql & "     , フロチルサインフラグ"
	xSql = xSql & "     , 終売品フラグ"
	xSql = xSql & "     , リニューアル商品フラグ"
	xSql = xSql & "     , 売場部門"
	xSql = xSql & "     , 希望小売価格From"
	xSql = xSql & "     , 希望小売価格To"
	xSql = xSql & "     , 希望小売価格区分"
	xSql = xSql & "     , 会計単位"
	xSql = xSql & "     , 仕入先コード"
	xSql = xSql & "     , 仕入先名"
	xSql = xSql & "     , 仕入単価From"
	xSql = xSql & "     , 仕入単価To"
	xSql = xSql & "     , 仕入単価区分"
	xSql = xSql & "     , 小売単価From"
	xSql = xSql & "     , 小売単価To"
	xSql = xSql & "     , 小売単価区分"
	xSql = xSql & "     , 酒類味"
	xSql = xSql & "     , 種別度数"
	xSql = xSql & "     , 酒類タイプⅠ"
	xSql = xSql & "     , JII酒類分類"
	xSql = xSql & "     , 酒類タイプⅡ"
	xSql = xSql & "     , アルコール度数From"
	xSql = xSql & "     , アルコール度数To"
	xSql = xSql & "     , キーワード１"
	xSql = xSql & "     , キーワード１フラグ"
	xSql = xSql & "     , キーワード１対象"
	xSql = xSql & "     , キーワード２"
	xSql = xSql & "     , キーワード２フラグ"
	xSql = xSql & "     , キーワード２対象"
	xSql = xSql & "     , アレルゲン"
	xSql = xSql & "     , アレルゲン区分"
	xSql = xSql & "     , アレルゲンフラグ"
	xSql = xSql & "     , 原産国"
	xSql = xSql & "     , 原産国区分"
	xSql = xSql & "     , 原材料"
	xSql = xSql & "     , 原材料フラグ"
	xSql = xSql & "     , 原材料原産地"
	xSql = xSql & "     , 原材料原産地区分"
	xSql = xSql & "     , 生産都道府県"
	xSql = xSql & "     , 生産都道府県区分"
	xSql = xSql & "     , 米トレーサビリティ区分"
	xSql = xSql & "     , 伝達義務対象原材料名"
	xSql = xSql & "     , 産地情報伝達方法"
	xSql = xSql & "     , 米原材料産地情報"
	xSql = xSql & "     , 期間From"
	xSql = xSql & "     , 期間To"
	xSql = xSql & "     , 期間区分_発売日"
	xSql = xSql & "     , 期間区分_登録日"
	xSql = xSql & "     , 期間区分_ﾘﾆｭｰｱﾙ日"
	xSql = xSql & "     , 期間区分_終売日"
	xSql = xSql & "     , 期間区分_価格改定日"
	xSql = xSql & "     , グループコード"
	xSql = xSql & ") VALUES ("
	xSql = xSql & "       '" & xSessionId & "'"
	xSql = xSql & "     , '" & xWorkDateTime & "'"
	xSql = xSql & "     ,  " & xJyokenId
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKKShnCodeFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKKShnCodeTo"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidKKShnCodeKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidJANCodeFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidJANCodeTo"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidJANCodeKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidJICodeFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidJICodeTo"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidJICodeKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidMkPbCodeFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidMkPbCodeTo"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidMkPbCodeKubun")))
	xSql = xSql & "     , '" & objBASP.Base64(Trim(CStr(Request("hidShnName"))), 5) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidShnNameKubun")))
	xSql = xSql & "     , '" & objBASP.Base64(Trim(CStr(Request("hidKikaku"))), 5) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidKikakuKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidIncPbShn"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKijyunDate"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidShohinBumon"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidToukeiBumon"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidJanMakerCode"))) & "'"
	xSql = xSql & "     , '" & objBASP.Base64(Trim(CStr(Request("hidJanMakerName"))), 5) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidJanMakerNameKbn")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidMakerCode"))) & "'"
	xSql = xSql & "     , '" & objBASP.Base64(Trim(CStr(Request("hidMakerName"))), 5) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidMakerNameKbn")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidToukeiCode"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidGyoumuyoKubun"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidCategoryDai"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidCategoryChu"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidCategorySho"))) & "'"
	xSql = xSql & "     , '" & objBASP.Base64(Trim(CStr(Request("hidCategoryShohin"))), 5) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidYosanGroup"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidYosanKanri"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidYouryoFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidYouryoTo"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidYouryoKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidYoukiKeitai"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidHozonHouhou"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidIrisuFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidIrisuTo"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidIrisuKubun")))
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidHuteikan")))
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidSPSpecKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidDelicaSign"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidNetTuhanSign"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidFrotilSign"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidDelicaSignFlag")))
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidNetTuhanSignFlag")))
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidFrotilSignFlag")))
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidEndSaleFlag")))
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidRenewalShohinFlag")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidUribaBumon"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKibouKouriKakakuFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKibouKouriKakakuTo"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidKibouKouriKakakuKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKaikeiTanni"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidShiiresakiCode"))) & "'"
	xSql = xSql & "     , '" & objBASP.Base64(Trim(CStr(Request("hidShiiresakiName"))), 5) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidShiireTankaFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidShiireTankaTo"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidShiireTankaKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKouriKakakuFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKouriKakakuTo"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidKouriKakakuKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidShuruiTaste"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidShubetsuDosu"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidShuruiType1"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidJiiShuruiBunrui"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidShuruiType2"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidAlcoholDosuFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidAlcoholDosuTo"))) & "'"
	xSql = xSql & "     , '" & objBASP.Base64(Trim(CStr(Request("hidKeyWord1"))), 5) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidKeyWord1Void")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKeyWord1Target"))) & "'"
	xSql = xSql & "     , '" & objBASP.Base64(Trim(CStr(Request("hidKeyWord2"))), 5) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidKeyWord2Void")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKeyWord2Target"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidAllergenTarget"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidAllergenKubun")))
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidAllergenContami")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidGensankoku"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidGensankokuKubun")))
	xSql = xSql & "     , '" & objBASP.Base64(Trim(CStr(Request("hidGenzairyo"))), 5) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidGenzairyoFlag")))
	xSql = xSql & "     , '" & objBASP.Base64(Trim(CStr(Request("hidGenzairyoGensanchi"))), 5) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidGenzairyoGensanchiKubun")))
	xSql = xSql & "     , '" & objBASP.Base64(Trim(CStr(Request("hidSeisanTodouhuken"))), 5) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidSeisanTodouhukenKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidRiceTraceability"))) & "'"
	xSql = xSql & "     , '" & objBASP.Base64(Trim(CStr(Request("hidRiceDenGimu"))), 5) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidRiceSanchiMethod"))) & "'"
	xSql = xSql & "     , '" & objBASP.Base64(Trim(CStr(Request("hidRiceSanchi"))), 5) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKikanDateFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKikanDateTo"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("chkKikanKubun_HatsubaiDate"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("chkKikanKubun_TourokuDate"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("chkKikanKubun_RenewalDate"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("chkKikanKubun_SyubaiDate"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("chkKikanKubun_KakakuKaiteiDate"))) & "'"
	xSql = xSql & "     , '" & xGroupCd & "'"
	xSql = xSql & ")"
	'SQL実行
	objConn.execute(xSql)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	End If
	
	
	'--------------------------------------------------------
	' ② 『WM_DFS検索条件_自社商品コード』の登録
	'--------------------------------------------------------
	'DELETE
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WM_DFS検索条件_自社商品コード"
	xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & xWorkDateTime & "'"
	xSql = xSql & "   AND 検索ID = " & xJyokenId
	objConn.execute(xSql)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	End If
	'INSERT (入力が有る場合のみ)
	If (CInt(Trim(CStr(Request("hidKKShnCodeKubun")))) = P_CON_SEARCH_KUBUN_CODE_MULTI) _
			And (Trim(CStr(Request("hidKKShnCodeMulti"))) <> "") Then
		'CSVを配列化し、順番にワーク登録
		Dim xstrKKShnCode, xarrKKShnCode
		xarrKKShnCode = Split(Trim(CStr(Request("hidKKShnCodeMulti"))), ",")
        For xIdx = 0 To UBound(xarrKKShnCode)
			xstrKKShnCode = Trim(xarrKKShnCode(xIdx))
			If xstrKKShnCode <> "" Then
				'存在チェック
				xSql = ""
				xSql = xSql & "SELECT 自社商品コード"
				xSql = xSql & "  FROM WM_DFS検索条件_自社商品コード"
				xSql = xSql & " WHERE SESSIONID       = '" & xSessionId & "'"
				xSql = xSql & "   AND 作成日時        = '" & xWorkDateTime & "'"
				xSql = xSql & "   AND 検索ID          =  " & xJyokenId
				xSql = xSql & "   AND 自社商品コード  = '" & xstrKKShnCode & "'"
				'SQL実行
				Select Case cfMkArraySearchDataSecond(xSql, xintTemp, xarrTemp, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
						Exit Function
						
					Case SQL_DATA_NONE
						'データが存在しない場合のみ登録処理を実行
						xSql = ""
						xSql = xSql & "INSERT INTO WM_DFS検索条件_自社商品コード"
						xSql = xSql & "     ( SESSIONID"
						xSql = xSql & "     , 作成日時"
						xSql = xSql & "     , 検索ID"
						xSql = xSql & "     , 自社商品コード"
                        xSql = xSql & "     , 指定順"
						xSql = xSql & ") VALUES ( "
						xSql = xSql & "       '" & xSessionId & "'"
						xSql = xSql & "     , '" & xWorkDateTime & "'"
						xSql = xSql & "     ,  " & xJyokenId
						xSql = xSql & "     , '" & xstrKKShnCode & "'"
                        xSql = xSql & "     ,  " & xIdx
						xSql = xSql & ")"
						'SQL実行
						objConn.execute(xSql)
						If err <> 0 Then
							Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
							Exit Function
						End If
				End Select
			End If
		Next
	End If
	
	
	'--------------------------------------------------------
	' ③ 『WM_DFS検索条件_JANコード』の登録
	'--------------------------------------------------------
	'DELETE
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WM_DFS検索条件_JANコード"
	xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & xWorkDateTime & "'"
	xSql = xSql & "   AND 検索ID = " & xJyokenId
	objConn.execute(xSql)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	End If
	'INSERT (入力が有る場合のみ)
	If (CInt(Trim(CStr(Request("hidJANCodeKubun")))) = P_CON_SEARCH_KUBUN_CODE_MULTI) _
			And (Trim(CStr(Request("hidJANCodeMulti"))) <> "") Then
		'CSVを配列化し、順番にワーク登録
		Dim xstrJANCode, xarrJANCode
		xarrJANCode = Split(Trim(CStr(Request("hidJANCodeMulti"))), ",")
        For xIdx = 0 To UBound(xarrJANCode)
			xstrJANCode = Trim(xarrJANCode(xIdx))
			If xstrJANCode <> "" Then
				'存在チェック
				xSql = ""
				xSql = xSql & "SELECT JANコード"
				xSql = xSql & "  FROM WM_DFS検索条件_JANコード"
				xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
				xSql = xSql & "   AND 作成日時  = '" & xWorkDateTime & "'"
				xSql = xSql & "   AND 検索ID    =  " & xJyokenId
				xSql = xSql & "   AND JANコード = '" & xstrJANCode & "'"
				'SQL実行
				Select Case cfMkArraySearchDataSecond(xSql, xintTemp, xarrTemp, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
						Exit Function
					Case SQL_DATA_NONE
						'データが存在しない場合のみ登録処理を実行
						xSql = ""
						xSql = xSql & "INSERT INTO WM_DFS検索条件_JANコード"
						xSql = xSql & "     ( SESSIONID"
						xSql = xSql & "     , 作成日時"
						xSql = xSql & "     , 検索ID"
						xSql = xSql & "     , JANコード"
                        xSql = xSql & "     , 指定順"
						xSql = xSql & ") VALUES ( "
						xSql = xSql & "       '" & xSessionId & "'"
						xSql = xSql & "     , '" & xWorkDateTime & "'"
						xSql = xSql & "     ,  " & xJyokenId
						xSql = xSql & "     , '" & xstrJANCode & "'"
                        xSql = xSql & "     ,  " & xIdx
						xSql = xSql & ")"
						'SQL実行
						objConn.execute(xSql)
						If err <> 0 Then
							Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
							Exit Function
						End If
				End Select
			End If
		Next
	End If
	
	
	'--------------------------------------------------------
	' ④ 『WM_DFS検索条件_JIコード』の登録
	'--------------------------------------------------------
	'DELETE
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WM_DFS検索条件_JIコード"
	xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & xWorkDateTime & "'"
	xSql = xSql & "   AND 検索ID = " & xJyokenId
	objConn.execute(xSql)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	End If
	'INSERT (入力が有る場合のみ)
	If (CInt(Trim(CStr(Request("hidJICodeKubun")))) = P_CON_SEARCH_KUBUN_CODE_MULTI) _
			And (Trim(CStr(Request("hidJICodeMulti"))) <> "") Then
		'CSVを配列化し、順番にワーク登録
		Dim xstrJICode, xarrJICode
		xarrJICode = Split(Trim(CStr(Request("hidJICodeMulti"))), ",")
        For xIdx = 0 To UBound(xarrJICode)
			xstrJICode = Trim(xarrJICode(xIdx))
			If xstrJICode <> "" Then
				'存在チェック
				xSql = ""
				xSql = xSql & "SELECT JIコード"
				xSql = xSql & "  FROM WM_DFS検索条件_JIコード"
				xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
				xSql = xSql & "   AND 作成日時  = '" & xWorkDateTime & "'"
				xSql = xSql & "   AND 検索ID    =  " & xJyokenId
				xSql = xSql & "   AND JIコード  = '" & xstrJICode & "'"
				'SQL実行
				Select Case cfMkArraySearchDataSecond(xSql, xintTemp, xarrTemp, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
						Exit Function
					Case SQL_DATA_NONE
						'データが存在しない場合のみ登録処理を実行
						xSql = ""
						xSql = xSql & "INSERT INTO WM_DFS検索条件_JIコード"
						xSql = xSql & "     ( SESSIONID"
						xSql = xSql & "     , 作成日時"
						xSql = xSql & "     , 検索ID"
						xSql = xSql & "     , JIコード"
                        xSql = xSql & "     , 指定順"
						xSql = xSql & ") VALUES ( "
						xSql = xSql & "       '" & xSessionId & "'"
						xSql = xSql & "     , '" & xWorkDateTime & "'"
						xSql = xSql & "     ,  " & xJyokenId
						xSql = xSql & "     , '" & xstrJICode & "'"
                        xSql = xSql & "     ,  " & xIdx
						xSql = xSql & ")"
						'SQL実行
						objConn.execute(xSql)
						If err <> 0 Then
							Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
							Exit Function
						End If
				End Select
			End If
		Next
	End If
	
	
	'--------------------------------------------------------
	' ⑤ 『WM_DFS検索条件_メーカープライベートコード』の登録
	'--------------------------------------------------------
	'DELETE
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WM_DFS検索条件_メーカープライベートコード"
	xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & xWorkDateTime & "'"
	xSql = xSql & "   AND 検索ID = " & xJyokenId
	objConn.execute(xSql)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	End If
	'INSERT (入力が有る場合のみ)
	If (CInt(Trim(CStr(Request("hidMkPbCodeKubun")))) = P_CON_SEARCH_KUBUN_CODE_MULTI) _
			And (Trim(CStr(Request("hidMkPbCodeMulti"))) <> "") Then
		'CSVを配列化し、順番にワーク登録
		Dim xstrMkPbCode, xarrMkPbCode
		xarrMkPbCode = Split(Trim(CStr(Request("hidMkPbCodeMulti"))), ",")
        For xIdx = 0 To UBound(xarrMkPbCode)
			xstrMkPbCode = Trim(xarrMkPbCode(xIdx))
			If xstrMkPbCode <> "" Then
				'存在チェック
				xSql = ""
				xSql = xSql & "SELECT *"
				xSql = xSql & "  FROM WM_DFS検索条件_メーカープライベートコード"
				xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
				xSql = xSql & "   AND 作成日時  = '" & xWorkDateTime & "'"
				xSql = xSql & "   AND 検索ID    =  " & xJyokenId
				xSql = xSql & "   AND メーカープライベートコード = '" & xstrMkPbCode & "'"
				'SQL実行
				Select Case cfMkArraySearchDataSecond(xSql, xintTemp, xarrTemp, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
						Exit Function
					Case SQL_DATA_NONE
						'データが存在しない場合のみ登録処理を実行
						xSql = ""
						xSql = xSql & "INSERT INTO WM_DFS検索条件_メーカープライベートコード"
						xSql = xSql & "     ( SESSIONID"
						xSql = xSql & "     , 作成日時"
						xSql = xSql & "     , 検索ID"
						xSql = xSql & "     , メーカープライベートコード"
                        xSql = xSql & "     , 指定順"
						xSql = xSql & ") VALUES ( "
						xSql = xSql & "       '" & xSessionId & "'"
						xSql = xSql & "     , '" & xWorkDateTime & "'"
						xSql = xSql & "     ,  " & xJyokenId
						xSql = xSql & "     , '" & xstrMkPbCode & "'"
                        xSql = xSql & "     ,  " & xIdx
						xSql = xSql & ")"
						'SQL実行
						objConn.execute(xSql)
						If err <> 0 Then
							Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
							Exit Function
						End If
				End Select
			End If
		Next
	End If
	
	'--------------------------------------------------------
	' ⑥ 『WM_DFS検索条件_SPスペック』の登録
	'--------------------------------------------------------
	'DELETE
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WM_DFS検索条件_SPスペック"
	xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & xWorkDateTime & "'"
	xSql = xSql & "   AND 検索ID = " & xJyokenId
	objConn.execute(xSql)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	End If
	'INSERT (入力が有る場合のみ)
	If Trim(CStr(Request("hidSPSpec"))) <> "" Then
		Dim xstrSPSpecCode, xarrSPSpecCode
		xarrSPSpecCode = Split(Trim(CStr(Request("hidSPSpec"))), ",")
		For Each xstrSPSpecCode In xarrSPSpecCode
			xstrSPSpecCode = Trim(xstrSPSpecCode)
			xSql = ""
			xSql = xSql & "INSERT INTO WM_DFS検索条件_SPスペック"
			xSql = xSql & "     ( SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , 検索ID"
			xSql = xSql & "     , SPスペックコード"
			xSql = xSql & ") VALUES ( "
			xSql = xSql & "       '" & xSessionId & "'"
			xSql = xSql & "     , '" & xWorkDateTime & "'"
			xSql = xSql & "     ,  " & xJyokenId
			xSql = xSql & "     , '" & xstrSPSpecCode & "'"
			xSql = xSql & ")"
			'SQL実行
			objConn.execute(xSql)
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
				Exit Function
			End If
		Next
	End If
	
	Set objBASP = Nothing
	
	'正常終了
	afRegistWorkJyoken = True
	
End Function
%>

<%
'ワークから入力済み検索条件を取得する
Function afGetWorkJyoken(xSessionId, xWorkDateTime, xWhereSql)
	Dim xSql
	
	afGetWorkJyoken = False
	
	xSql = ""
	xSql = xSql & "SELECT 検索ID"
	xSql = xSql & "     , KK商品コードFrom"
	xSql = xSql & "     , KK商品コードTo"
	xSql = xSql & "     , KK商品コード区分"
	xSql = xSql & "     , JANコードFrom"
	xSql = xSql & "     , JANコードTo"
	xSql = xSql & "     , JANコード区分"
	xSql = xSql & "     , JIコードFrom"
	xSql = xSql & "     , JIコードTo"
	xSql = xSql & "     , JIコード区分"
	xSql = xSql & "     , メーカープライベートコードFrom"
	xSql = xSql & "     , メーカープライベートコードTo"
	xSql = xSql & "     , メーカープライベートコード区分"
	xSql = xSql & "     , 商品名称"
	xSql = xSql & "     , 商品名称区分"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 規格区分"
	xSql = xSql & "     , PB商品フラグ"
	xSql = xSql & "     , 基準日"
	xSql = xSql & "     , 商品部門"
	xSql = xSql & "     , 統計部門"
	xSql = xSql & "     , JANメーカーコード"
	xSql = xSql & "     , JANメーカー名"
	xSql = xSql & "     , JANメーカー区分"
	xSql = xSql & "     , メーカーコード"
	xSql = xSql & "     , メーカー名"
	xSql = xSql & "     , メーカー区分"
	xSql = xSql & "     , 統計コード"
	xSql = xSql & "     , 業務用区分"
	xSql = xSql & "     , カテゴリ大"
	xSql = xSql & "     , カテゴリ中"
	xSql = xSql & "     , カテゴリ小"
	xSql = xSql & "     , カテゴリ商品群"
	xSql = xSql & "     , 予算グループコード"
	xSql = xSql & "     , 予算管理コード"
	xSql = xSql & "     , 容量From"
	xSql = xSql & "     , 容量To"
	xSql = xSql & "     , 容量区分"
	xSql = xSql & "     , 容器形態"
	xSql = xSql & "     , 保存方法"
	xSql = xSql & "     , 入数From"
	xSql = xSql & "     , 入数To"
	xSql = xSql & "     , 入数区分"
	xSql = xSql & "     , 不定貫"
	xSql = xSql & "     , SPスペック区分"
	xSql = xSql & "     , 終売品フラグ"
	xSql = xSql & "     , リニューアル商品フラグ"
	xSql = xSql & "     , 売場部門"
	xSql = xSql & "     , 希望小売価格From"
	xSql = xSql & "     , 希望小売価格To"
	xSql = xSql & "     , 希望小売価格区分"
	xSql = xSql & "     , 会計単位"
	xSql = xSql & "     , 仕入先コード"
	xSql = xSql & "     , 仕入先名"
	xSql = xSql & "     , 仕入単価From"
	xSql = xSql & "     , 仕入単価To"
	xSql = xSql & "     , 仕入単価区分"
	xSql = xSql & "     , 小売単価From"
	xSql = xSql & "     , 小売単価To"
	xSql = xSql & "     , 小売単価区分"
	xSql = xSql & "     , 酒類味"
	xSql = xSql & "     , 種別度数"
	xSql = xSql & "     , 酒類タイプⅠ"
	xSql = xSql & "     , JII酒類分類"
	xSql = xSql & "     , 酒類タイプⅡ"
	xSql = xSql & "     , キーワード１"
	xSql = xSql & "     , キーワード１フラグ"
	xSql = xSql & "     , キーワード１対象"
	xSql = xSql & "     , キーワード２"
	xSql = xSql & "     , キーワード２フラグ"
	xSql = xSql & "     , キーワード２対象"
	xSql = xSql & "     , アレルゲン"
	xSql = xSql & "     , アレルゲン区分"
	xSql = xSql & "     , アレルゲンフラグ"
	xSql = xSql & "     , 原産国"
	xSql = xSql & "     , 原産国区分"
	xSql = xSql & "     , 原材料"
	xSql = xSql & "     , 原材料フラグ"
	xSql = xSql & "     , 原材料原産地"
	xSql = xSql & "     , 原材料原産地区分"
	xSql = xSql & "     , 生産都道府県"
	xSql = xSql & "     , 生産都道府県区分"
	xSql = xSql & "     , 米トレーサビリティ区分"
	xSql = xSql & "     , 伝達義務対象原材料名"
	xSql = xSql & "     , 産地情報伝達方法"
	xSql = xSql & "     , 米原材料産地情報"
	xSql = xSql & "     , 期間From"
	xSql = xSql & "     , 期間To"
	xSql = xSql & "     , 期間区分_発売日"
	xSql = xSql & "     , 期間区分_登録日"
	xSql = xSql & "     , 期間区分_ﾘﾆｭｰｱﾙ日"
	xSql = xSql & "     , 期間区分_終売日"
	xSql = xSql & "     , 期間区分_価格改定日"
	xSql = xSql & "     , アルコール度数From"
	xSql = xSql & "     , アルコール度数To"
	xSql = xSql & "     , デリカサイン"
	xSql = xSql & "     , ネット通販サイン"
	xSql = xSql & "     , フロチルサイン"
	xSql = xSql & "     , デリカサインフラグ"
	xSql = xSql & "     , ネット通販サインフラグ"
	xSql = xSql & "     , フロチルサインフラグ"
	xSql = xSql & "     , グループコード"
	xSql = xSql & "  FROM WM_DFS検索条件"
	xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND 作成日時  = '" & xWorkDateTime & "'"
	xSql = xSql & xWhereSql
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, apintJyoken_WorkJyokenCnt, aparrJyoken_WorkJyokenTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
	End Select
	
	'正常終了
	afGetWorkJyoken = True
	
End Function
%>


<%
'全条件の入力用HTMLを生成する
Sub asCreateHtml_JyokenInput_AllJyoken(xJyokenName)
    Select Case xJyokenName
		'A1
		Case "ＫＫ商品ｺｰﾄﾞ"         : Call asCreateHtml_JyokenInput_KKShnCode()
		Case "ＪＡＮｺｰﾄﾞ"           : Call asCreateHtml_JyokenInput_JANCode()
		Case "ＪＩｺｰﾄﾞ"             : Call asCreateHtml_JyokenInput_JICode()
		Case "ﾒｰｶｰ商品ｺｰﾄﾞ"         : Call asCreateHtml_JyokenInput_MkPbCode()
		Case "JANﾒｰｶｰｺｰﾄﾞ"          : Call asCreateHtml_JyokenInput_JanMakerCode()
		Case "JANﾒｰｶｰ名"            : Call asCreateHtml_JyokenInput_JanMakerName()
		Case "ﾒｰｶｰｺｰﾄﾞ"             : Call asCreateHtml_JyokenInput_MakerCode()
		Case "ﾒｰｶｰ名"               : Call asCreateHtml_JyokenInput_MakerName()
		Case "商品名称"             : Call asCreateHtml_JyokenInput_ShnName()
		Case "規格"                 : Call asCreateHtml_JyokenInput_Kikaku()
		Case "PB商品"               : Call asCreateHtml_JyokenInput_PbShnFlag()
		Case "基準日"               : Call asCreateHtml_JyokenInput_KijyunDate()
		'A2
		Case "商品部門"             : Call asCreateHtml_JyokenInput_ShohinBumon()
		Case "統計部門"             : Call asCreateHtml_JyokenInput_ToukeiBumon()
		Case "統計ｺｰﾄﾞ"             : Call asCreateHtml_JyokenInput_ToukeiCode()
		Case "業務用区分"           : Call asCreateHtml_JyokenInput_GyoumuyoKubun()
		Case "カテゴリ(大)"         : Call asCreateHtml_JyokenInput_CategoryDai()
		Case "カテゴリ(中)"         : Call asCreateHtml_JyokenInput_CategoryChu()
		Case "カテゴリ(小)"         : Call asCreateHtml_JyokenInput_CategorySho()
		Case "カテゴリ商品群"       : Call asCreateHtml_JyokenInput_CategoryShohin()
		Case "予算グループ"         : Call asCreateHtml_JyokenInput_YosanGroup()
		Case "予算管理"             : Call asCreateHtml_JyokenInput_YosanKanri()
		'A3
		Case "期間"                 : Call asCreateHtml_JyokenInput_KikanDate()
		Case "容量"                 : Call asCreateHtml_JyokenInput_Youryo()
		Case "容器形態"             : Call asCreateHtml_JyokenInput_YoukiKeitai()
		Case "保存方法"             : Call asCreateHtml_JyokenInput_HozonHouhou()
		Case "入数"                 : Call asCreateHtml_JyokenInput_Irisu()
		Case "不定貫"               : Call asCreateHtml_JyokenInput_Huteikan()
		Case "ＳＰスペック"         : Call asCreateHtml_JyokenInput_SPSpec()
		Case "デリカサイン"         : Call asCreateHtml_JyokenInput_DelicaSign()
		Case "和日配サイン"         : Call asCreateHtml_JyokenInput_NetTuhanSign()
		Case "フロチルサイン"       : Call asCreateHtml_JyokenInput_FrotilSign()
		Case "終売商品を含める"     : Call asCreateHtml_JyokenInput_EndSaleFlag()
		Case "リニューアル商品を含める" : Call asCreateHtml_JyokenInput_RenewalShohinFlag()
		Case "売場部門"             : Call asCreateHtml_JyokenInput_UribaBumon()
		Case "希望小売価格"         : Call asCreateHtml_JyokenInput_KibouKouriKakaku()
		'A4
		Case "会計単位"             : Call asCreateHtml_JyokenInput_KaikeiTanni()
		Case "仕入先ｺｰﾄﾞ"           : Call asCreateHtml_JyokenInput_ShiiresakiCode()
		Case "仕入先名"             : Call asCreateHtml_JyokenInput_ShiiresakiName()
		Case "仕入単価"             : Call asCreateHtml_JyokenInput_ShiireTanka()
		Case "小売単価"             : Call asCreateHtml_JyokenInput_KouriKakaku()
		'A5
		Case "酒類味"               : Call asCreateHtml_JyokenInput_ShuruiTaste()
		Case "種別度数"             : Call asCreateHtml_JyokenInput_ShubetsuDosu()
		Case "酒類タイプⅠ"         : Call asCreateHtml_JyokenInput_ShuruiType1()
		Case "ＪＩＩ酒類分類"       : Call asCreateHtml_JyokenInput_JiiShuruiBunrui()
		Case "酒類タイプⅡ"         : Call asCreateHtml_JyokenInput_ShuruiType2()
        Case "アルコール度数"       : Call asCreateHtml_JyokenInput_AlcoholDosu()
		'B1
		Case "ｷｰﾜｰﾄﾞ1"              : Call asCreateHtml_JyokenInput_KeyWord1()
		Case "ｷｰﾜｰﾄﾞ1対象"          : Call asCreateHtml_JyokenInput_KeyWord1Target()
		'B2
		Case "ｷｰﾜｰﾄﾞ2"              : Call asCreateHtml_JyokenInput_KeyWord2()
		Case "ｷｰﾜｰﾄﾞ2対象"          : Call asCreateHtml_JyokenInput_KeyWord2Target()
		'C1
		Case "ｱﾚﾙｹﾞﾝ情報"           : Call asCreateHtml_JyokenInput_Allergen()
		'C2
		Case "原産国"               : Call asCreateHtml_JyokenInput_Gensankoku()
		Case "原材料"               : Call asCreateHtml_JyokenInput_Genzairyo()
		Case "原材料原産地"         : Call asCreateHtml_JyokenInput_GenzairyoGensanchi()
		Case "生産都道府県"         : Call asCreateHtml_JyokenInput_SeisanTodouhuken()
		'C3
		Case "米ﾄﾚｰｻﾋﾞﾘﾃｨ区分"      : Call asCreateHtml_JyokenInput_RiceTraceability()
		Case "伝達義務対象原材料名" : Call asCreateHtml_JyokenInput_RiceDenGimu()
		Case "産地情報伝達方法"     : Call asCreateHtml_JyokenInput_RiceSanchiMethod()
		Case "米原料産地情報"       : Call asCreateHtml_JyokenInput_RiceSanchi()
	End Select
End Sub
%>


<%
'全条件の入力用のJavasriptを生成する
Sub asCreateHtml_JyokenJavascript_AllJyoken()
	'A1
	Call asCreateHtml_JyokenJavascript_KKShnCode()
	Call asCreateHtml_JyokenJavascript_JANCode()
	Call asCreateHtml_JyokenJavascript_JICode()
	Call asCreateHtml_JyokenJavascript_MkPbCode()
	Call asCreateHtml_JyokenJavascript_JanMakerCode()
	Call asCreateHtml_JyokenJavascript_JanMakerName()
	Call asCreateHtml_JyokenJavascript_MakerCode()
	Call asCreateHtml_JyokenJavascript_MakerName()
	Call asCreateHtml_JyokenJavascript_ShnName()
	Call asCreateHtml_JyokenJavascript_Kikaku()
	Call asCreateHtml_JyokenJavascript_PbShnFlag()
	Call asCreateHtml_JyokenJavascript_KijyunDate()
	'A2
	Call asCreateHtml_JyokenJavascript_ShohinBumon()
	Call asCreateHtml_JyokenJavascript_ToukeiBumon()
	Call asCreateHtml_JyokenJavascript_ToukeiCode()
	Call asCreateHtml_JyokenJavascript_GyoumuyoKubun()
	Call asCreateHtml_JyokenJavascript_CategoryDai()
	Call asCreateHtml_JyokenJavascript_CategoryChu()
	Call asCreateHtml_JyokenJavascript_CategorySho()
	Call asCreateHtml_JyokenJavascript_CategoryShohin()
	Call asCreateHtml_JyokenJavascript_YosanGroup()
	Call asCreateHtml_JyokenJavascript_YosanKanri()
	'A3
	Call asCreateHtml_JyokenJavascript_KikanDate()
	Call asCreateHtml_JyokenJavascript_Youryo()
	Call asCreateHtml_JyokenJavascript_YoukiKeitai()
	Call asCreateHtml_JyokenJavascript_HozonHouhou()
	Call asCreateHtml_JyokenJavascript_Irisu()
	Call asCreateHtml_JyokenJavascript_Huteikan()
	Call asCreateHtml_JyokenJavascript_SPSpec()
    Call asCreateHtml_JyokenJavascript_DelicaSign()
    Call asCreateHtml_JyokenJavascript_NetTuhanSign()
    Call asCreateHtml_JyokenJavascript_FrotilSign()
	Call asCreateHtml_JyokenJavascript_EndSaleFlag()
	Call asCreateHtml_JyokenJavascript_RenewalShohinFlag()
	Call asCreateHtml_JyokenJavascript_UribaBumon()
	Call asCreateHtml_JyokenJavascript_KibouKouriKakaku()
	'A4
	Call asCreateHtml_JyokenJavascript_KaikeiTanni()
	Call asCreateHtml_JyokenJavascript_ShiiresakiCode()
	Call asCreateHtml_JyokenJavascript_ShiiresakiName()
	Call asCreateHtml_JyokenJavascript_ShiireTanka()
	Call asCreateHtml_JyokenJavascript_KouriKakaku()
	'A5
	Call asCreateHtml_JyokenJavascript_ShuruiTaste()
	Call asCreateHtml_JyokenJavascript_ShubetsuDosu()
	Call asCreateHtml_JyokenJavascript_ShuruiType1()
	Call asCreateHtml_JyokenJavascript_JiiShuruiBunrui()
	Call asCreateHtml_JyokenJavascript_ShuruiType2()
    Call asCreateHtml_JyokenJavascript_AlcoholDosu()
	'B1
	Call asCreateHtml_JyokenJavascript_KeyWord1()
	Call asCreateHtml_JyokenJavascript_KeyWord1Target()
	'B2
	Call asCreateHtml_JyokenJavascript_KeyWord2()
	Call asCreateHtml_JyokenJavascript_KeyWord2Target()
	'C1
	Call asCreateHtml_JyokenJavascript_Allergen()
	'C2
	Call asCreateHtml_JyokenJavascript_Gensankoku()
	Call asCreateHtml_JyokenJavascript_Genzairyo()
	Call asCreateHtml_JyokenJavascript_GenzairyoGensanchi()
	Call asCreateHtml_JyokenJavascript_SeisanTodouhuken()
	'C3
	Call asCreateHtml_JyokenJavascript_RiceTraceability()
	Call asCreateHtml_JyokenJavascript_RiceDenGimu()
	Call asCreateHtml_JyokenJavascript_RiceSanchiMethod()
	Call asCreateHtml_JyokenJavascript_RiceSanchi()
End Sub
%>

<%
'全条件の入力値セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_AllJyoken()
	'A1
	Call asCreateHtml_Hidden_KKShnCode()
	Call asCreateHtml_Hidden_JANCode()
	Call asCreateHtml_Hidden_JICode()
	Call asCreateHtml_Hidden_MkPbCode()
	Call asCreateHtml_Hidden_JanMakerCode()
	Call asCreateHtml_Hidden_JanMakerName()
	Call asCreateHtml_Hidden_MakerCode()
	Call asCreateHtml_Hidden_MakerName()
	Call asCreateHtml_Hidden_ShnName()
	Call asCreateHtml_Hidden_Kikaku()
	Call asCreateHtml_Hidden_PbShnFlag()
	Call asCreateHtml_Hidden_KijyunDate()
	'A2
	Call asCreateHtml_Hidden_ShohinBumon()
	Call asCreateHtml_Hidden_ToukeiBumon()
	Call asCreateHtml_Hidden_ToukeiCode()
	Call asCreateHtml_Hidden_GyoumuyoKubun()
	Call asCreateHtml_Hidden_CategoryDai()
	Call asCreateHtml_Hidden_CategoryChu()
	Call asCreateHtml_Hidden_CategorySho()
	Call asCreateHtml_Hidden_CategoryShohin()
	Call asCreateHtml_Hidden_YosanGroup()
	Call asCreateHtml_Hidden_YosanKanri()
	'A3
	Call asCreateHtml_Hidden_KikanDate()
	Call asCreateHtml_Hidden_Youryo()
	Call asCreateHtml_Hidden_YoukiKeitai()
	Call asCreateHtml_Hidden_HozonHouhou()
	Call asCreateHtml_Hidden_Irisu()
	Call asCreateHtml_Hidden_Huteikan()
	Call asCreateHtml_Hidden_SPSpec()
    Call asCreateHtml_Hidden_DelicaSign()
    Call asCreateHtml_Hidden_NetTuhanSign()
    Call asCreateHtml_Hidden_FrotilSign()
	Call asCreateHtml_Hidden_EndSaleFlag()
	Call asCreateHtml_Hidden_RenewalShohinFlag()
	Call asCreateHtml_Hidden_UribaBumon()
	Call asCreateHtml_Hidden_KibouKouriKakaku()
	'A4
	Call asCreateHtml_Hidden_KaikeiTanni()
	Call asCreateHtml_Hidden_ShiiresakiCode()
	Call asCreateHtml_Hidden_ShiiresakiName()
	Call asCreateHtml_Hidden_ShiireTanka()
	Call asCreateHtml_Hidden_KouriKakaku()
	'A5
	Call asCreateHtml_Hidden_ShuruiTaste()
	Call asCreateHtml_Hidden_ShubetsuDosu()
	Call asCreateHtml_Hidden_ShuruiType1()
	Call asCreateHtml_Hidden_JiiShuruiBunrui()
	Call asCreateHtml_Hidden_ShuruiType2()
    Call asCreateHtml_Hidden_AlcoholDosu()
	'B1
	Call asCreateHtml_Hidden_KeyWord1()
	Call asCreateHtml_Hidden_KeyWord1Target()
	'B2
	Call asCreateHtml_Hidden_KeyWord2()
	Call asCreateHtml_Hidden_KeyWord2Target()
	'C1
	Call asCreateHtml_Hidden_Allergen()
	'C2
	Call asCreateHtml_Hidden_Gensankoku()
	Call asCreateHtml_Hidden_Genzairyo()
	Call asCreateHtml_Hidden_GenzairyoGensanchi()
	Call asCreateHtml_Hidden_SeisanTodouhuken()
	'C3
	Call asCreateHtml_Hidden_RiceTraceability()
	Call asCreateHtml_Hidden_RiceDenGimu()
	Call asCreateHtml_Hidden_RiceSanchiMethod()
	Call asCreateHtml_Hidden_RiceSanchi()
	'Temp
	Call asCreateHtml_Hidden_Temp()
End Sub
%>

<%
'全条件のAjaxPost用のhiddenのHTMLを生成する
Sub asCreateHtml_AjaxPost_AllJyoken()
	'A1
	Call asCreateHtml_AjaxPost_KKShnCode()
	Call asCreateHtml_AjaxPost_JANCode()
	Call asCreateHtml_AjaxPost_JICode()
	Call asCreateHtml_AjaxPost_MkPbCode()
	Call asCreateHtml_AjaxPost_JanMakerCode()
	Call asCreateHtml_AjaxPost_JanMakerName()
	Call asCreateHtml_AjaxPost_MakerCode()
	Call asCreateHtml_AjaxPost_MakerName()
	Call asCreateHtml_AjaxPost_ShnName()
	Call asCreateHtml_AjaxPost_Kikaku()
	Call asCreateHtml_AjaxPost_PbShnFlag()
	Call asCreateHtml_AjaxPost_KijyunDate()
	'A2
	Call asCreateHtml_AjaxPost_ShohinBumon()
	Call asCreateHtml_AjaxPost_ToukeiBumon()
	Call asCreateHtml_AjaxPost_ToukeiCode()
	Call asCreateHtml_AjaxPost_GyoumuyoKubun()
	Call asCreateHtml_AjaxPost_CategoryDai()
	Call asCreateHtml_AjaxPost_CategoryChu()
	Call asCreateHtml_AjaxPost_CategorySho()
	Call asCreateHtml_AjaxPost_CategoryShohin()
	Call asCreateHtml_AjaxPost_YosanGroup()
	Call asCreateHtml_AjaxPost_YosanKanri()
	'A3
	Call asCreateHtml_AjaxPost_KikanDate()
	Call asCreateHtml_AjaxPost_Youryo()
	Call asCreateHtml_AjaxPost_YoukiKeitai()
	Call asCreateHtml_AjaxPost_HozonHouhou()
	Call asCreateHtml_AjaxPost_Irisu()
	Call asCreateHtml_AjaxPost_Huteikan()
	Call asCreateHtml_AjaxPost_SPSpec()
    Call asCreateHtml_AjaxPost_DelicaSign()
    Call asCreateHtml_AjaxPost_NetTuhanSign()
    Call asCreateHtml_AjaxPost_FrotilSign()
	Call asCreateHtml_AjaxPost_EndSaleFlag()
	Call asCreateHtml_AjaxPost_RenewalShohinFlag()
	Call asCreateHtml_AjaxPost_UribaBumon()
	Call asCreateHtml_AjaxPost_KibouKouriKakaku()
	'A4
	Call asCreateHtml_AjaxPost_KaikeiTanni()
	Call asCreateHtml_AjaxPost_ShiiresakiCode()
	Call asCreateHtml_AjaxPost_ShiiresakiName()
	Call asCreateHtml_AjaxPost_ShiireTanka()
	Call asCreateHtml_AjaxPost_KouriKakaku()
	'A5
	Call asCreateHtml_AjaxPost_ShuruiTaste()
	Call asCreateHtml_AjaxPost_ShubetsuDosu()
	Call asCreateHtml_AjaxPost_ShuruiType1()
	Call asCreateHtml_AjaxPost_JiiShuruiBunrui()
	Call asCreateHtml_AjaxPost_ShuruiType2()
    Call asCreateHtml_AjaxPost_AlcoholDosu()
	'B1
	Call asCreateHtml_AjaxPost_KeyWord1()
	Call asCreateHtml_AjaxPost_KeyWord1Target()
	'B2
	Call asCreateHtml_AjaxPost_KeyWord2()
	Call asCreateHtml_AjaxPost_KeyWord2Target()
	'C1
	Call asCreateHtml_AjaxPost_Allergen()
	'C2
	Call asCreateHtml_AjaxPost_Gensankoku()
	Call asCreateHtml_AjaxPost_Genzairyo()
	Call asCreateHtml_AjaxPost_GenzairyoGensanchi()
	Call asCreateHtml_AjaxPost_SeisanTodouhuken()
	'C3
	Call asCreateHtml_AjaxPost_RiceTraceability()
	Call asCreateHtml_AjaxPost_RiceDenGimu()
	Call asCreateHtml_AjaxPost_RiceSanchiMethod()
	Call asCreateHtml_AjaxPost_RiceSanchi()
	'Temp
	'Call asCreateHtml_AjaxPost_Temp()
End Sub
%>

<%
'全条件の表示用HTMLを生成する
Sub asCreateHtml_JyokenDisplay_AllJyoken(xJyokenName)
	Select Case xJyokenName
		'A1
		Case "ＫＫ商品ｺｰﾄﾞ"         : Call asCreateHtml_JyokenDisplay_KKShnCode()
		Case "ＪＡＮｺｰﾄﾞ"           : Call asCreateHtml_JyokenDisplay_JANCode()
		Case "ＪＩｺｰﾄﾞ"             : Call asCreateHtml_JyokenDisplay_JICode()
		Case "ﾒｰｶｰ商品ｺｰﾄﾞ"         : Call asCreateHtml_JyokenDisplay_MkPbCode()
		Case "JANﾒｰｶｰｺｰﾄﾞ"          : Call asCreateHtml_JyokenDisplay_JanMakerCode()
		Case "JANﾒｰｶｰ名"            : Call asCreateHtml_JyokenDisplay_JanMakerName()
		Case "ﾒｰｶｰｺｰﾄﾞ"             : Call asCreateHtml_JyokenDisplay_MakerCode()
		Case "ﾒｰｶｰ名"               : Call asCreateHtml_JyokenDisplay_MakerName()
		Case "商品名称"             : Call asCreateHtml_JyokenDisplay_ShnName()
		Case "規格"                 : Call asCreateHtml_JyokenDisplay_Kikaku()
		Case "PB商品"               : Call asCreateHtml_JyokenDisplay_PbShnFlag()
		Case "基準日"               : Call asCreateHtml_JyokenDisplay_KijyunDate()
		'A2
		Case "商品部門"             : Call asCreateHtml_JyokenDisplay_ShohinBumon()
		Case "統計部門"             : Call asCreateHtml_JyokenDisplay_ToukeiBumon()
		Case "統計ｺｰﾄﾞ"             : Call asCreateHtml_JyokenDisplay_ToukeiCode()
		Case "業務用区分"           : Call asCreateHtml_JyokenDisplay_GyoumuyoKubun()
		Case "カテゴリ(大)"         : Call asCreateHtml_JyokenDisplay_CategoryDai()
		Case "カテゴリ(中)"         : Call asCreateHtml_JyokenDisplay_CategoryChu()
		Case "カテゴリ(小)"         : Call asCreateHtml_JyokenDisplay_CategorySho()
		Case "カテゴリ商品群"       : Call asCreateHtml_JyokenDisplay_CategoryShohin()
		Case "予算グループ"         : Call asCreateHtml_JyokenDisplay_YosanGroup()
		Case "予算管理"             : Call asCreateHtml_JyokenDisplay_YosanKanri()
		'A3
		Case "期間"                 : Call asCreateHtml_JyokenDisplay_KikanDate()
		Case "容量"                 : Call asCreateHtml_JyokenDisplay_Youryo()
		Case "容器形態"             : Call asCreateHtml_JyokenDisplay_YoukiKeitai()
		Case "保存方法"             : Call asCreateHtml_JyokenDisplay_HozonHouhou()
		Case "入数"                 : Call asCreateHtml_JyokenDisplay_Irisu()
		Case "不定貫"               : Call asCreateHtml_JyokenDisplay_Huteikan()
		Case "ＳＰスペック"         : Call asCreateHtml_JyokenDisplay_SPSpec()
        Case "デリカサイン"         : Call asCreateHtml_JyokenDisplay_DelicaSign()
        Case "和日配サイン"         : Call asCreateHtml_JyokenDisplay_NetTuhanSign()
        Case "フロチルサイン"       : Call asCreateHtml_JyokenDisplay_FrotilSign()
		Case "終売商品を含める"     : Call asCreateHtml_JyokenDisplay_EndSaleFlag()
		Case "リニューアル商品を含める" : Call asCreateHtml_JyokenDisplay_RenewalShohinFlag()
		Case "売場部門"             : Call asCreateHtml_JyokenDisplay_UribaBumon()
		Case "希望小売価格"         : Call asCreateHtml_JyokenDisplay_KibouKouriKakaku()
		'A4
		Case "会計単位"             : Call asCreateHtml_JyokenDisplay_KaikeiTanni()
		Case "仕入先ｺｰﾄﾞ"           : Call asCreateHtml_JyokenDisplay_ShiiresakiCode()
		Case "仕入先名"             : Call asCreateHtml_JyokenDisplay_ShiiresakiName()
		Case "仕入単価"             : Call asCreateHtml_JyokenDisplay_ShiireTanka()
		Case "小売単価"             : Call asCreateHtml_JyokenDisplay_KouriKakaku()
		'A5
		Case "酒類味"               : Call asCreateHtml_JyokenDisplay_ShuruiTaste()
		Case "種別度数"             : Call asCreateHtml_JyokenDisplay_ShubetsuDosu()
		Case "酒類タイプⅠ"         : Call asCreateHtml_JyokenDisplay_ShuruiType1()
		Case "ＪＩＩ酒類分類"       : Call asCreateHtml_JyokenDisplay_JiiShuruiBunrui()
		Case "酒類タイプⅡ"         : Call asCreateHtml_JyokenDisplay_ShuruiType2()
		Case "アルコール度数"       : Call asCreateHtml_JyokenDisplay_AlcoholDosu()
		'B1
		Case "ｷｰﾜｰﾄﾞ1"              : Call asCreateHtml_JyokenDisplay_KeyWord1()
		Case "ｷｰﾜｰﾄﾞ1対象"          : Call asCreateHtml_JyokenDisplay_KeyWord1Target()
		'B2
		Case "ｷｰﾜｰﾄﾞ2"              : Call asCreateHtml_JyokenDisplay_KeyWord2()
		Case "ｷｰﾜｰﾄﾞ2対象"          : Call asCreateHtml_JyokenDisplay_KeyWord2Target()
		'C1
		Case "ｱﾚﾙｹﾞﾝ情報"           : Call asCreateHtml_JyokenDisplay_Allergen()
		'C2
		Case "原産国"               : Call asCreateHtml_JyokenDisplay_Gensankoku()
		Case "原材料"               : Call asCreateHtml_JyokenDisplay_Genzairyo()
		Case "原材料原産地"         : Call asCreateHtml_JyokenDisplay_GenzairyoGensanchi()
		Case "生産都道府県"         : Call asCreateHtml_JyokenDisplay_SeisanTodouhuken()
		'C3
		Case "米ﾄﾚｰｻﾋﾞﾘﾃｨ区分"      : Call asCreateHtml_JyokenDisplay_RiceTraceability()
		Case "伝達義務対象原材料名" : Call asCreateHtml_JyokenDisplay_RiceDenGimu()
		Case "産地情報伝達方法"     : Call asCreateHtml_JyokenDisplay_RiceSanchiMethod()
		Case "米原料産地情報"       : Call asCreateHtml_JyokenDisplay_RiceSanchi()
	End Select
End Sub
'条件表示の共通部
Sub asCreateHtml_JyokenDisplay_Common(xHeader, xField)
	If Trim(xField) <> "" Then
		%>
		<tr>
			<td class="joken_header">
				<%= xHeader%>
			</td>
			<td class="joken_field">
				<%= xField%>
			</td>
		</tr>
		<%
	End If
End Sub

'入力済み検索条件を元にSQLのWHERE句を生成する
Sub asCreateSQL_Where_AllJyoken(ByVal vShiteiCodeKbn, ByVal vstrSessionId, ByVal vstrWorkDateTime, ByRef rSqlControlInfo)
	Dim xIdx
	
	'ワークから入力済み検索条件を取得する
	If Not afGetWorkJyoken(vstrSessionId, vstrWorkDateTime, "") Then
		Exit Sub
	End If
	
	If apintJyoken_WorkJyokenCnt = 0 Then
		Exit Sub
	End If
	
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		'A1
		Call asCreateSQL_Where_KKShnCode         (vstrSessionId, vstrWorkDateTime, xIdx, vShiteiCodeKbn, rSqlControlInfo)
		Call asCreateSQL_Where_JANCode           (vstrSessionId, vstrWorkDateTime, xIdx, vShiteiCodeKbn, rSqlControlInfo)
		Call asCreateSQL_Where_JICode            (vstrSessionId, vstrWorkDateTime, xIdx, vShiteiCodeKbn, rSqlControlInfo)
		Call asCreateSQL_Where_MkPbCode          (vstrSessionId, vstrWorkDateTime, xIdx, vShiteiCodeKbn, rSqlControlInfo)
		Call asCreateSQL_Where_JanMakerCode      (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_JanMakerName      (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_MakerCode         (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_MakerName         (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_ShnName           (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_Kikaku            (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_PbShnFlag         (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_KijyunDate        (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		'A2
		Call asCreateSQL_Where_ShohinBumon       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_ToukeiBumon       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_ToukeiCode        (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_GyoumuyoKubun     (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_CategoryDai       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_CategoryChu       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_CategorySho       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_CategoryShohin    (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_YosanGroup        (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_YosanKanri        (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		'A3
		Call asCreateSQL_Where_KikanDate         (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_Youryo            (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_YoukiKeitai       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_HozonHouhou       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_Irisu             (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_Huteikan          (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_SPSpec            (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
        Call asCreateSQL_Where_DelicaSign        (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
        Call asCreateSQL_Where_NetTuhanSign      (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
        Call asCreateSQL_Where_FrotilSign        (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_EndSaleFlag       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_RenewalShohinFlag (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_UribaBumon        (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_KibouKouriKakaku  (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		'A4
		Call asCreateSQL_Where_KaikeiTanni       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_ShiiresakiCode    (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_ShiiresakiName    (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_ShiireTanka       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_KouriKakaku       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		'A5
		Call asCreateSQL_Where_ShuruiTaste       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_ShubetsuDosu      (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_ShuruiType1       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_JiiShuruiBunrui   (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_ShuruiType2       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
        Call asCreateSQL_Where_AlcoholDosu       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		'B1
		Call asCreateSQL_Where_KeyWord1          (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_KeyWord1Target    (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		'B2
		Call asCreateSQL_Where_KeyWord2          (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_KeyWord2Target    (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		'C1
		Call asCreateSQL_Where_Allergen          (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		'C2
		Call asCreateSQL_Where_Gensankoku        (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_Genzairyo         (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_GenzairyoGensanchi(vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_SeisanTodouhuken  (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		'C3
		Call asCreateSQL_Where_RiceTraceability  (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_RiceDenGimu       (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_RiceSanchiMethod  (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
		Call asCreateSQL_Where_RiceSanchi        (vstrSessionId, vstrWorkDateTime, xIdx, rSqlControlInfo)
	Next
	
End Sub
%>
