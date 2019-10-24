<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="meisai_html.asp"-->
<!--#INCLUDE FILE="meisai_javascript.asp"-->
<!--#INCLUDE FILE="meisai_sql.asp"-->
<%
'************************************************************************
'*	ファイル名		: meisai_main.asp
'*	版数			: 001
'*	機能概要		: 明細画面関連の制御処理
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'*	更新履歴		: 2011/09/15 Rev 11.9.15 入力項目に賞味期限ｾｯﾄﾌﾗｸﾞを追加 by 酒匂
'************************************************************************
'モジュール変数
Dim apstrMeisaiListTbl()	'明細リスト
Dim apintMeisaiListCnt		'明細件数
Dim apintMeisaiResultFlg	'結果フラグ
Dim agintHyojiKensu			'1ページ最大表示件数
Dim agintRcdNumber			'検索開始レコード位置
Dim agintPageHoukou			'初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
Dim agstrShowMessage		'明細リストの代わりに表示するメッセージ
'検索条件関連
Dim agstrShiiresakiCd		'仕入先CD
Dim agstrKigyoCd			'企業CD
Dim agintControlTani		'管理単位
Dim agstrDaibunruiCd		'大分類CD
Dim agstrUpdateDate			'最終更新日
Dim agstrUpdateYear			'最終更新日(年)
Dim agstrUpdateMonth		'最終更新日(月)
Dim agstrUpdateDay			'最終更新日(日)
Dim agstrSyokuzaiCodeFrom	'食材コード(From)
Dim agstrSyokuzaiCodeTo		'食材コード(To)
Dim agstrSyokuzaiName		'食材名
Dim agintZaikoKanriTaisho	'在庫管理対象
Dim agintKeikokuNum			'警告数

'明細リスト・定数
Const P_CON_MEISAI_COL_SESSIONID		=  0	'SESSIONID
Const P_CON_MEISAI_COL_CREATE_DATE		=  1	'作成日時
Const P_CON_MEISAI_COL_GYOSHA_CD		=  2	'業者CD
Const P_CON_MEISAI_COL_GYO_SYOKUZAI_CD	=  3	'業者食材CD
Const P_CON_MEISAI_COL_KIGYO_CD			=  4	'企業CD
Const P_CON_MEISAI_COL_KI_SYOKUZAI_CD	=  5	'企業食材CD
Const P_CON_MEISAI_COL_GYO_SYOKUZAI_NM	=  6	'業者食材名称
Const P_CON_MEISAI_COL_KI_SYOKUZAI_NM	=  7	'企業食材名称
Const P_CON_MEISAI_COL_KIGYO_NM			=  8	'企業名称
Const P_CON_MEISAI_COL_KIKAKU			=  9	'規格
Const P_CON_MEISAI_COL_HACCHU_TANI		= 10	'発注単位
Const P_CON_MEISAI_COL_TANKA_TANI		= 11	'単価単位
Const P_CON_MEISAI_COL_ZAI_KANRI_KBN_1	= 12	'在庫管理区分1
Const P_CON_MEISAI_COL_ZAI_KANRI_KBN_2	= 13	'在庫管理区分2
Const P_CON_MEISAI_COL_TOKUBAI_KBN		= 14	'特売区分
Const P_CON_MEISAI_COL_ZAI_KANRI_TANI	= 15	'在庫管理単位
Const P_CON_MEISAI_COL_ZAI_KIKAN_F		= 16	'在庫管理期間開始日
Const P_CON_MEISAI_COL_ZAI_KIKAN_T		= 17	'在庫管理期間終了日
Const P_CON_MEISAI_COL_SYOMI_KIKAN		= 18	'賞味期間
Const P_CON_MEISAI_COL_SYUKKA_KIGEN		= 19	'出荷可能期限
Const P_CON_MEISAI_COL_KEIKOKU_SU		= 20	'警告数
Const P_CON_MEISAI_COL_KANRI_TAISHO_KBN	= 21	'管理対象区分
''add-str Rev 11.9.15
Const P_CON_MEISAI_COL_SYOMI_KIKAN_FLAG	= 22    '賞味期限ｾｯﾄﾌﾗｸﾞ
''add-end Rev 11.9.15	
%>

<%
Sub asControl_Meisai()
'************************************************************************
'*	関数名			: Sub asControl_Meisai
'*	版数			: 001
'*	機能概要		: コントロール処理（明細画面用）
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
	
	'セッションチェック
	If Not(cfSessionChk) Then
		Exit Sub
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Exit Sub
	End If
	
	'ページ制御パラメータ
	agintHyojiKensu = CInt(Request("selKensu"))
	agintPageHoukou = CInt(Request("hidPageHoukou"))
	agintRcdNumber  = CInt(Request("hidRcdNumber"))
	'キー項目
	agstrSessionID  = Request("hidSessionID")
	agstrCreateDate = Request("hidCreateDate")
	If IsNumeric(Request("rdoControlTani")) Then
		agintControlTani  = CInt(Request("rdoControlTani"))
	Else
		agintControlTani  = 0
	End If
	
	If CBool(Request("hidCreateWork")) Then
		'システム日付取得
		agstrCreateDate = cfSetDatetime()
		
		'検索条件
		agstrShiiresakiCd	  = Request("selShiiresaki")
		agstrKigyoCd		  = Request("selKigyo")
		agstrDaibunruiCd	  = Request("selDaibunrui")
		agstrUpdateYear		  = Request("selUpdateYear")
		agstrUpdateMonth	  = Request("selUpdateMonth")
		agstrUpdateDay		  = Request("selUpdateDay")
		agstrUpdateDate		  = cfFormatDate(agstrUpdateYear, agstrUpdateMonth, agstrUpdateDay)
		agstrSyokuzaiCodeFrom = Request("txtCodeFrom")
		agstrSyokuzaiCodeTo	  = Request("txtCodeTo")
		agstrSyokuzaiName	  = Request("txtName")
		agintZaikoKanriTaisho = CInt(Request("rdoZaikoKanriTaisho"))
		agintKeikokuNum		  = CInt(Request("rdoKeikokuNum"))
		'初回検索時のワーク作成
		If Not(afCreateWorkMeisai()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Else
		If CBool(Request("hidUpdateWork")) Then
			'ワーク更新
			If Not(afUpdateWorkMeisai()) Then
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		End If
	End If
	
	If CBool(Request("hidUpdateMeisai")) Then
		'在庫管理区分の混在チェック
		If afCheckMeisai() Then
			'M_食材在庫情報_卸に入力内容を登録・更新
			If Not(afUpdateMeisai()) Then
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
			agstrShowMessage = "更新が完了しました"
		End If
	Else
		'明細リスト作成
		If Not(afGetMeisaiList(apstrMeisaiListTbl, apintMeisaiListCnt, apintMeisaiResultFlg)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
	End If
	
	'DB切断
	Call cfCloseDatabase
	
End Sub
%>
