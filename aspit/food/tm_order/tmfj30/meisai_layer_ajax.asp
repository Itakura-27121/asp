<%@  language="VBScript" %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->              <% 'VBScript標準関数ファイル（任意追加機能） %>
<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->					<%' 食材大分類 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->				<%' 食材大分類(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->					<%' 食材中分類 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->				<%' 食材中分類(JavaScript) %>
<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../tmfj30/const.asp"-->
<!--#INCLUDE FILE="../tmfj30/default_html.asp"-->
<!--#INCLUDE FILE="../tmfj30/default_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_layer_ajax.asp
'*  機能概要    : 食材登録ルールマスタ登録・更新・削除処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'*              : Rev 14.05.30 同一の頭文字、使用コード範囲を設定している先があるかチェック by 内田
'*              : Rev 14.6.16  「商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 15.8.10  ルールの登録・更新時におけるでルールＮＧチェックにバグがあったので修正 by 吉村
'*              : Rev 18.12.3  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*              : Rev 19.10.17 「小数発注」、「備考」、「配送パターン」の文言追加 by 小川
'************************************************************************
	'■変数宣言
	Dim aplngSCode	'仕入先コード
	Dim aplngSKigyoCode	 '企業コード
	Dim apstrSName	'仕入先名称
	Dim apintSconf	'設定
	Dim apblnShohinInfoDispFlg  '商品情報対象区分表示ﾌﾗｸﾞ
	Dim xintKensaku
	
	Dim apintSKetaSuuKubun
	Dim apintSKetaSuu
	Dim apintSKashiraMojiKubun
	Dim apintSKashiraMoji
	Dim apintSCodeHaniKubun
	Dim apstrSCodeHaniStart
	Dim apstrSCodeHaniStop
	Dim apintSJidouFuban
	Dim apstrSMeishoRule
	Dim apintSNewTouRoku
	Dim apintSUpdateKigen
	Dim aplngSAttachmentFileEditAuth
	Dim apintSKigyoShokuCode
	Dim apintSKigyoShokuName
	Dim apintSKigyoShokuKanaName
	Dim apintSShiIreKikaku
	Dim apintSShokuDaiBunrui
	Dim apintSShokuDaiBunruiShokiKubun
	Dim apintSShokuDaiBunruiShokiValue
	Dim apintSShokuChuBunrui
	Dim apintSShokuChuBunruiShokiKubun
	Dim apintSShokuChuBunruiShokiValue
	Dim apintSKigyoKikaku
	Dim aplngShokuzaiChubunruiHissuKubun
	Dim apintSGyoshaShokuCode
	Dim apintSGyoshaShokuName
	Dim apintSGyoshaShokuKanaName
	Dim apintSKikakuTsuuti
	Dim apintSKikakuTsuutiKana
	Dim apintSHaisou
	Dim apintSSouba
	Dim apintSShohinInfoKanri
	Dim apstrSPushFlag
	Dim xStrCreateDate
	Dim xintUpdateWkConf
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xIdx
	Dim xRcdCount
	
	'出力フォーマット情報保持配列
	' 列0 : ﾊﾟﾀｰﾝID
	' 列1 : ﾊﾟﾀｰﾝ名
	Dim apFormatTbl()
	Dim apFormatCnt
	
	'企業食材CD頭文字等チェック用配列
	Dim apCheckCdList()
	Dim apCheckCdCnt
	Dim apstrCheckCdList
		
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next

	Set objBASP = Server.CreateObject("BASP21")
	
	''INSERT・UPDATE時のみ
	If cfRequestToCStr("sPushFlag") = "INSERT_UPDATE" Then
		apintSKetaSuuKubun = cfRequestToCInt("sKetaSuuKubun", 0)
		apintSKetaSuu = cfRequestToCInt("sKetaSuu", 0)
		apintSKashiraMojiKubun = cfRequestToCInt("sKashiraMojiKubun", 0)
		apintSKashiraMoji = cfRequestToCStr("sKashiraMoji")
		apintSCodeHaniKubun = cfRequestToCInt("sCodeHaniKubun", 0)
		apstrSCodeHaniStart = cfRequestToCStr("sCodeHaniStart")
		apstrSCodeHaniStop = cfRequestToCStr("sCodeHaniStop")
		apintSJidouFuban = cfRequestToCInt("sJidouFuban", 0)
		apstrSMeishoRule = cfRequestToCStrWithBASP("sMeishoRule", objBASP)
		apintSNewTouRoku = cfRequestToCInt("sNewTouRoku", 0)
		apintSUpdateKigen = cfRequestToCInt("sUpdateKigen", 0)
        aplngSAttachmentFileEditAuth = cfRequestToCLng("sAttachmentFileEditAuth", 3)
		apintSKigyoShokuCode = cfRequestToCInt("sKigyoShokuCode", 0)
		apintSKigyoShokuName = cfRequestToCInt("sKigyoShokuName", 0)
		apintSKigyoShokuKanaName = cfRequestToCInt("sKigyoShokuKanaName", 0)
		apintSShiIreKikaku = cfRequestToCInt("sShiIreKikaku", 0)
		apintSShokuDaiBunrui = cfRequestToCInt("sShokuDaiBunrui", 0)
		apintSShokuDaiBunruiShokiKubun = cfRequestToCInt("sShokuDaiBunruiShokiKubun", 0)
		apintSShokuDaiBunruiShokiValue = cfRequestToCInt("sShokuDaiBunruiShokiValue", 0)
		apintSShokuChuBunrui = cfRequestToCInt("sShokuChuBunrui", 0)
		apintSShokuChuBunruiShokiKubun = cfRequestToCInt("sShokuChuBunruiShokiKubun", 0)
		apintSShokuChuBunruiShokiValue = cfRequestToCInt("sShokuChuBunruiShokiValue", 0)
		apintSKigyoKikaku = cfRequestToCInt("sKigyoKikaku", 0)
        aplngShokuzaiChubunruiHissuKubun = cfRequestToCLng("sShokuzaiChubunruiHissuKubun", 0)
		apintSGyoshaShokuCode = cfRequestToCInt("sGyoshaShokuCode", 0)
		apintSGyoshaShokuName = cfRequestToCInt("sGyoshaShokuName", 0)
		apintSGyoshaShokuKanaName = cfRequestToCInt("sGyoshaShokuKanaName", 0)
		apintSKikakuTsuuti = cfRequestToCInt("sKikakuTsuuti", 0)
		apintSKikakuTsuutiKana = cfRequestToCInt("sKikakuTsuutiKana", 0)
		apintSHaisou = cfRequestToCInt("sHaisou", 0)
		apintSSouba = cfRequestToCInt("sSouba", 0)
		apintSShohinInfoKanri = cfRequestToCInt("sShohinInfoKanri", 3)
	    xStrCreateDate = cfRequestToCStr("sCreatDate")
	End If
		aplngSCode	= cfRequestToCLng("sCode", 0)
		aplngSKigyoCode	 = cfRequestToCLng("sKigyoCode",0)
		apstrSName = cfRequestToCStrWithBASP("sName", objBASP)
		apintSconf = cfRequestToCInt("sConf", 0)
		apstrSPushFlag = cfRequestToCStr("sPushFlag")
		
		apstrLogName = cfRequestToCStr("strLogName")
	    xStrCreateDate = cfRequestToCStr("sCreatDate")
	Set objBASP = Nothing
On Error GoTo 0
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' UPDATE,DELETE処理前チェック
	'
	'--------------------------------------------------
	If (apstrSPushFlag = "INSERT_UPDATE" Or apstrSPushFlag = "DELETE") Then
		'(1)M_食材登録ルール存在チェック
		Set xParameterList = New ParameterList
		xSql = ""
		xSql = xSql & " SELECT 企業CD FROM M_食材登録ルール "
		xSql = xSql & " WHERE 企業CD = ?"
		Call xParameterList.AddNumeric(aplngSKigyoCode, 8, 0)         '企業CD
		xSql = xSql & " AND 仕入先CD = ?"
		Call xParameterList.AddNumeric(aplngSCode, 8, 0)         '仕入先CD
		
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, apFormatCnt, apFormatTbl, "１(meisai_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
			Case SQL_NG
				Set xParameterList = Nothing
				'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
				Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
				Response.End
		End Select
		
		''INSERT処理時
		if apintSconf = 1 then
		    ''データが存在する場合
		    if apFormatCnt > 0 then
		        Set xParameterList = Nothing
			    '指定の設定情報は既に登録済みです。
			    Call asCreateHtml_CreateMessageHtml("指定の設定情報は既に登録済みです。")
			    Response.End
		    end if
		''UPDATE_DELETE処理時
		else
		    ''データが存在しない場合
		    if apFormatCnt = 0 then
		        Set xParameterList = Nothing
			    'ユーザによりデータが削除されています。<br>検索をやり直してください。
			    Call asCreateHtml_CreateMessageHtml(MSG_ERR002)
			    Response.End
		    end if
		end if	
		
		Set xParameterList = Nothing
		
		'(2)未承認（新規）の食材でルールＮＧとなる企業食材がないかチェック
		Set xParameterList = New ParameterList
		xSql = ""
		xSql = xSql & " SELECT 企業食材CD FROM M_業者企業食材 "
		xSql = xSql & " WHERE 企業CD = ?"
		Call xParameterList.AddNumeric(aplngSKigyoCode, 8, 0)       '企業CD
		If CStr(aplngSCode) <> "0" Then
		    '基本企業設定以外の場合
    		xSql = xSql & "   AND 業者CD = ?"
	    	Call xParameterList.AddNumeric(aplngSCode, 8, 0)            '仕入先CD
		End If
		'…未承認（新規）の食材という条件
		xSql = xSql & " AND "
		xSql = xSql & "((M_業者企業食材.企業反映日付 IS NULL"
		xSql = xSql & "  AND NOT Exists "
		xSql = xSql & "  (SELECT * FROM M_業者企業食材_承認履歴 "
		xSql = xSql & "   WHERE M_業者企業食材.食材ID = M_業者企業食材_承認履歴.食材ID "
		xSql = xSql & "   AND NOT EXISTS "
		xSql = xSql & "   (SELECT * FROM M_業者企業食材_承認履歴 AS 履歴データ"
		xSql = xSql & "    WHERE 履歴データ.食材ID = M_業者企業食材_承認履歴.食材ID"
		xSql = xSql & "    AND 履歴データ.更新日時 > M_業者企業食材_承認履歴.更新日時"
		xSql = xSql & "   )"
		xSql = xSql & "   AND ステータス = 8 "
		xSql = xSql & "  ) "
		xSql = xSql & " )"
		xSql = xSql & " OR"
		xSql = xSql & " Exists "
		xSql = xSql & " (SELECT * FROM M_業者企業食材_承認履歴 "
		xSql = xSql & "  WHERE M_業者企業食材.食材ID = M_業者企業食材_承認履歴.食材ID "
		xSql = xSql & "  AND NOT EXISTS "
		xSql = xSql & "  (SELECT * FROM M_業者企業食材_承認履歴 AS 履歴データ"
		xSql = xSql & "   WHERE 履歴データ.食材ID = M_業者企業食材_承認履歴.食材ID"
		xSql = xSql & "   AND 履歴データ.更新日時 > M_業者企業食材_承認履歴.更新日時"
		xSql = xSql & "  )"
		xSql = xSql & "  AND ステータス = 0	"
		xSql = xSql & " )"
		xSql = xSql & ") "
		'…ＮＧパターンを抽出する
		xSql = xSql & " AND "
		xSql = xSql & "("
		'・桁数
		xSql = xSql & "LEN(M_業者企業食材.企業食材CD) > ?"
		Call xParameterList.AddInteger(cfIIf(apintSKetaSuu = 0, 13, apintSKetaSuu))
		'・頭文字
		If apintSKashiraMojiKubun = 2 Then
			xSql = xSql & " OR NOT M_業者企業食材.企業食材CD LIKE ?"
			Call xParameterList.AddVarchar(apintSKashiraMoji & "%", 14)
		End If
		'・使用コード範囲
		If apstrSCodeHaniStart <> "" Then
			xSql = xSql & " OR M_業者企業食材.企業食材CD < ? "
			Call xParameterList.AddVarchar(cfIIf(apintSKashiraMojiKubun = 2, apintSKashiraMoji, "") & apstrSCodeHaniStart, 13)
		End If
		If apstrSCodeHaniStop <> "" Then
			xSql = xSql & " OR M_業者企業食材.企業食材CD > ? "
			Call xParameterList.AddVarchar(cfIIf(apintSKashiraMojiKubun = 2, apintSKashiraMoji, "") & apstrSCodeHaniStop, 13)
		End If
		xSql = xSql & ")"
		
		Select Case cfIsExistData_Param(xSql, xParameterList, "２(meisai_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
			Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
			Response.End
		Case SQL_DATA_NONE
			'ＯＫ
			Set xParameterList = Nothing
		Case Else
		    'SQL_SUCCESS:データあり→ＮＧ
		    Set xParameterList = Nothing
			Call asCreateHtml_CreateMessageHtml("未承認の食材データで、登録ﾙｰﾙ範囲外となる食材が存在するため登録できません。")
			Response.End
		End Select
		
	End If
	
	'--------------------------------------------------
	' INSERT処理・UPDATE処理
	'--------------------------------------------------
	If apstrSPushFlag = "INSERT_UPDATE" Then
		'(３)登録・更新処理
        objConn.BeginTrans	    'トランザクション開始
		xintUpdateWkConf = 2    'WTM_食材登録ﾙｰﾙの「設定」の更新値
		
		If apintSconf = 1 Then
	
			Set xParameterList = New ParameterList
			xSql = ""
			xSql = xSql & " INSERT INTO M_食材登録ルール("
			xSql = xSql & " 企業CD,"
			xSql = xSql & " 仕入先CD,"
			xSql = xSql & " 企業食材CD桁数区分,"
			xSql = xSql & " 企業食材CD桁数,"
			xSql = xSql & " 企業食材CD頭文字区分,"
			xSql = xSql & " 企業食材CD頭文字,"
			xSql = xSql & " 使用コード範囲区分,"
			xSql = xSql & " 使用コード範囲開始,"
			xSql = xSql & " 使用コード範囲終了,"
			xSql = xSql & " 自動付番区分,"
			xSql = xSql & " 食材名称登録ルール,"
			xSql = xSql & " 新規登録権限区分,"
			xSql = xSql & " 更新権限区分,"
			xSql = xSql & " 企業食材CD入力制御,"
			xSql = xSql & " 企業食材名称入力制御,"
			xSql = xSql & " 企業食材ｶﾅ名称入力制御,"
			xSql = xSql & " 規格入力制御,"
			xSql = xSql & " 食材大分類入力制御,"
			xSql = xSql & " 食材大分類入力制御初期値区分,"
			xSql = xSql & " 食材大分類入力制御初期値,"
			xSql = xSql & " 食材中分類入力制御,"
			xSql = xSql & " 食材中分類入力制御初期値区分,"
			xSql = xSql & " 食材中分類入力制御初期値,"
			xSql = xSql & " 企業規格委任区分,"
			xSql = xSql & " 業者食材CD承認通知,"
			xSql = xSql & " 業者食材名称承認通知,"
			xSql = xSql & " 業者食材ｶﾅ名称承認通知,"
			xSql = xSql & " 規格承認通知,"
			xSql = xSql & " 規格ｶﾅ承認通知,"
			xSql = xSql & " 配送ﾊﾟﾀｰﾝ承認通知,"
			xSql = xSql & " 相場品の売価変更承認通知,"
			xSql = xSql & " 商品情報管理更新権限区分,"
			xSql = xSql & " 添付ファイル編集権限区分,"
			xSql = xSql & " 食材中分類必須区分,"
			xSql = xSql & " ﾕｰｻﾞID,"
			xSql = xSql & " 更新日付"
			xSql = xSql & ") VALUES( "
			xSql = xSql & "?,"          '企業CD
			xSql = xSql & "?,"          '仕入先CD
			xSql = xSql & "?,"          '企業食材CD桁数区分
			xSql = xSql & "?,"          '企業食材CD桁数
			xSql = xSql & "?,"          '企業食材CD頭文字区分
			xSql = xSql & "?,"          '企業食材CD頭文字
			xSql = xSql & "?,"          '使用コード範囲区分
			xSql = xSql & "?,"          '使用コード範囲開始
			xSql = xSql & "?,"          '使用コード範囲終了
			xSql = xSql & "?,"          '自動付番区分
			xSql = xSql & "?,"          '食材名称登録ルール
			xSql = xSql & "?,"          '新規登録権限区分
			xSql = xSql & "?,"          '更新権限区分
			xSql = xSql & "?,"          '企業食材CD入力制御
			xSql = xSql & "?,"          '企業食材名称入力制御
			xSql = xSql & "?,"          '企業食材ｶﾅ名称入力制御
			xSql = xSql & "?,"          '規格入力制御
			xSql = xSql & "?,"          '食材大分類入力制御
			xSql = xSql & "?,"          '食材大分類入力制御初期値区分
			xSql = xSql & "?,"          '食材大分類入力制御初期値
			xSql = xSql & "?,"          '食材中分類入力制御
			xSql = xSql & "?,"          '食材中分類入力制御初期値区分
			xSql = xSql & "?,"          '食材中分類入力制御初期値
			xSql = xSql & "?,"          '企業規格委任区分
			xSql = xSql & "?,"          '業者食材CD承認通知
			xSql = xSql & "?,"          '業者食材名称承認通知
			xSql = xSql & "?,"          '業者食材ｶﾅ名称承認通知
			xSql = xSql & "?,"          '規格承認通知
			xSql = xSql & "?,"          '規格ｶﾅ承認通知
			xSql = xSql & "?,"          '配送ﾊﾟﾀｰﾝ承認通知
			xSql = xSql & "?,"          '相場品の売価変更承認通知
			xSql = xSql & "?,"          '商品情報管理更新権限区分
			xSql = xSql & "?,"          '添付ファイル編集権限区分
			xSql = xSql & "?,"          '食材中分類必須区分
			xSql = xSql & "?,"          'ﾕｰｻﾞID
			xSql = xSql & "?"           '更新日付
			xSql = xSql & " )"
			Call xParameterList.AddNumeric(aplngSKigyoCode, 8, 0)         '企業CD
			Call xParameterList.AddNumeric(aplngSCode, 8, 0)         '仕入先CD
			Call xParameterList.AddNumeric(apintSKetaSuuKubun, 1, 0)         '桁数区分
			Call xParameterList.AddNumeric(apintSKetaSuu, 2, 0)         '桁数
			Call xParameterList.AddNumeric(apintSKashiraMojiKubun, 1, 0)         '頭文字区分
			Call xParameterList.AddVarchar(apintSKashiraMoji, 5) '頭文字
			Call xParameterList.AddNumeric(apintSCodeHaniKubun, 1, 0)         '範囲区分
			Call xParameterList.AddVarchar(apstrSCodeHaniStart, 13) '開始
			Call xParameterList.AddVarchar(apstrSCodeHaniStop, 13) '終了
			Call xParameterList.AddNumeric(apintSJidouFuban, 1, 0)         '自動付番
			Call xParameterList.AddVarchar(apstrSMeishoRule, 300) '名称登録ルール
			
			Call xParameterList.AddNumeric(apintSNewTouRoku, 1, 0)         '登録区分
			Call xParameterList.AddNumeric(apintSUpdateKigen, 1, 0)         '更新区分
			Call xParameterList.AddNumeric(apintSKigyoShokuCode, 1, 0)         '企業食材制御
			Call xParameterList.AddNumeric(apintSKigyoShokuName, 1, 0)         '企業名称制御
			Call xParameterList.AddNumeric(apintSKigyoShokuKanaName, 1, 0)         '企業カナ制御
			Call xParameterList.AddNumeric(apintSShiIreKikaku, 1, 0)         '規格入力制御
			Call xParameterList.AddNumeric(apintSShokuDaiBunrui, 1, 0)         '大分類制御
			Call xParameterList.AddNumeric(apintSShokuDaiBunruiShokiKubun, 1, 0)         '大分類初期値区分
			Call xParameterList.AddNumeric(apintSShokuDaiBunruiShokiValue, 4, 0)         '大分類初期値
			Call xParameterList.AddNumeric(apintSShokuChuBunrui, 1, 0)         '中分類制御
			Call xParameterList.AddNumeric(apintSShokuChuBunruiShokiKubun, 1, 0)         '中分類初期値区分
			Call xParameterList.AddNumeric(apintSShokuChuBunruiShokiValue, 4, 0)         '中分類初期値
			Call xParameterList.AddNumeric(apintSKigyoKikaku, 1, 0)         '規格委任区分
			Call xParameterList.AddNumeric(apintSGyoshaShokuCode, 1, 0)         '業者食材通知
			Call xParameterList.AddNumeric(apintSGyoshaShokuName, 1, 0)         '業者名称通知
			Call xParameterList.AddNumeric(apintSGyoshaShokuKanaName, 1, 0)         '業者カナ通知
			Call xParameterList.AddNumeric(apintSKikakuTsuuti, 1, 0)         '規格承認通知
			Call xParameterList.AddNumeric(apintSKikakuTsuutiKana, 1, 0)         '規格カナ通知
			Call xParameterList.AddNumeric(apintSHaisou, 1, 0)         '配送承認通知
			Call xParameterList.AddNumeric(apintSSouba, 1, 0)         '相場品承認通知
			Call xParameterList.AddNumeric(apintSShohinInfoKanri, 1, 0)         '商品情報管理更新権限区分
			Call xParameterList.AddNumeric(aplngSAttachmentFileEditAuth, 1, 0)  '添付ファイル編集権限区分
			Call xParameterList.AddNumeric(aplngShokuzaiChubunruiHissuKubun, 1, 0) '食材中分類必須区分
			
			Call xParameterList.AddVarchar(CStr(Session("LogonID")), 8)
			Call xParameterList.AddVarchar(CStr(Now()),19)
			
			
			
		else
			Set xParameterList = New ParameterList
			xSql = ""
			xSql = xSql & " UPDATE M_食材登録ルール SET "
			xSql = xSql & " 企業食材CD桁数区分 = ?,"
			xSql = xSql & " 企業食材CD桁数 = ?,"
			xSql = xSql & " 企業食材CD頭文字区分 = ?,"
			xSql = xSql & " 企業食材CD頭文字 = ?,"
			xSql = xSql & " 使用コード範囲区分 = ?,"
			xSql = xSql & " 使用コード範囲開始 = ?,"
			xSql = xSql & " 使用コード範囲終了 = ?,"
			xSql = xSql & " 自動付番区分 = ?,"
			xSql = xSql & " 食材名称登録ルール = ?,"
			xSql = xSql & " 新規登録権限区分 = ?,"
			xSql = xSql & " 更新権限区分 = ?,"
			xSql = xSql & " 企業食材CD入力制御 = ?,"
			xSql = xSql & " 企業食材名称入力制御 = ?,"
			xSql = xSql & " 企業食材ｶﾅ名称入力制御 = ?,"
			xSql = xSql & " 規格入力制御 = ?,"
			xSql = xSql & " 食材大分類入力制御 = ?,"
			xSql = xSql & " 食材大分類入力制御初期値区分 = ?,"
			xSql = xSql & " 食材大分類入力制御初期値 = ?,"
			xSql = xSql & " 食材中分類入力制御 = ?,"
			xSql = xSql & " 食材中分類入力制御初期値区分 = ?,"
			xSql = xSql & " 食材中分類入力制御初期値 = ?,"
			xSql = xSql & " 企業規格委任区分 = ?,"
			xSql = xSql & " 業者食材CD承認通知 = ?,"
			xSql = xSql & " 業者食材名称承認通知 = ?,"
			xSql = xSql & " 業者食材ｶﾅ名称承認通知 = ?,"
			xSql = xSql & " 規格承認通知 = ?,"
			xSql = xSql & " 規格ｶﾅ承認通知 = ?,"
			xSql = xSql & " 配送ﾊﾟﾀｰﾝ承認通知 = ?,"
			xSql = xSql & " 相場品の売価変更承認通知 = ?,"
			xSql = xSql & " 商品情報管理更新権限区分 = ?,"
			xSql = xSql & " 添付ファイル編集権限区分 = ?,"
			xSql = xSql & " 食材中分類必須区分 = ?,"
			xSql = xSql & " ﾕｰｻﾞID = ?,"
			xSql = xSql & " 更新日付 = ?"
			xSql = xSql & " WHERE 企業CD = ?"
			xSql = xSql & " AND 仕入先CD = ?"
			
			Call xParameterList.AddNumeric(apintSKetaSuuKubun, 1, 0)         '桁数区分
			Call xParameterList.AddNumeric(apintSKetaSuu, 2, 0)         '桁数
			Call xParameterList.AddNumeric(apintSKashiraMojiKubun, 1, 0)         '頭文字区分
			Call xParameterList.AddVarchar(apintSKashiraMoji, 5) '頭文字
			Call xParameterList.AddNumeric(apintSCodeHaniKubun, 1, 0)         '範囲区分
			Call xParameterList.AddVarchar(apstrSCodeHaniStart, 13) '開始
			Call xParameterList.AddVarchar(apstrSCodeHaniStop, 13) '終了
			Call xParameterList.AddNumeric(apintSJidouFuban, 1, 0)         '自動付番
			Call xParameterList.AddVarchar(apstrSMeishoRule, 300) '名称登録ルール
			
			Call xParameterList.AddNumeric(apintSNewTouRoku, 1, 0)         '登録区分
			Call xParameterList.AddNumeric(apintSUpdateKigen, 1, 0)         '更新区分
			Call xParameterList.AddNumeric(apintSKigyoShokuCode, 1, 0)         '企業食材制御
			Call xParameterList.AddNumeric(apintSKigyoShokuName, 1, 0)         '企業名称制御
			Call xParameterList.AddNumeric(apintSKigyoShokuKanaName, 1, 0)         '企業カナ制御
			Call xParameterList.AddNumeric(apintSShiIreKikaku, 1, 0)         '規格入力制御
			Call xParameterList.AddNumeric(apintSShokuDaiBunrui, 1, 0)         '大分類制御
			Call xParameterList.AddNumeric(apintSShokuDaiBunruiShokiKubun, 1, 0)         '大分類初期値区分
			Call xParameterList.AddNumeric(apintSShokuDaiBunruiShokiValue, 4, 0)         '大分類初期値
			Call xParameterList.AddNumeric(apintSShokuChuBunrui, 1, 0)         '中分類制御
			Call xParameterList.AddNumeric(apintSShokuChuBunruiShokiKubun, 1, 0)         '中分類初期値区分
			Call xParameterList.AddNumeric(apintSShokuChuBunruiShokiValue, 4, 0)         '中分類初期値
			Call xParameterList.AddNumeric(apintSKigyoKikaku, 1, 0)         '規格委任区分
			Call xParameterList.AddNumeric(apintSGyoshaShokuCode, 1, 0)         '業者食材通知
			Call xParameterList.AddNumeric(apintSGyoshaShokuName, 1, 0)         '業者名称通知
			Call xParameterList.AddNumeric(apintSGyoshaShokuKanaName, 1, 0)         '業者カナ通知
			Call xParameterList.AddNumeric(apintSKikakuTsuuti, 1, 0)         '規格承認通知
			Call xParameterList.AddNumeric(apintSKikakuTsuutiKana, 1, 0)         '規格カナ通知
			Call xParameterList.AddNumeric(apintSHaisou, 1, 0)         '配送承認通知
			Call xParameterList.AddNumeric(apintSSouba, 1, 0)         '相場品承認通知
			Call xParameterList.AddNumeric(apintSShohinInfoKanri, 1, 0)         '商品情報管理更新権限区分
			Call xParameterList.AddNumeric(aplngSAttachmentFileEditAuth, 1, 0)  '添付ファイル編集権限区分
			Call xParameterList.AddNumeric(aplngShokuzaiChubunruiHissuKubun, 1, 0) '食材中分類必須区分
			
			Call xParameterList.AddVarchar(CStr(Session("LogonID")), 8)
			Call xParameterList.AddVarchar(CStr(Now()),19)
			
			Call xParameterList.AddNumeric(aplngSKigyoCode, 8, 0)         '企業CD
			Call xParameterList.AddNumeric(aplngSCode, 8, 0)         '仕入先CD
		End If
		
		
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "３(meisai_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
			'[L_ﾛｸﾞ]の出力
            Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
			Set xParameterList = Nothing
            objConn.RollbackTrans           'ロールバック
			Response.Clear
			Call asCreateHtml_CreateMessageHtml(MSG_ERR001) '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
			Response.End
		Else
			'[L_ﾛｸﾞ]の出力
            Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount) 
			Set xParameterList = Nothing
			Response.Clear
			Select Case xRcdCount
			Case 0
                objConn.RollbackTrans           'ロールバック
				if apintSconf <> 1 then
					Call asCreateHtml_CreateMessageHtml(MSG_ERR002) 'ユーザによりデータが削除されています。検索をやり直してください。
				end if
    			Response.End
			End Select
		End If

		'objConn.EXECUTE xSql
		
	ElseIf apstrSPushFlag = "DELETE" Then
	    '(４)削除時
        objConn.BeginTrans	    'トランザクション開始
		xintUpdateWkConf = 1    'WTM_食材登録ﾙｰﾙの「設定」の更新値
	    
		Set xParameterList = New ParameterList
	
		xSql = ""
		xSql = xSql & " DELETE FROM M_食材登録ルール"
		xSql = xSql & " WHERE 企業CD = ?"
		Call xParameterList.AddNumeric(aplngSKigyoCode, 8, 0)'企業CD…Numeric(8, 0)
		xSql = xSql & " AND 仕入先CD = ?"
		Call xParameterList.AddNumeric(aplngSCode, 8, 0)	'仕入先CD…Numeric(8, 0)
		
		'メッセージ
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "４(meisai_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
			'[L_ﾛｸﾞ]の出力
            Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
			Set xParameterList = Nothing
            objConn.RollbackTrans           'ロールバック
			Response.Clear	
			Call asCreateHtml_CreateMessageHtml(MSG_ERR001) '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
			Response.End
		Else
			'[L_ﾛｸﾞ]の出力
            Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
            
            Set xParameterList = Nothing
            Response.Clear
			Select Case xRcdCount
			Case 0
                objConn.RollbackTrans           'ロールバック
				Call asCreateHtml_CreateMessageHtml(MSG_ERR002) 'ユーザによりデータが削除されています。検索をやり直してください。
    			Response.End
			End Select
		End If
		
	End If

    '(５)ワークテーブル更新処理
    If apstrSPushFlag = "DELETE" or apstrSPushFlag = "INSERT_UPDATE" Then
		Set xParameterList = New ParameterList

		xSql = ""
		xSql = xSql & " UPDATE WTM_食材登録ルール "
		xSql = xSql & " SET 設定 = ? "
		Call xParameterList.AddNumeric(xintUpdateWkConf, 1, 0)	'設定…Numeric(8, 0)
		xSql = xSql & " WHERE SESSIONID = ?"
	    xSql = xSql & "   AND 企業CD = ?"
		xSql = xSql & "   AND 仕入先CD = ?"
	    Call xParameterList.AddVarchar(SESSION.SessionID, 20)   'セッションID
		Call xParameterList.AddNumeric(aplngSKigyoCode, 8, 0)   '企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(aplngSCode, 8, 0)	    '仕入先CD…Numeric(8, 0)

		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "５(meisai_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
            objConn.RollbackTrans           'ロールバック
			Response.Clear
			Call asCreateHtml_CreateMessageHtml(MSG_ERR001)         '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
			Response.End
        Else
			Set xParameterList = Nothing
			Response.Clear
            If apstrSPushFlag = "INSERT_UPDATE" Then
				Call asCreateHtml_CreateMessageHtml(MSG_INF003) '更新が終了しました。
			Else
				Call asCreateHtml_CreateMessageHtml(MSG_INF002) '削除が終了しました。
            End If
            objConn.CommitTrans             'コミット
			Response.End
        End If
    End If

On Error GoTo 0
	
	'--------------------------------------------------------
	' 出力フォーマット一覧を取得
	'--------------------------------------------------------
	
	If aplngSCode = 0 Then
	'(６)企業基本設定の場合はM_企業修正から食の安心情報サービス使用区分を取得
	    Set xParameterList = New ParameterList
	    xSql = ""
	    xSql = xSql & "SELECT "
	    xSql = xSql & "      M_企業修正.食の安心情報サービス使用区分"
	    xSql = xSql & " FROM M_企業修正"
	    xSql = xSql & " WHERE M_企業修正.企業CD = ?"
	    Call xParameterList.AddNumeric(aplngSKigyoCode, 8, 0)       '企業CD
	    
	    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "６(meisai_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
	        '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
	            Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
	            Set xParameterList = Nothing
	            Response.End
	    Case SQL_DATA_NONE
	        apblnShohinInfoDispFlg = False
	    Case Else
	        apblnShohinInfoDispFlg = (cfTryCInt(xTemp,0) = 1)
	    End Select
	Else
	    '**商品情報管理区分更新権限表示ﾌﾗｸﾞの設定**
	    apblnShohinInfoDispFlg = False
	End If
	
	xSql = ""
	'(７)レイヤー初期表示データの取得
	If apintSconf = 1  Then
	    '◆新規登録時
		Set xParameterList = New ParameterList
		xSql = xSql & " SELECT 1 pFlag,"
		xSql = xSql & "M_企業仕入先.企業CD,"
        If aplngSCode = 0 Then
	        '企業基本設定
		    xSql = xSql & "0 仕入先CD,"
        Else
	        '仕入先別設定
		    xSql = xSql & "M_企業仕入先.仕入先CD,"
        End If
		xSql = xSql & "1 企業食材CD桁数区分,"
		xSql = xSql & "0 企業食材CD桁数,"
		xSql = xSql & "2 企業食材CD頭文字区分,"
		xSql = xSql & "'' 企業食材CD頭文字,"
		xSql = xSql & "1 使用コード範囲区分,"
		xSql = xSql & "'' 使用コード範囲開始,"
		xSql = xSql & "'' 使用コード範囲終了,"
		xSql = xSql & "1 自動付番区分,"
		xSql = xSql & "'' 食材名称登録ルール,"
		xSql = xSql & "3 新規登録権限区分,"
		xSql = xSql & "3 更新権限区分,"
		xSql = xSql & "3 企業食材CD入力制御,"
		xSql = xSql & "3 企業食材名称入力制御,"
		xSql = xSql & "3 企業食材ｶﾅ名称入力制御,"
		xSql = xSql & "2 規格入力制御,"
		xSql = xSql & "3 食材大分類入力制御,"
		xSql = xSql & "1 食材大分類入力制御初期値区分,"
		xSql = xSql & "0 食材大分類入力制御初期値,"
		xSql = xSql & "3 食材中分類入力制御,"
		xSql = xSql & "1 食材中分類入力制御初期値区分,"
		xSql = xSql & "0 食材中分類入力制御初期値,"
		xSql = xSql & "2 企業規格委任区分,"
		xSql = xSql & "1 業者食材CD承認通知,"
		xSql = xSql & "1 業者食材名称承認通知,"
		xSql = xSql & "1 業者食材ｶﾅ名称承認通知,"
		xSql = xSql & "2 規格承認通知,"
		xSql = xSql & "1 規格ｶﾅ承認通知,"
		xSql = xSql & "1 配送ﾊﾟﾀｰﾝ承認通知,"
		xSql = xSql & "1 相場品の売価変更承認通知,"
		xSql = xSql & "3 商品情報管理更新権限区分,"
		xSql = xSql & "M_企業仕入先.ﾕｰｻﾞID,"
		xSql = xSql & "M_企業仕入先.更新日付,"
        If aplngSCode = 0 Then
		    xSql = xSql & "'0' 食材自動承認区分,"
        Else
		    xSql = xSql & "M_企業仕入先.食材自動承認区分,"
        End If
		xSql = xSql & " 0 AS 食材中分類必須区分,"
		xSql = xSql & " 3 AS 添付ファイル編集権限区分,"
		xSql = xSql & " ISNULL(M_企業修正.食材承認ルート設定使用段階,0) AS 食材承認ルート設定使用段階, "
		xSql = xSql & " M_ｺﾝﾄﾛｰﾙ.新消費税区分使用ﾌﾗｸﾞ "

		xSql = xSql & " FROM M_企業仕入先 WITH(NOLOCK) "
		xSql = xSql & " LEFT JOIN M_食材登録ルール WITH(NOLOCK) "
		xSql = xSql & " ON M_企業仕入先.企業CD = M_食材登録ルール.企業CD"
		xSql = xSql & " AND M_企業仕入先.仕入先CD = M_食材登録ルール.仕入先CD"    
		xSql = xSql & " LEFT JOIN M_企業修正 WITH(NOLOCK) "
		xSql = xSql & " ON M_企業修正.企業CD = M_企業仕入先.企業CD"    
		xSql = xSql & " INNER JOIN M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
		xSql = xSql & " ON ID = 1 "
		xSql = xSql & " WHERE M_企業仕入先.企業CD = ?"
		Call xParameterList.AddNumeric(aplngSKigyoCode, 8, 0)         '企業CD    
        If aplngSCode <> 0 Then
		    xSql = xSql & " AND M_企業仕入先.仕入先CD = ?"
		    Call xParameterList.AddNumeric(aplngSCode, 8, 0)         '仕入先CD
        End If
	ElseIF aplngSCode = 0 AND apintSconf = 2 Then
		'◆企業基本設定・更新時
		'食材登録ルールに存在すればよい(M_食材登録ルールへの登録有)
		Set xParameterList = New ParameterList
		xSql = xSql & " SELECT"
		xSql = xSql & " 2 pFlag,"
		xSql = xSql & "M_食材登録ルール.企業CD,"
		xSql = xSql & "M_食材登録ルール.仕入先CD,"
		xSql = xSql & "M_食材登録ルール.企業食材CD桁数区分,"
		xSql = xSql & "M_食材登録ルール.企業食材CD桁数,"
		xSql = xSql & "M_食材登録ルール.企業食材CD頭文字区分,"
		xSql = xSql & "M_食材登録ルール.企業食材CD頭文字,"
		xSql = xSql & "M_食材登録ルール.使用コード範囲区分,"
		xSql = xSql & "M_食材登録ルール.使用コード範囲開始,"
		xSql = xSql & "M_食材登録ルール.使用コード範囲終了,"
		xSql = xSql & "M_食材登録ルール.自動付番区分,"
		xSql = xSql & "M_食材登録ルール.食材名称登録ルール,"
		xSql = xSql & "M_食材登録ルール.新規登録権限区分,"
		xSql = xSql & "M_食材登録ルール.更新権限区分,"
		xSql = xSql & "M_食材登録ルール.企業食材CD入力制御,"
		xSql = xSql & "M_食材登録ルール.企業食材名称入力制御,"
		xSql = xSql & "M_食材登録ルール.企業食材ｶﾅ名称入力制御,"
		xSql = xSql & "M_食材登録ルール.規格入力制御,"
		xSql = xSql & "M_食材登録ルール.食材大分類入力制御,"
		xSql = xSql & "M_食材登録ルール.食材大分類入力制御初期値区分,"
		xSql = xSql & "M_食材登録ルール.食材大分類入力制御初期値,"
		xSql = xSql & "M_食材登録ルール.食材中分類入力制御,"
		xSql = xSql & "M_食材登録ルール.食材中分類入力制御初期値区分,"
		xSql = xSql & "M_食材登録ルール.食材中分類入力制御初期値,"
		xSql = xSql & "M_食材登録ルール.企業規格委任区分,"
		xSql = xSql & "M_食材登録ルール.業者食材CD承認通知,"
		xSql = xSql & "M_食材登録ルール.業者食材名称承認通知,"
		xSql = xSql & "M_食材登録ルール.業者食材ｶﾅ名称承認通知,"
		xSql = xSql & "M_食材登録ルール.規格承認通知,"
		xSql = xSql & "M_食材登録ルール.規格ｶﾅ承認通知,"
		xSql = xSql & "M_食材登録ルール.配送ﾊﾟﾀｰﾝ承認通知,"
		xSql = xSql & "M_食材登録ルール.相場品の売価変更承認通知,"
		If apblnShohinInfoDispFlg Then
		'--*食の安心情報を使用する場合
		    xSql = xSql & "M_食材登録ルール.商品情報管理更新権限区分,"
		Else
		'--*食の安心情報を使用しない場合
		    xSql = xSql & "3 商品情報管理更新権限区分,"
		End If
		xSql = xSql & "M_食材登録ルール.ﾕｰｻﾞID,"
		xSql = xSql & "M_食材登録ルール.更新日付,"
		xSql = xSql & "'0' 食材自動承認区分,"
		xSql = xSql & "M_食材登録ルール.食材中分類必須区分,"
		xSql = xSql & "M_食材登録ルール.添付ファイル編集権限区分,"
		xSql = xSql & "ISNULL(M_企業修正.食材承認ルート設定使用段階,0) AS 食材承認ルート設定使用段階, "
		xSql = xSql & "M_ｺﾝﾄﾛｰﾙ.新消費税区分使用ﾌﾗｸﾞ "

		xSql = xSql & " FROM M_食材登録ルール WITH(NOLOCK) "    
		xSql = xSql & " LEFT JOIN M_企業修正 WITH(NOLOCK) "
		xSql = xSql & " ON M_企業修正.企業CD = M_食材登録ルール.企業CD"    
		xSql = xSql & " INNER JOIN M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
		xSql = xSql & " ON ID = 1 "
		xSql = xSql & " WHERE M_食材登録ルール.企業CD = ?"
		xSql = xSql & " AND M_食材登録ルール.仕入先CD = 0 "
		Call xParameterList.AddNumeric(aplngSKigyoCode, 8, 0)         '企業CD
	Else
		'◆仕入先別設定・更新時
		''企業仕入先・食材登録ルール共に存在すればよい(M_食材登録ルールへの登録有)
		Set xParameterList = New ParameterList
		xSql = xSql & " SELECT 2 pFlag,"
		xSql = xSql & "M_食材登録ルール.企業CD,"
		xSql = xSql & "M_食材登録ルール.仕入先CD,"
		xSql = xSql & "M_食材登録ルール.企業食材CD桁数区分,"
		xSql = xSql & "M_食材登録ルール.企業食材CD桁数,"
		xSql = xSql & "M_食材登録ルール.企業食材CD頭文字区分,"
		xSql = xSql & "M_食材登録ルール.企業食材CD頭文字,"
		xSql = xSql & "M_食材登録ルール.使用コード範囲区分,"
		xSql = xSql & "M_食材登録ルール.使用コード範囲開始,"
		xSql = xSql & "M_食材登録ルール.使用コード範囲終了,"
		xSql = xSql & "M_食材登録ルール.自動付番区分,"
		xSql = xSql & "M_食材登録ルール.食材名称登録ルール,"
		xSql = xSql & "M_食材登録ルール.新規登録権限区分,"
		xSql = xSql & "M_食材登録ルール.更新権限区分,"
		xSql = xSql & "M_食材登録ルール.企業食材CD入力制御,"
		xSql = xSql & "M_食材登録ルール.企業食材名称入力制御,"
		xSql = xSql & "M_食材登録ルール.企業食材ｶﾅ名称入力制御,"
		xSql = xSql & "M_食材登録ルール.規格入力制御,"
		xSql = xSql & "M_食材登録ルール.食材大分類入力制御,"
		xSql = xSql & "M_食材登録ルール.食材大分類入力制御初期値区分,"
		xSql = xSql & "M_食材登録ルール.食材大分類入力制御初期値,"
		xSql = xSql & "M_食材登録ルール.食材中分類入力制御,"
		xSql = xSql & "M_食材登録ルール.食材中分類入力制御初期値区分,"
		xSql = xSql & "M_食材登録ルール.食材中分類入力制御初期値,"
		xSql = xSql & "M_食材登録ルール.企業規格委任区分,"
		xSql = xSql & "M_食材登録ルール.業者食材CD承認通知,"
		xSql = xSql & "M_食材登録ルール.業者食材名称承認通知,"
		xSql = xSql & "M_食材登録ルール.業者食材ｶﾅ名称承認通知,"
		xSql = xSql & "M_食材登録ルール.規格承認通知,"
		xSql = xSql & "M_食材登録ルール.規格ｶﾅ承認通知,"
		xSql = xSql & "M_食材登録ルール.配送ﾊﾟﾀｰﾝ承認通知,"
		xSql = xSql & "M_食材登録ルール.相場品の売価変更承認通知,"
		xSql = xSql & "M_食材登録ルール.商品情報管理更新権限区分,"
		xSql = xSql & "M_食材登録ルール.ﾕｰｻﾞID,"
		xSql = xSql & "M_食材登録ルール.更新日付,"
		xSql = xSql & "M_企業仕入先.食材自動承認区分,"
		xSql = xSql & "M_食材登録ルール.食材中分類必須区分,"
		xSql = xSql & "M_食材登録ルール.添付ファイル編集権限区分,"
		xSql = xSql & "ISNULL(M_企業修正.食材承認ルート設定使用段階,0) AS 食材承認ルート設定使用段階, "
		xSql = xSql & "M_ｺﾝﾄﾛｰﾙ.新消費税区分使用ﾌﾗｸﾞ "

		xSql = xSql & " FROM M_企業仕入先 WITH(NOLOCK) "
		xSql = xSql & " LEFT JOIN M_食材登録ルール WITH(NOLOCK) "
		xSql = xSql & " ON M_企業仕入先.企業CD = M_食材登録ルール.企業CD"
		xSql = xSql & " AND M_企業仕入先.仕入先CD = M_食材登録ルール.仕入先CD"
		xSql = xSql & " LEFT JOIN M_企業修正 WITH(NOLOCK) "
		xSql = xSql & " ON M_企業修正.企業CD = M_企業仕入先.企業CD"    
		xSql = xSql & " INNER JOIN M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
		xSql = xSql & " ON ID = 1 "
		xSql = xSql & " WHERE M_食材登録ルール.企業CD = ?"
		xSql = xSql & " AND M_食材登録ルール.仕入先CD = ?"
		Call xParameterList.AddNumeric(aplngSKigyoCode, 8, 0)         '企業CD
		Call xParameterList.AddNumeric(aplngSCode, 8, 0)         '仕入先CD
	End If
		'Call csOutputSqlLogDebug_Param("７(meisai_layer_ajax.asp)", xSql, xParameterList, apblnConst_DebugMode) 'とりあえずのデバッグログだけ追加 by 吉村
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apFormatCnt, apFormatTbl, "７(meisai_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			'Call csOutputSqlLogError_Param("７(meisai_layer_ajax.asp)", xSql, xParameterList)	'とりあえずのエラーログだけ追加 by 吉村
			'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
			Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
			Response.End
		Case SQL_DATA_NONE
			'検索データはありませんでした。
			Call asCreateHtml_CreateMessageHtml(MSG_INF007)
			Response.End
	End Select

	Set xParameterList = Nothing
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	
	If apstrSPushFlag = "DELETE" Or apstrSPushFlag = "INSERT_UPDATE" Then
		
	Else

	    If aplngSCode <> 0 Then
		    Set xParameterList = New ParameterList

		    '(８)企業基本設定以外の場合はM_食材登録ルールから企業食材CD頭文字等を取得
		    '(企業基本設定と自仕入先以外、頭文字区分と使用コード範囲区分に設定がある先)
    	    xSql = ""
		    xSql = xSql & "SELECT "
		    xSql = xSql & "      M_食材登録ﾙｰﾙ.仕入先CD "
		    xSql = xSql & "     ,M_食材登録ﾙｰﾙ.企業食材CD頭文字 "
		    xSql = xSql & "     ,M_食材登録ﾙｰﾙ.使用コード範囲開始 "
		    xSql = xSql & "     ,M_食材登録ﾙｰﾙ.使用コード範囲終了 "
		    xSql = xSql & "FROM M_食材登録ﾙｰﾙ "
		    xSql = xSql & "INNER JOIN WTM_食材登録ﾙｰﾙ "
		    xSql = xSql & "     ON M_食材登録ﾙｰﾙ.企業CD = WTM_食材登録ﾙｰﾙ.企業CD "
		    xSql = xSql & "    AND M_食材登録ﾙｰﾙ.仕入先CD = WTM_食材登録ﾙｰﾙ.仕入先CD "
		    xSql = xSql & "WHERE M_食材登録ﾙｰﾙ.企業CD = ? "
		    xSql = xSql & "  AND (M_食材登録ﾙｰﾙ.企業食材CD頭文字区分 = 2 "
		    xSql = xSql & "       OR M_食材登録ﾙｰﾙ.使用コード範囲区分 = 2) "
		    xSql = xSql & "  AND WTM_食材登録ﾙｰﾙ.SESSIONID = ? "
		    xSql = xSql & "  AND WTM_食材登録ﾙｰﾙ.作成日時 = ? "
		    xSql = xSql & "  AND WTM_食材登録ﾙｰﾙ.仕入先CD NOT IN (0, ?) "
		    Call xParameterList.AddNumeric(aplngSKigyoCode, 8, 0)       '企業CD
    	    Call xParameterList.AddVarchar(SESSION.SessionID, 20)       'セッションID
    	    Call xParameterList.AddVarchar(xStrCreateDate, 19)          'WK作成日時
		    Call xParameterList.AddNumeric(aplngSCode, 8, 0)            '仕入先CD

	        Select Case cfMkArraySearchData_Param(xSql, xParameterList, apCheckCdCnt, apCheckCdList, "８(meisai_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	        Case SQL_NG
		        'Call csOutputSqlLogError_Param("８(meisai_layer_ajax.asp)", xSql, xParameterList)	'とりあえずのエラーログだけ追加 by 吉村
		        '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		        Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
		        Set xParameterList = Nothing
		        Response.End
	        Case SQL_DATA_NONE
		        apstrCheckCdList = ""
		    Case Else
		        '取得した企業食材CD頭文字_使用コード範囲開始_使用コード範囲終了をカンマ区切りで設定
		        For xIdx = 0 To UBound(apCheckCdList, 2)
		            If xIdx = 0 Then
		                apstrCheckCdList = apCheckCdList(1, xIdx) & "_" & apCheckCdList(2, xIdx) & "_" & apCheckCdList(3, xIdx)
		            Else
		                apstrCheckCdList = apstrCheckCdList & "," & apCheckCdList(1, xIdx) & "_" & apCheckCdList(2, xIdx) & "_" & apCheckCdList(3, xIdx)
		            End If
		        Next
	        End Select
	        Set xParameterList = Nothing
	    End If

		'明細HTMLを出力
		Call asCreateHtml_MeisaiTest_layer()
	End If

	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
Sub asCreateHtml_MeisaiTest_layer()

Const X_CON_SHOKUZAI_DAIBUNRUI_INPUT_CONTROL = 18
Const X_CON_SHOKUZAI_CHUBUNRUI_INPUT_CONTROL = 21
Const X_CON_SHOKUZAI_CHUBUNRUI_HISSU_KUBUN = 36
Const X_CON_ATTACHMENT_FILE_EDIT_AUTH_KUBUN = 37
Const X_CON_SHONIN_ROUTE_SETTINGS_USE_KUBUN = 38
Const X_CON_NEW_SHOUHIZEI_KUBUN = 39

'レイヤ内HTMLを作成

%>
<% If apFormatCnt > 0 Then %>
<% If apFormatTbl(0,0) = 2 Then %>
<input type="hidden" name="sKetaSuuKubun" value="<% = apFormatTbl(3,0) %>" />
<input type="hidden" name="sKetaSuu" value="<% = apFormatTbl(4,0)  %>" />
<input type="hidden" name="sKashiraMojiKubun" value="<% = apFormatTbl(5,0) %>" />
<input type="hidden" name="sKashiraMoji" value="<% = apFormatTbl(6,0) %>" />
<input type="hidden" name="sCodeHaniKubun" value="<% = apFormatTbl(7,0) %>" />
<input type="hidden" name="sCodeHaniStart" value="<% = apFormatTbl(8,0) %>" />
<input type="hidden" name="sCodeHaniStop" value="<% = apFormatTbl(9,0) %>" />
<input type="hidden" name="sJidouFuban" value="<% = apFormatTbl(10,0) %>" />
<input type="hidden" name="sMeishoRule" value="<% = apFormatTbl(11,0) %>" />
<input type="hidden" name="sNewTouRoku" value="<% = apFormatTbl(12,0) %>" />
<input type="hidden" name="sUpdateKigen" value="<% = apFormatTbl(13,0) %>" />
<input type="hidden" name="sAttachmentFileEditAuth" value="<% = apFormatTbl(37,0) %>" />
<input type="hidden" name="sKigyoShokuCode" value="<% = apFormatTbl(14,0) %>" />
<input type="hidden" name="sKigyoShokuName" value="<% = apFormatTbl(15,0) %>" />
<input type="hidden" name="sKigyoShokuKanaName" value="<% = apFormatTbl(16,0) %>" />
<input type="hidden" name="sShiIreKikaku" value="<% = apFormatTbl(17,0) %>" />
<input type="hidden" name="sShokuDaiBunrui" value="<% = apFormatTbl(18,0) %>" />
<input type="hidden" name="sShokuDaiBunruiShokiKubun" value="<% = apFormatTbl(19,0) %>" />
<input type="hidden" name="sShokuDaiBunruiShokiValue" value="<% = apFormatTbl(20,0) %>" />
<input type="hidden" name="sShokuChuBunrui" value="<% = apFormatTbl(21,0) %>" />
<input type="hidden" name="sShokuChuBunruiShokiKubun" value="<% = apFormatTbl(22,0) %>" />
<input type="hidden" name="sShokuChuBunruiShokiValue" value="<% = apFormatTbl(23,0) %>" />
<input type="hidden" name="sKigyoKikaku" value="<% = apFormatTbl(24,0) %>" />
<input type="hidden" name="sGyoshaShokuCode" value="<% = apFormatTbl(25,0) %>" />
<input type="hidden" name="sGyoshaShokuName" value="<% = apFormatTbl(26,0) %>" />
<input type="hidden" name="sGyoshaShokuKanaName" value="<% = apFormatTbl(27,0) %>" />
<input type="hidden" name="sKikakuTsuuti" value="<% = apFormatTbl(28,0) %>" />
<input type="hidden" name="sKikakuTsuutiKana" value="<% = apFormatTbl(29,0) %>" />
<input type="hidden" name="sHaisou" value="<% = apFormatTbl(30,0) %>" />
<input type="hidden" name="sSouba" value="<% = apFormatTbl(31,0) %>" />
<input type="hidden" name="sShohinInfoKanri" value="<% = apFormatTbl(32,0) %>" />
<% Else %>
<input type="hidden" name="sKetaSuuKubun" value="1" />
<input type="hidden" name="sKetaSuu" value="" />
<input type="hidden" name="sKashiraMojiKubun" value="1" />
<input type="hidden" name="sKashiraMoji" value="" />
<input type="hidden" name="sCodeHaniKubun" value="1" />
<input type="hidden" name="sCodeHaniStart" value="" />
<input type="hidden" name="sCodeHaniStop" value="" />
<input type="hidden" name="sJidouFuban" value="1" />
<input type="hidden" name="sMeishoRule" value="" />
<input type="hidden" name="sNewTouRoku" value="3" />
<input type="hidden" name="sUpdateKigen" value="3" />
<input type="hidden" name="sAttachmentFileEditAuth" value="3" />
<input type="hidden" name="sKigyoShokuCode" value="3" />
<input type="hidden" name="sKigyoShokuName" value="3" />
<input type="hidden" name="sKigyoShokuKanaName" value="3" />
<input type="hidden" name="sShiIreKikaku" value="3" />
<input type="hidden" name="sShokuDaiBunrui" value="3" />
<input type="hidden" name="sShokuDaiBunruiShokiKubun" value="1" />
<input type="hidden" name="sShokuDaiBunruiShokiValue" value="0" />
<input type="hidden" name="sShokuChuBunrui" value="3" />
<input type="hidden" name="sShokuChuBunruiShokiKubun" value="1" />
<input type="hidden" name="sShokuChuBunruiShokiValue" value="0" />
<input type="hidden" name="sKigyoKikaku" value="1" />
<input type="hidden" name="sGyoshaShokuCode" value="1" />
<input type="hidden" name="sGyoshaShokuName" value="1" />
<input type="hidden" name="sGyoshaShokuKanaName" value="1" />
<input type="hidden" name="sKikakuTsuuti" value="2" />
<input type="hidden" name="sKikakuTsuutiKana" value="1" />
<input type="hidden" name="sHaisou" value="1" />
<input type="hidden" name="sSouba" value="1" />
<input type="hidden" name="sShohinInfoKanri" value="3" />
<% End If %>
<table class="tbl_shadow tbl_border" style="width: 720px;">
    <colgroup>
        <col width="*">
    </colgroup>
    <tr>
        <% If CLng(aplngSCode) = 0 Then %>
        <td class="sub_cell_header cell_left">
            <%= apstrSName %>
        </td>
        <% Else %>
        <td class="sub_cell_header cell_left">
            (<%= aplngSCode %>)　<%= apstrSName %>
        </td>
        <% End If %>
    </tr>
</table>
<br />

<div id="ptAll" style="width: 720px;">
<div id="pt01" style="background-color:#FFCC66; width: 700px; padding:10px 10px 0px 10px;">
<table class="" style="width: 700px;">
    <colgroup>
        <col width="600px">
        <col width="100px">
    </colgroup>
    <tr>
        <td class="sub_cell_field cell_left" style="border-style:none;">
            企業食材コードの付番ルール　ほか
        </td>
        <td class="sub_cell_field cell_right" style="border-style:none;">
            <div>
                <img src="<% = G_CON_IMG_BTN_TOGGLE_CLOSE %>" id="pt01ToggleDiv" name="pt01ToggleDiv"
                        alt="出力条件を非表示にします" style="cursor: pointer;" class="img_button img_right">
            </div>
        </td>
    </tr>
</table>
</div><!-- pt01 -->
<div id="pt01_01" style="background-color:#FFCC66; width: 700px; padding:5px 10px 10px 10px;">
<table class="tbl_shadow tbl_border" style="width: 700px;">
    <colgroup>
        <col width="150px">
        <col width="*">
    </colgroup>
    <tr>
        <td class="sub_cell_header cell_center">
            桁数
        </td>
        <td class="sub_cell_field cell_left">
            <input type="radio" name="rdoKetaSuuKubun" id="rdoKetaSuuKubun_1" class="radShokuRule" value="1" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(3,0) = "1")  or (apFormatTbl(0,0) = 1) then Response.Write("checked")  %> /><label
                for="rdoKetaSuuKubun_1">指定なし（最大半角英数字13桁）</label>&nbsp;
            <input type="radio" name="rdoKetaSuuKubun" id="rdoKetaSuuKubun_2" class="radShokuRule" value="2" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(3,0) = "2") then Response.Write("checked")  %> /><label
                for="rdoKetaSuuKubun_2">指定する</label>&nbsp;&nbsp;&nbsp;
            <input type="text" name="txtKetaSuu" id="txtKetaSuu" class='txtShokuRule ime_mode_hankaku <% if (apFormatTbl(0,0) = 2 And apFormatTbl(3,0) = "1")  or (apFormatTbl(0,0) = 1) then Response.Write("txtDisabled") %> ' value='<% if (apFormatTbl(0,0) = 2 And apFormatTbl(3,0) = "2" And apFormatTbl(3,0) <> "0") then Response.Write(apFormatTbl(4,0))  %>'
                maxlength="2" size="4" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(3,0) = "1")  or (apFormatTbl(0,0) = 1) then Response.Write("disabled") %> /><label for="rdoKensaku_3">（頭文字含む）</label>
        </td>
    </tr>
    <tr>
        <td class="sub_cell_header cell_center">
            頭文字
        </td>
        <td class="sub_cell_field cell_left">
            <input type="radio" name="rdoKashiraMojiKubun" id="rdoKashiraMojiKubun_1" class="radShokuRule" value="1" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(5,0) = "1")  or (apFormatTbl(0,0) = 1) then Response.Write("checked")  %> /><label
                for="rdoKashiraMojiKubun_1">指定なし</label>&nbsp;
            <input type="radio" name="rdoKashiraMojiKubun" id="rdoKashiraMojiKubun_2" class="radShokuRule" value="2" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(5,0) = "2") then Response.Write("checked")  %> /><label
                for="rdoKashiraMojiKubun_2">指定する</label>&nbsp;&nbsp;
            <input type="text" name="txtKashiraMoji" id="txtKashiraMoji" class='txtShokuRule ime_mode_hankaku <% if (apFormatTbl(0,0) = 2 And apFormatTbl(5,0) = "1")  or (apFormatTbl(0,0) = 1) then Response.Write("txtDisabled") %>' value='<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(6,0)) %>'
                maxlength="5" size="9" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(5,0) = "1")  or (apFormatTbl(0,0) = 1) then Response.Write("disabled") %> /><label for="rdoKensaku_3">で始まるコードとする(上限５文字)</label>
        </td>
    </tr>
    <tr>
        <td class="sub_cell_header cell_center">
            使用コード範囲
        </td>
        <td class="sub_cell_field cell_left">
            <input type="checkbox" id="labelCodeHaniKubun" name="chkCodeHaniKubun" value="<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(7,0))  %><% if apFormatTbl(0,0) = 1 then Response.Write("1")  %>" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(7,0) = "2") then Response.Write("checked")  %>>
            <label for="labelCodeHaniKubun">コード範囲を指定する</label>&nbsp;
            <label for="rdoKensaku_3" name="labCodeHaniStart">
                <% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(6,0)) %></label>
            <input type="text" name="txtCodeHaniStart" id="txtCodeHaniStart" class='txtShokuRule ime_mode_hankaku <% if (apFormatTbl(0,0) = 2 And apFormatTbl(7,0) = "1")  or (apFormatTbl(0,0) = 1) then Response.Write("txtDisabled") %>' value='<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(8,0))  %>'
                maxlength="13" size="17" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(7,0) = "1")  or (apFormatTbl(0,0) = 1) then Response.Write("disabled") %> />&nbsp;～&nbsp;<label for="rdoKensaku_3" name="labCodeHaniStop"><% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(6,0)) %></label>
            <input type="text" name="txtCodeHaniStop" id="txtCodeHaniStop" class='txtShokuRule ime_mode_hankaku <% if (apFormatTbl(0,0) = 2 And apFormatTbl(7,0) = "1")  or (apFormatTbl(0,0) = 1) then Response.Write("txtDisabled") %>' value='<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(9,0))  %>'
                maxlength="13" size="17" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(7,0) = "1")  or (apFormatTbl(0,0) = 1) then Response.Write("disabled") %> />
        </td>
    </tr>
    <tr>
        <td class="sub_cell_header cell_center">
            自動付番
        </td>
        <td class="sub_cell_field cell_left">
            <input type="radio" name="rdoJidouFuban" id="rdoJidouFuban_1" class="radShokuRule" value="1" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(10,0) = "1") or (apFormatTbl(0,0) = 1) then Response.Write("checked")   %> /><label
                for="rdoJidouFuban_1">自動付番しない</label><br />
            <input type="radio" name="rdoJidouFuban" id="rdoJidouFuban_2" class="radShokuRule" value="2" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(10,0) = "2") then Response.Write("checked")  %> <%' If apFormatTbl(7,0) = "1" Then Response.Write(" disabled") %> /><label
                for="rdoJidouFuban_2">使用コード範囲にしたがって自動付番する</label><br />
            <% If CLng(aplngSCode) <> 0 Then %>
            <input type="radio" name="rdoJidouFuban" id="rdoJidouFuban_3" class="radShokuRule" value="3" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(10,0) = "3") then Response.Write("checked")  %> <%' If apFormatTbl(7,0) = "1" Then Response.Write(" disabled") %> /><label
                for="rdoJidouFuban_3">頭文字 + 仕入先食材コード で自動付番する
            </label>
            <% End If %>
        </td>
    </tr>
    <tr>
        <td class="sub_cell_header cell_center">
            食材名称登録ルール
        </td>
        <td class="sub_cell_field cell_left">
            <textarea name="txtMeishoRule" id="txtMeishoRule" rows="3" cols="70" class="txtShokuRule"><% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(11,0)) %></textarea>
        </td>
    </tr>
</table>
<table class="" style="width: 700px;">
    <colgroup>
        <col width="600px">
        <col width="150">
    </colgroup>
    <tr>
        <td></td>
        <td>
            <div style="margin:5px 5px;"><img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="Img2" name="imgPT01Reset" alt="入力リセット" style="cursor:pointer;" class="img_button img_right"></div>
        </td>
    </tr>
</table>
<table style="width: 700px;">
    <tr>
        <td>※</td>
        <td>食材コードとして使用できる文字は半角英数字のみです。</td>
    </tr>
    <tr>
        <td>※</td>
        <td>使用コード範囲を指定する場合、入力桁数は揃えて入力してください。</td>
    </tr>
    <tr>
        <td></td>
        <td><span style="padding-right:7px;">例)</span>1～999までを指定する場合、「001～999」と入力。</td>
    </tr>
    <tr>
        <td></td>
        <td>なお、自動付番する場合、使用コード範囲は数値のみの入力となります。</td>
    </tr>
    <tr>
        <td>※</td>
        <td>FTPで食材マスタを更新している企業仕入先の場合、使用コード範囲にしたがった自動付番の設定はできません。</td>
    </tr>
</table>
</div><!-- pt01-1 -->
<br />
<div id="pt02" style="background-color:#FFCC66; width: 700px; padding:10px 10px 0px 10px;">
<table class="" style="width: 700px;">
    <colgroup>
        <col width="600px">
        <col width="100px">
    </colgroup>
    <tr>
        <td class="sub_cell_field cell_left" style="border-style:none;">
             食材マスタの登録更新権限の設定 および 企業/仕入先での入力(設定)項目の制御
        </td>
        <td class="sub_cell_field cell_right" style="border-style:none;">
            <div>
                <img src="<% = G_CON_IMG_BTN_TOGGLE_CLOSE %>" id="pt02ToggleDiv" name="pt02ToggleDiv"
                        alt="出力条件を非表示にします" style="cursor: pointer;" class="img_button img_right">
            </div>
        </td>
    </tr>
</table>
</div><!-- pt02 -->
<div id="pt02_01" style="background-color:#FFCC66; width: 700px; padding:5px 10px 10px 10px;">
<table class="tbl_shadow tbl_border" style="width: 700px;">
    <colgroup>
        <col width="170px">
        <col width="*">
    </colgroup>
    <tr>
        <td class="sub_cell_header cell_center" nowrap>
            新規登録権限
        </td>
        <td class="sub_cell_field cell_left" nowrap>
            <input type="radio" name="rdoNewTouRoku" id="rdoNewTouRoku_3" class="radShokuRule" value="3" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(12,0) = "3")  or (apFormatTbl(0,0) = 1) then Response.Write("checked")  %> /><label
                for="rdoNewTouRoku_3">双方許可する</label>&nbsp;
            <input type="radio" name="rdoNewTouRoku" id="rdoNewTouRoku_2" class="radShokuRule" value="2" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(12,0) = "2") then Response.Write("checked")  %> /><label
                for="rdoNewTouRoku_2">仕入先でのみ許可する</label>&nbsp;
            <input type="radio" name="rdoNewTouRoku" id="rdoNewTouRoku_1" class="radShokuRule" value="1" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(12,0) = "1") then Response.Write("checked")  %> /><label
                for="rdoNewTouRoku_1">企業でのみ許可する</label>
        </td>
    </tr>
    <tr>
        <td class="sub_cell_header cell_center" nowrap>
            更新権限
        </td>
        <td class="sub_cell_field cell_left" nowrap>
            <input type="radio" name="rdoUpdateKigen" id="rdoUpdateKigen_3" class="radShokuRule" value="3" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(13,0) = "3")  or (apFormatTbl(0,0) = 1) then Response.Write("checked")  %> /><label
                for="rdoUpdateKigen_3">双方許可する</label>&nbsp;
            <input type="radio" name="rdoUpdateKigen" id="rdoUpdateKigen_2" class="radShokuRule" value="2" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(13,0) = "2") then Response.Write("checked")  %> /><label
                for="rdoUpdateKigen_2">仕入先でのみ許可する</label>&nbsp;
            <input type="radio" name="rdoUpdateKigen" id="rdoUpdateKigen_1" class="radShokuRule" value="1" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(13,0) = "1") then Response.Write("checked")  %> /><label
                for="rdoUpdateKigen_1">企業でのみ許可する</label>

        </td>
    </tr>
    <tr class="<%=cfIIf(apblnShohinInfoDispFlg, "", "nodisp") %>">
        <td class="sub_cell_header cell_center" nowrap>
            商品情報管理区分更新権限
        </td>
        <td class="sub_cell_field cell_left" nowrap>
            <input type="radio" name="rdoShohinInfoKanri" id="rdoShohinInfoKanri_3" class="radShokuRule" value="3" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(32,0) = "3")  or (apFormatTbl(0,0) = 1) then Response.Write("checked")  %> /><label
                for="rdoShohinInfoKanri_3">双方許可する</label>&nbsp;
            <input type="radio" name="rdoShohinInfoKanri" id="rdoShohinInfoKanri_2" class="radShokuRule" value="2" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(32,0) = "2") then Response.Write("checked")  %> /><label
                for="rdoShohinInfoKanri_2">仕入先でのみ許可する</label>&nbsp;
            <input type="radio" name="rdoShohinInfoKanri" id="rdoShohinInfoKanri_1" class="radShokuRule" value="1" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(32,0) = "1") then Response.Write("checked")  %> /><label
                for="rdoShohinInfoKanri_1">企業でのみ許可する</label>
        </td>
    </tr>
    <tr>
        <td class="sub_cell_header cell_center" nowrap>
            添付ファイル編集権限
        </td>
        <td class="sub_cell_field cell_left" nowrap>
            <input type="radio" name="rdoAttachmentFileEditAuth" id="rdoAttachmentFileEditAuth_3" value="3" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_ATTACHMENT_FILE_EDIT_AUTH_KUBUN,0) = "3")  or (apFormatTbl(0,0) = 1) then Response.Write("checked")  %> /><label
                for="rdoAttachmentFileEditAuth_3">双方許可する</label>&nbsp;
            <input type="radio" name="rdoAttachmentFileEditAuth" id="rdoAttachmentFileEditAuth_2" value="2" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_ATTACHMENT_FILE_EDIT_AUTH_KUBUN,0) = "2") then Response.Write("checked")  %> /><label
                for="rdoAttachmentFileEditAuth_2">仕入先でのみ許可する</label>&nbsp;
            <input type="radio" name="rdoAttachmentFileEditAuth" id="rdoAttachmentFileEditAuth_1" value="1" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_ATTACHMENT_FILE_EDIT_AUTH_KUBUN,0) = "1") then Response.Write("checked")  %> /><label
                for="rdoAttachmentFileEditAuth_1">企業でのみ許可する</label>
        </td>
    </tr>
</table>
<br />
<table class="tbl_shadow tbl_border" style="width: 700px;">
    <colgroup>
        <col width="*">
    </colgroup>
    <tr>
        <td class="sub_cell_header cell_center">
            仕入先による入力（設定）項目の制御
        </td>
    </tr>
</table>
<table class="tbl_shadow tbl_border" style="width: 700px;">
    <colgroup>
        <col width="150px">
        <col width="*">
    </colgroup>
    <% If apFormatTbl(2,0) <> "0" Then %>
    <tr>
        <td class="sub_cell_header cell_center">
            食材自動承認区分
        </td>
        <td class="sub_cell_field cell_left" style="color:Red;">
            <% If apFormatTbl(35,0) = "0" Then Response.Write("自動承認無し") %>
            <% If apFormatTbl(35,0) = "1" Then Response.Write("自動承認有り(新規食材のみ)") %>
            <% If apFormatTbl(35,0) = "2" Then Response.Write("自動承認有り(更新食材のみ)") %>
            <% If apFormatTbl(35,0) = "3" Then Response.Write("自動承認有り(新規食材・更新食材両方)") %>
        </td>
    </tr>
    <% End If %>
    <tr>
        <td class="sub_cell_header cell_center">
            企業食材コード
        </td>
        
        <td class="sub_cell_field cell_left">
            <% If apFormatTbl(35,0) <> "0" Then %>
            <input type="radio" name="rdoKigyoShokuCode" id="rdoKigyoShokuCode_3" class="radShokuRule" value="3" disabled /><label
                for="rdoKigyoShokuCode_3">入力任意</label>&nbsp;
            <input type="radio" name="rdoKigyoShokuCode" id="rdoKigyoShokuCode_2" class="radShokuRule" value="2" disabled checked /><label
                for="rdoKigyoShokuCode_2">入力必須</label>&nbsp;
            <input type="radio" name="rdoKigyoShokuCode" id="rdoKigyoShokuCode_1" class="radShokuRule" value="1" disabled /><label
                for="rdoKigyoShokuCode_1">入力不可</label>
            <% Else %>
            <input type="radio" name="rdoKigyoShokuCode" id="rdoKigyoShokuCode_3" class="radShokuRule" value="3" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(14,0) = "3") or apFormatTbl(0,0) = 1 then Response.Write("checked") %> /><label
                for="rdoKigyoShokuCode_3">入力任意</label>&nbsp;
            <input type="radio" name="rdoKigyoShokuCode" id="rdoKigyoShokuCode_2"  class="radShokuRule" value="2" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(14,0) = "2") then Response.Write("checked")  %> /><label
                for="rdoKigyoShokuCode_2">入力必須</label>&nbsp;
            <input type="radio" name="rdoKigyoShokuCode" id="rdoKigyoShokuCode_1" class="radShokuRule" value="1" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(14,0) = "1" ) then Response.Write("checked")  %> /><label
                for="rdoKigyoShokuCode_1">入力不可</label>
            <% End If %>
        </td>
    </tr>
    <tr>
        <td class="sub_cell_header cell_center">
            企業食材名称
        </td>
        <td class="sub_cell_field cell_left">
            <% If apFormatTbl(35,0) <> "0" Then %>
            <input type="radio" name="rdoKigyoShokuName" id="rdoKigyoShokuName_3" class="radShokuRule" value="3" disabled /><label
                for="rdoKigyoShokuName_3">入力任意</label>&nbsp;
            <input type="radio" name="rdoKigyoShokuName" id="rdoKigyoShokuName_2" class="radShokuRule" value="2" disabled checked /><label
                for="rdoKigyoShokuName_2">入力必須</label>&nbsp;
            <input type="radio" name="rdoKigyoShokuName" id="rdoKigyoShokuName_1" class="radShokuRule" value="1" disabled /><label
                for="rdoKigyoShokuName_1">入力不可</label>
            <% Else %>
            <input type="radio" name="rdoKigyoShokuName" id="rdoKigyoShokuName_3" class="radShokuRule" value="3" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(15,0) = "3") or apFormatTbl(0,0) = 1 then Response.Write("checked") %> /><label
                for="rdoKigyoShokuName_3">入力任意</label>&nbsp;
            <input type="radio" name="rdoKigyoShokuName" id="rdoKigyoShokuName_2" class="radShokuRule" value="2" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(15,0) = "2") then Response.Write("checked")  %> /><label
                for="rdoKigyoShokuName_2">入力必須</label>&nbsp;
            <input type="radio" name="rdoKigyoShokuName" id="rdoKigyoShokuName_1" class="radShokuRule" value="1" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(15,0) = "1" ) then Response.Write("checked")  %> /><label
                for="rdoKigyoShokuName_1">入力不可</label>
            <% End If %>
        </td>
    </tr>
    <tr>
        <td class="sub_cell_header cell_center">
            企業食材カナ名称
        </td>
        <td class="sub_cell_field cell_left">
            <% If apFormatTbl(35,0) <> "0" Then %>
            <input type="radio" name="rdoKigyoShokuKanaName" id="rdoKigyoShokuKanaName_3" class="radShokuRule" value="3" disabled /><label
                for="rdoKigyoShokuKanaName_3">入力任意</label>&nbsp;
            <input type="radio" name="rdoKigyoShokuKanaName" id="rdoKigyoShokuKanaName_2" class="radShokuRule" value="2" disabled checked /><label
                for="rdoKigyoShokuKanaName_2">入力必須</label>&nbsp;
            <input type="radio" name="rdoKigyoShokuKanaName" id="rdoKigyoShokuKanaName_1" class="radShokuRule" value="1" disabled /><label
                for="rdoKigyoShokuKanaName_1">入力不可</label>
            <% Else %>
            <input type="radio" name="rdoKigyoShokuKanaName" id="rdoKigyoShokuKanaName_3" class="radShokuRule" value="3" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(16,0) = "3") or apFormatTbl(0,0) = 1 then Response.Write("checked") %> /><label
                for="rdoKigyoShokuKanaName_3">入力任意</label>&nbsp;
            <input type="radio" name="rdoKigyoShokuKanaName" id="rdoKigyoShokuKanaName_2" class="radShokuRule" value="2" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(16,0) = "2") then Response.Write("checked")  %> /><label
                for="rdoKigyoShokuKanaName_2">入力必須</label>&nbsp;
            <input type="radio" name="rdoKigyoShokuKanaName" id="rdoKigyoShokuKanaName_1" class="radShokuRule" value="1" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(16,0) = "1" ) then Response.Write("checked")  %> /><label
                for="rdoKigyoShokuKanaName_1">入力不可</label>
            <% End If %>
        </td>
    </tr>
    <tr>
        <td class="sub_cell_header cell_center">
            規格
        </td>
        <td class="sub_cell_field cell_left">
            <input type="radio" name="rdoShiIreKikaku" id="rdoShiIreKikaku_2" class="radShokuRule" value="3" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(17,0) = "3")  or (apFormatTbl(0,0) = 1) then Response.Write("checked")  %> /><label
                for="rdoShiIreKikaku_2">入力任意</label>
            <input type="radio" name="rdoShiIreKikaku" id="rdoShiIreKikaku_1" class="radShokuRule" value="2" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(17,0) = "2") then Response.Write("checked")  %> /><label
                for="rdoShiIreKikaku_1">入力必須</label>&nbsp;
        </td>
    </tr>
    <tr>
        <td class="sub_cell_header cell_center">
            食材大分類
        </td>
        <td class="sub_cell_field cell_left">
            <% If apFormatTbl(35,0) <> "0" Then %>
			    <input type="radio" name="rdoShokuDaiBunrui" id="rdoShokuDaiBunrui_3" class="radShokuRule" value="3" disabled /><label
			    for="rdoShokuDaiBunrui_3">設定任意</label>&nbsp;
			    <input type="radio" name="rdoShokuDaiBunrui" id="rdoShokuDaiBunrui_2" class="radShokuRule" value="2" disabled checked /><label
			    for="rdoShokuDaiBunrui_2">設定必須</label>&nbsp;
			    <input type="checkbox" name="chkShokuDaiBunruiShokiKubun" value='<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(19,0))  %><% if apFormatTbl(0,0) = 1 then Response.Write("1")  %>' class="chkShokuRule" id="chkShokuDaiBunruiShokiKubun"
			    <% if (apFormatTbl(0,0) = 2 And apFormatTbl(19,0) = "2") then Response.Write("checked='checked'")  %>><label for="chkShokuDaiBunruiShokiKubun">初期値で設定</label>&nbsp;&nbsp;&nbsp;
			    <select style="width:170px;" id="selShokuDaiBunruiShokiValue" name="selShokuDaiBunruiShokiValue" class="txtShokuRule" <% if not (apFormatTbl(0,0) = 2 And apFormatTbl(19,0) = "2") then Response.Write("disabled")  %>>
			    </select>
			    <input type="radio" name="rdoShokuDaiBunrui" id="rdoShokuDaiBunrui_1" class="radShokuRule" value="1" disabled /><label
			    for="rdoShokuDaiBunrui_1">設定不可</label>&nbsp;
			<% Else %>
			    <input type="radio" name="rdoShokuDaiBunrui" id="rdoShokuDaiBunrui_3" class="radShokuRule" value="3" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_DAIBUNRUI_INPUT_CONTROL,0) = "3")  or (apFormatTbl(0,0) = 1) then Response.Write("checked") %> /><label
			    for="rdoShokuDaiBunrui_3">設定任意</label>&nbsp;
			    <input type="radio" name="rdoShokuDaiBunrui" id="rdoShokuDaiBunrui_2" class="radShokuRule" value="2" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_DAIBUNRUI_INPUT_CONTROL,0) = "2") then Response.Write("checked")  %> /><label
			    for="rdoShokuDaiBunrui_2">設定必須</label>&nbsp;
			    <input type="checkbox" name="chkShokuDaiBunruiShokiKubun" value='<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(19,0))  %><% if apFormatTbl(0,0) = 1 then Response.Write("1")  %>' class="chkShokuRule" id="chkShokuDaiBunruiShokiKubun"
			    <% if (apFormatTbl(0,0) = 2 And apFormatTbl(19,0) = "2") then Response.Write("checked='checked'")  %> <% If (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_DAIBUNRUI_INPUT_CONTROL,0) = "1") Then Response.Write("disabled") %>><label for="chkShokuDaiBunruiShokiKubun">初期値で設定</label>&nbsp;&nbsp;&nbsp;
			    <select style="width:170px;" id="selShokuDaiBunruiShokiValue" name="selShokuDaiBunruiShokiValue" class="txtShokuRule" <% if not (apFormatTbl(0,0) = 2 And apFormatTbl(19,0) = "2") then Response.Write("disabled")  %>>
			    </select>
			    <input type="radio" name="rdoShokuDaiBunrui" id="rdoShokuDaiBunrui_1" class="radShokuRule" value="1" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_DAIBUNRUI_INPUT_CONTROL,0) = "1") then Response.Write("checked")  %> /><label
			    for="rdoShokuDaiBunrui_1">設定不可</label>&nbsp;
			<% End If %>

            <input type="hidden" id="selShokuDaiBunruiShokiValue_FlagNoSelect" value="1" />
            <input type="hidden" id="selShokuDaiBunruiShokiValue_ValueType" value="0" />
            <input type="hidden" id="selShokuDaiBunruiShokiValue_InitValue" value='<% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_DAIBUNRUI_INPUT_CONTROL,0) <> "1") then Response.Write(apFormatTbl(20,0)) %>' />
        </td>
    </tr>
    <tr>
        <td class="sub_cell_header cell_center">
            食材中分類
        </td>
        <td class="sub_cell_field cell_left">
        	<input type="radio" name="rdoShokuChuBunrui" id="rdoShokuChuBunrui_3" class="radShokuRule" value="3" 
                <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_CHUBUNRUI_INPUT_CONTROL,0) = "3")  or (apFormatTbl(0,0) = 1) then Response.Write("checked ")   %>
                <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_DAIBUNRUI_INPUT_CONTROL,0) = "1") then Response.Write("disabled")   %> /><label
                for="rdoShokuChuBunrui_3">設定任意</label>&nbsp;
            <input type="radio" name="rdoShokuChuBunrui" id="rdoShokuChuBunrui_2" class="radShokuRule" value="2" 
                <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_CHUBUNRUI_INPUT_CONTROL,0) = "2") then Response.Write("checked ")  %>
                <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_DAIBUNRUI_INPUT_CONTROL,0) = "1") then Response.Write("disabled") %> /><label
                for="rdoShokuChuBunrui_2">設定必須</label>&nbsp;
            <input type="checkbox" name="chkShokuChuBunruiShokiKubun" value='<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(22,0))  %><% if apFormatTbl(0,0) = 1 then Response.Write("1")  %>' class="chkShokuRule" id="chkShokuChuBunruiShokiKubun"
                <% if (apFormatTbl(0,0) = 2 And apFormatTbl(22,0) = "2") then Response.Write("checked='checked'")  %> <% If (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_CHUBUNRUI_INPUT_CONTROL,0) = "1") Then Response.Write("disabled") %> /><label for="chkShokuChuBunruiShokiKubun">初期値で設定</label>&nbsp;&nbsp;&nbsp;
            <select style="width:170px;" id="selShokuChuBunruiShokiValue" name="selShokuChuBunruiShokiValue" class="txtShokuRule" <% if not (apFormatTbl(0,0) = 2 And apFormatTbl(22,0) = "2") then Response.Write("disabled")  %>>
            </select>
            <input type="radio" name="rdoShokuChuBunrui" id="rdoShokuChuBunrui_1" class="radShokuRule" value="1" 
                <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_CHUBUNRUI_INPUT_CONTROL,0) = "1") then Response.Write("checked ")  %>
                <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_DAIBUNRUI_INPUT_CONTROL,0) = "1") then Response.Write("disabled") %> /><label
                for="rdoShokuChuBunrui_1">設定不可</label>&nbsp;
            <input type="hidden" id="selShokuChuBunruiShokiValue_FlagNoSelect" value="2" />
            <input type="hidden" id="selShokuChuBunruiShokiValue_FlagKeepSelected" value="1" />
            <input type="hidden" id="selShokuChuBunruiShokiValue_ValueType" value="0" />
            <input type="hidden" id="selShokuChuBunruiShokiValue_InitValue" value='<% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_CHUBUNRUI_INPUT_CONTROL,0) <> "1")  then Response.Write(apFormatTbl(23,0)) %>' />
	        <input type="hidden" id="selShokuChuBunruiShokiValue_IdDaiBunrui" name="selShokuChuBunruiShokiValue_IdDaiBunrui" value="selShokuDaiBunruiShokiValue" />
        </td>
    </tr>
</table>
<br />
<table class="tbl_shadow tbl_border" style="width: 700px;">
    <colgroup>
        <col width="*">
    </colgroup>
    <tr>
        <td class="sub_cell_header cell_center">
            企業による入力（設定）項目の制御
        </td>
    </tr>
</table>
<table class="tbl_shadow tbl_border" style="width: 700px;">
    <colgroup>
        <col width="150px">
        <col width="*">
    </colgroup>
    <% If apFormatTbl(2,0) <> "0" Then %>
    <tr>
        <td class="sub_cell_header cell_center">
            規格
        </td>
        <td class="sub_cell_field cell_left">
            <input type="radio" name="rdoKigyoKikaku" id="rdoKigyoKikaku_1" class="radShokuRule" value="1" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(24,0) = "1")  or (apFormatTbl(0,0) = 1) then Response.Write("checked")  %> /><label
                for="rdoKigyoKikaku_1">企業に委任しない</label>&nbsp;
            <input type="radio" name="rdoKigyoKikaku" id="rdoKigyoKikaku_2" class="radShokuRule" value="2" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(24,0) = "2") then Response.Write("checked")  %> /><label
                for="rdoKigyoKikaku_2">企業に委任する</label>
        </td>
    </tr>
    <% Else %>
    <tr>
        <td class="sub_cell_header cell_center">
            食材中分類
        </td>
        <td class="sub_cell_field cell_left">
            <input type="radio" name="rdoShokuzaiChubunruiHissuKubun" id="rdoShokuzaiChubunruiHissuKubun_0" value="0" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_CHUBUNRUI_HISSU_KUBUN,0) = "0")  or (apFormatTbl(0,0) = 1) then Response.Write("checked")  %> /><label
                for="rdoShokuzaiChubunruiHissuKubun_0">設定任意</label>&nbsp;
            <input type="radio" name="rdoShokuzaiChubunruiHissuKubun" id="rdoShokuzaiChubunruiHissuKubun_1" value="1" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(X_CON_SHOKUZAI_CHUBUNRUI_HISSU_KUBUN,0) = "1") then Response.Write("checked")  %> /><label
                for="rdoShokuzaiChubunruiHissuKubun_1">設定必須</label>
        </td>
    </tr>
    <% End If %>
</table>
<table class="" style="width: 700px;">
    <colgroup>
        <col width="600px">
        <col width="150">
    </colgroup>
    <tr>
        <td></td>
        <td>
            <div style="margin:5px 5px;"><img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="Img3" name="imgPT02Reset" alt="入力リセット" style="cursor:pointer;" class="img_button img_right"></div>
        </td>
    </tr>
</table>
</div><!-- pt02-1 -->
<br />

<div id="pt03" style="background-color:#FFCC66; width: 700px; padding:10px 10px 0px 10px;">
<table class="" style="width: 700px;">
    <colgroup>
        <col width="600px">
        <col width="100px">
    </colgroup>
    <tr>
        <td class="sub_cell_field cell_left" style="border-style:none;">
             仕入先側で変更された際に通知が必要な項目（未承認一覧にあげるべき変更内容）
        </td>
        <td class="sub_cell_field cell_right" style="border-style:none;">
            <div>
                <img src="<% = G_CON_IMG_BTN_TOGGLE_CLOSE %>" id="pt03ToggleDiv" name="pt03ToggleDiv"
                        alt="出力条件を非表示にします" style="cursor: pointer;" class="img_button img_right">
            </div>
        </td>
    </tr>
</table>
</div><!-- pt03 -->
<div id="pt03_01" style="background-color:#FFCC66; width: 700px; padding:5px 10px 10px 10px;">
<table class="tbl_shadow tbl_border" style="width: 700px;">
    <colgroup>
        <col width="150px">
        <col width="*">
    </colgroup>
    <tr>
        <td class="sub_cell_header cell_center">
            通知必要項目
        </td>
        <td class="sub_cell_field cell_left">
            <div style="float: left;">
                <input type="checkbox" name="chkGyoshaShokuCode" id="chkGyoshaShokuCode" value='<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(25,0))  %><% if apFormatTbl(0,0) = 1 then Response.Write("1")  %>' class="chkShokuRule" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(25,0) = "2") then Response.Write("checked='checked'")  %>><label for="chkGyoshaShokuCode">仕入先食材コード</label><br />
                <input type="checkbox" name="chkKikakuTsuuti" id="chkKikakuTsuuti" value='<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(28,0))  %><% if apFormatTbl(0,0) = 1 then Response.Write("2")  %>' class="chkShokuRule" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(28,0) = "2")  or (apFormatTbl(0,0) = 1) then Response.Write("checked='checked'")  %>><label for="chkKikakuTsuuti">規格</label><br />
                <input type="checkbox" name="chkHaisou" id="chkHaisou" value='<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(30,0))  %><% if apFormatTbl(0,0) = 1 then Response.Write("1")  %>' class="chkShokuRule" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(30,0) = "2") then Response.Write("checked='checked'")  %>><label for="chkHaisou">配送パターン</label>
            </div>
            <div style="float: left; margin-left: 10px;">
                <input type="checkbox" name="chkGyoshaShokuName" id="chkGyoshaShokuName" value='<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(26,0))  %><% if apFormatTbl(0,0) = 1 then Response.Write("1")  %>' class="chkShokuRule" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(26,0) = "2") then Response.Write("checked='checked'")  %>><label for="chkGyoshaShokuName">仕入先食材名称</label><br />
                <input type="checkbox" name="chkKikakuTsuutiKana" id="chkKikakuTsuutiKana" value='<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(29,0))  %><% if apFormatTbl(0,0) = 1 then Response.Write("1")  %>' class="chkShokuRule" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(29,0) = "2") then Response.Write("checked='checked'")  %>><label for="chkKikakuTsuutiKana">規格カナ</label><br />
                <input type="checkbox" name="chkSouba" id="chkSouba" value='<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(31,0))  %><% if apFormatTbl(0,0) = 1 then Response.Write("1")  %>' class="chkShokuRule" <% if (apFormatTbl(0,0) = 2 And apFormatTbl(31,0) = "2") then Response.Write("checked='checked'")  %>><label for="chkSouba">相場品の単価変更</label>
            </div>
            <div style="float: left; margin-left: 10px;">
                <input type="checkbox" name="chkGyoshaShokuKanaName" id="chkGyoshaShokuKanaName" value='<% if apFormatTbl(0,0) = 2 then Response.Write(apFormatTbl(27,0))  %><% if apFormatTbl(0,0) = 1 then Response.Write("1")  %>' class="chkShokuRule"
                    <% if (apFormatTbl(0,0) = 2 And apFormatTbl(27,0) = "2") then Response.Write("checked='checked'")  %>><label for="chkGyoshaShokuKanaName">仕入先食材カナ名称</label>
            </div>
        </td>
    </tr>
</table>
<table class="" style="width: 700px;">
    <colgroup>
        <col width="600px">
        <col width="150">
    </colgroup>
    <tr>
        <td></td>
        <td>
            <div style="margin:5px 5px;"><img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="Img4" name="imgPT03Reset" alt="入力リセット" style="cursor:pointer;" class="img_button img_right"></div>
        </td>
    </tr>
</table>
<table style="width: 700px;">
    <tr>
        <td style="width:13px;">※</td>
        <td>以下の項目が変更された場合は、未承認一覧にあがります。</td>
    </tr>
    <tr>
        <td></td>
        <td>取扱開始日、取扱終了日、単価単位、発注単位、発注入数、</td>
    </tr>
    <tr>
        <td></td>
        <td>消費税区分、発注区分、物流区分、相場品区分、新単価開始日、</td>
    </tr>
    <tr>
        <td></td>
        <td>本部単価、店舗単価(UP率/UP金額)、本部新単価、</td>
    </tr>
    <tr>
        <td></td>
        <td>店舗新単価(UP率/UP金額)、企業食材名称(*)、企業食材カナ名称(*)、</td>
    </tr>
    <tr>
        <td></td>
        <td>食材大分類(*)、食材中分類(*)、小数発注、
        </td>
    </tr>

    <tr>
        <td></td>
        <td>備考、配送パターン
        <% 'M_ｺﾝﾄﾛｰﾙ.新消費税区分使用ﾌﾗｸﾞ =  1 の場合 %>
        <% If apFormatTbl(X_CON_NEW_SHOUHIZEI_KUBUN,0) = "1" Then %>
           、新消費税区分開始日、新消費税区分
        <% End If %>
        <% 'M_企業修正.食材承認ルート設定使用段階が0(:使用しない)以外の場合 %>
        <% If apFormatTbl(X_CON_SHONIN_ROUTE_SETTINGS_USE_KUBUN,0) <> "0" Then %>
            、食材承認ルート
        <% End If %>
        </td>
    </tr>

</table>
<table style="margin-top:15px;width: 700px;">
    <tr>
        <td>但し、企業仕入先マスタの「食材自動承認区分」の設定が優先されます。</td>
    </tr>
    <tr>
        <td>(*)の項目は、企業仕入先マスタで「業者委任：可」と設定されていた場合、</td>
    </tr>
    <tr>
        <td>仕入先側で変更可能となります。</td>
    </tr>
</table>
</div><!-- pt03-1 -->

<%'共通セレクトボックス・レイヤー用hidden項目 %>
<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
<input type="hidden" id="idSelect_Common_FormId"            value="divKensaku" />
<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
<input type="hidden" id="hidLCreateDate"                value="<%=xStrCreateDate %>" />
<input type="hidden" id="hidInputLayerModify"           value="true" />
<input type="hidden" id="hidCheckCdList"                value="<%=apstrCheckCdList %>" />
<input type="hidden" id="hidCheckCdCnt"                 value="<%=apCheckCdCnt %>" />

    <% if apFormatTbl(0,0) = 2 then %>
    <div id="tmfj30DeleteButton">
        <img src="<% = G_CON_IMG_BTN_SUB_DELETE %>" id="" name="tmfj30DeleteButton"
            alt="" style="cursor: pointer;" class="img_button img_right"></div>
    <% end if %>
    <div id="tmfj30UpdateButton">
        <img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" id="" name="tmfj30UpdateButton"
            alt="" style="cursor: pointer;" class="img_button img_right"></div>
<%Else%>
<td class="cell_center">
    <span class="forMessage">出力可能なパターンが存在しません。</span>
</td>
</div><!-- ptAll -->
<%End If%>

<%

	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("selShokuDaiBunruiShokiValue", true)
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("selShokuChuBunruiShokiValue", true)

End Sub

%>
