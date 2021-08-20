<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Charset = "Shift_JIS"%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../common/cTime.asp"-->
<!--#INCLUDE FILE="../const.asp"-->
<!--#INCLUDE FILE="../error.asp"-->
<!--#INCLUDE FILE="shainAddMeisai_js.asp"-->
<!--#INCLUDE FILE="../../common/vbs_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名　: shainAddMeisai.asp
'*  機能概要　　: 社員追加・入替画面の検索結果
'*  備考　　　　:
'*  更新履歴　　: Rev 11.12.13 新規作成 by 神田
'*  　　　　    : Rev 14.09.22 勤怠シフト改修三次 by 内田
'*  　　　　　  : Rev 15.1.16 勤怠シフト改修５次 by 内田
'*  　　　　　  : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 16.4.1  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*              : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************

'メイン画面からの引継
Dim aplngShainCode	'社員CD
Dim apintKensaku    '検索条件
Dim aplngSelKigyoCd	'選択企業CD
Dim aplngSelTenpoCd	'選択店舗CD
Dim aplngSelBushoCd	'選択部署CD
Dim apstrDate		'選択日付(From)
Dim apstrDateCopyTo	'複写先選択日付(From)
Dim apstrBaseDate	'基点日
Dim apstrSessionID	'ﾜｰｸ作成SESSEIONID
Dim apstrCreateDate	'ﾜｰｸ作成日時
Dim apstrTimeArray	'選択時間配列
Dim apstrShiftTime	'ｼﾌﾄ開始時間

'検索画面からの引継
Dim apintSelKensu		'表示件数
Dim apintBirthDay		'年齢
Dim aplngShainCdFrom	'社員CD(From)
Dim aplngShainCdTo		'社員CD(To)
Dim apintShainSpanFlg	'値指定[1]/範囲指定[2]
Dim apstrShainName		'氏名
Dim apstrShainSearch	'氏名検索種類
Dim apstrKanriKubun		'管理区分(1～3)
Dim apintSyainTaisyou	'表示対象

'明細画面用変数
Dim apintPhase			'ﾌｪｰｽﾞ(0:検索実行、ページ遷移等 1:従業員追加)
Dim apintFcKubun		'FC区分
Dim aplngRcdNum			'ﾚｺｰﾄﾞ位置
Dim apintKensakuHoukou	'検索方向
Dim apstrShainData()	'社員ﾃﾞｰﾀ
Dim aplntShainCnt		'社員ﾃﾞｰﾀ総数
Dim apintShainResult	'社員ﾃﾞｰﾀ検索結果ﾌﾗｸﾞ
Dim apstrCheckJiTenData()	'入力ﾁｪｯｸ用社員ﾃﾞｰﾀ[自店舗存在]【入替処理時使用】
Dim apstrCheckJiTenCnt		'入力ﾁｪｯｸ用社員ﾃﾞｰﾀ総数[自店舗存在]【入替処理時使用】
Dim apstrCheckOuenData()	'入力ﾁｪｯｸ用社員ﾃﾞｰﾀ[応援かぶり]【入替処理時使用】
Dim aplngCheckOuenCnt		'入力ﾁｪｯｸ用社員ﾃﾞｰﾀ総数[応援かぶり]【入替処理時使用】
Dim aplngClickShainCd	'選択した社員CD
Dim objBASP

Const P_CON_ADD_SHIFT = 0   'ｼﾌﾄ作成
Const P_CON_ADD_DISP = 1    '複写時表示用
Const P_CON_ADD_MOTO = 2    '複写元
Const P_CON_ADD_SAKI = 3    '複写先

	'エラーCD初期化
	aplngErrorCd = 0

	'メイン
	Call asMain()
	
	If aplngErrorCd <> 0 Then
		'エラー画面へ
		Call asMakeHtml_ShainAddError(aplngErrorCd)
	End If
	
	'DB接続解除
	Call cfCloseDatabase()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: 社員追加・入替画面メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.09.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 16.4.1  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xIdx
Dim xKanriKubun

	'セッションチェック
	If Not cfSessionCheck_t Then Exit Sub

    If (Request("hidKensakuHoukou") = "0") Then
        'アクセスログの出力
        Call csWriteAccessLog("従業員検索")
    End If

	'DB接続
	If Not(cfConnectDatabase()) Then
		aplngErrorCd = 99
		Exit Sub
	End If

	'●●引継項目の取得●●
	Set objBASP = Server.CreateObject("BASP21")
	'メイン画面からの引継
	aplngShainCode  = Request("hidShainCode")	'社員CD
	apintKensaku    = Request("hidKensaku")    '検索条件
	aplngSelKigyoCd = Request("selKigyo")		'選択企業CD
	aplngSelTenpoCd = Request("selTenpoCd")		'選択店舗CD
	aplngSelBushoCd = Request("selBusyo")		'選択部署CD
	apstrDate       = Request("hidDate")		'選択日付(From)
	apstrDateCopyTo = Request("hidDateCopyTo")	'複写先選択日付(From)
	apstrBaseDate   = Request("hidBaseDate")	'基点日
	apstrSessionID  = Request("hidSessionId")	'ﾜｰｸ作成SESSEIONID
	apstrCreateDate = Request("hidCreateDate")	'ﾜｰｸ作成日時
	apstrTimeArray  = Split(Request("hidSubcel"),",")'選択時間配列
	apstrShiftTime  = Request("hidKaisiTime")	'ｼﾌﾄ開始時間
	'検索画面からの引継
	apintSelKensu     = Request("selHyoujiKensuList")'表示件数
	apintBirthDay     = Request("rdoSubBirthDay")	'年齢
	aplngShainCdFrom  = Request("txtSubSyainCdFrom")	'社員CD(From)
	aplngShainCdTo    = Request("txtSubSyainCdTo")	'社員CD(To)
	apintShainSpanFlg = Request("rdoSubSyainCdSpanFlg")	'値指定/範囲指定
	If aplngShainCdFrom = "" Then
		aplngShainCdFrom = 0
	End If
	If aplngShainCdTo = "" Then
		aplngShainCdTo = 99999999
	End If
	apstrShainName   = objBASP.Base64( Request("txtSubSyainName") , 5)'氏名
	apstrShainSearch = Request("rdoSubSyainSearch")	'氏名検索種類
	'管理区分
	xKanriKubun = ""
	For xIdx = 1 To 3
		If CStr(Request("selSubKanriKubun_" & xIdx )) <> "NOSELECT" Then
			If xKanriKubun = "" Then
				xKanriKubun = CStr(Request("selSubKanriKubun_" & xIdx ))
			Else
				xKanriKubun = xKanriKubun & "," & CStr(Request("selSubKanriKubun_" & xIdx ))
			End If
		End If
	Next
	If xKanriKubun = "" Then
		apstrKanriKubun = xKanriKubun
	Else
		apstrKanriKubun = Split(xKanriKubun,",")
	End If
	apintSyainTaisyou = Request("rdoSubSyainTaisyou")	'表示対象
	'明細画面用変数の取得
	apintPhase         = Request("hidPhase")		'ﾌｪｰｽﾞ
	aplngRcdNum        = Request("hidRcdNumber")	'ﾚｺｰﾄﾞ位置
	apintKensakuHoukou = Request("hidKensakuHoukou")'検索方向
	aplngClickShainCd  = Request("hidClickShainCd")	'選択した社員CD
	Set objBASP = Nothing
    If CStr(aplngClickShainCd) <> "" Then
        '(検索条件の)表示用社員CDから社員CDを取得
        'TODO18内部用社員CDに変更
        If Not cfGetNaibuShainCD(aplngSelKigyoCd, aplngClickShainCd, aplngNaibuSyainCd) Then Exit Sub
    End If

	
	'●●ﾜｰｸ更新処理●●
	If CStr(apintPhase) = "1" Then
	    If CLng(apintKensaku) = 1 Then
    		'ｼﾌﾄ作成
    		If Not afSubWorkUpdate(P_CON_ADD_SHIFT) Then Exit Sub
    	Else
    	    '複写
		    If Not afSubWorkUpdate(P_CON_ADD_DISP) Then Exit Sub     '表示用データ
		    If Not afSubWorkUpdate(P_CON_ADD_MOTO) Then Exit Sub     '複写元データ
		    If Not afSubWorkUpdate(P_CON_ADD_SAKI) Then Exit Sub     '複写先データ
        End If
	End If

	'●●FC区分を取得●●
	If Not afSubGetFcTenpoKubun() Then Exit Sub

	'●●社員ﾃﾞｰﾀ取得●●
	If Not afGetShainAdd_ShainData() Then Exit Sub

'※※入替チェックはしないため、コメントアウト※※
'	'入力ﾁｪｯｸ用ﾃﾞｰﾀ取得
'	aplngCheckOuenCnt  = 0
'	apstrCheckJiTenCnt = 0
'	If CStr(aplngShainCode) <> "0" Then
'		If Not afGetShainAdd_ChangeCheckData() Then Exit Sub
'	End If

    If (Request("hidKensakuHoukou") = "0") Then
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("従業員検索")
    End If

	'●●画面作成HTML●●
	Call asMakeHtml_ShainMeisai()

	'●●JavaScript作成●●
	Call asJavaScript_ShainAddMeisai()


End Sub
%>

<%
Function afSubGetFcTenpoKubun()
'************************************************************************
'*  関数名　　: Function afSubGetFcTenpoKubun()
'*  機能概要　: FC区分を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
Dim xSql

	afSubGetFcTenpoKubun = False

	xSql = ""
	xSql = xSql & "SELECT 真FC区分 "
	xSql = xSql & "  FROM M_店舗 "
	xSql = xSql & " WHERE 企業CD = " & aplngSelKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aplngSelTenpoCd
	Select Case cfGetSearchData(xSql,apintFcKubun,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afSubGetFcTenpoKubun(shainAddMeisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			aplngErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
			aplngErrorCd = 99
			Exit Function
		Case SQL_SUCCESS
	End Select

	afSubGetFcTenpoKubun = True

End Function
%>

<%
Function afGetShainAdd_ShainData()
'************************************************************************
'*  関数名　　: Function afGetShainAdd_ShainData()
'*  機能概要　: 社員データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xSql
Dim xShainSql	'社員ﾃﾞｰﾀｻﾌﾞｸｴﾘ
Dim xWorkSql	'WK社員CDｻﾌﾞｸｴﾘ
Dim xOuenSql	'応援社員CDｻﾌﾞｸｴﾘ(※社員入替時のみ)
Dim xFcTenpoSql	'FC店舗ｻﾌﾞｸｴﾘ
Dim xIdx
Dim xTaishoDate

	afGetShainAdd_ShainData = False

	If CLng(apintKensaku) = 1 Then
		'シフト作成
		xTaishoDate = apstrDate
	Else
	    '複写
		xTaishoDate = apstrDateCopyTo
	End If

	'◆◆社員ﾏｽﾀからﾃﾞｰﾀ取得◆◆

	'** ｻﾌﾞｸｴﾘの作成(M_社員) **
	xShainSql = ""
	'[社員]自店舗データ					※社員は店舗のみで判断
	xShainSql = xShainSql & " SELECT * "
	xShainSql = xShainSql & "      , 0 AS 応援ﾌﾗｸﾞ "
	xShainSql = xShainSql & "   FROM M_社員 "
	xShainSql = xShainSql & "  WHERE 企業CD = " & aplngSelKigyoCd
	xShainSql = xShainSql & "    AND CASE WHEN 新店舗開始日 <= '" & xTaishoDate & "' THEN 新店舗CD ELSE 店舗CD END = " & aplngSelTenpoCd
	If aplngSelBushoCd <> "NOSELECT" Then
        '部署選択時は所属部署の社員か応援可能社員を表示
	    xShainSql = xShainSql & "    AND (CASE WHEN 新店舗開始日 <= '" & xTaishoDate & "' THEN 新部署CD ELSE 部署CD END = " & aplngSelBushoCd
	    xShainSql = xShainSql & "           OR 応援区分 = 1) "
	End If
	xShainSql = xShainSql & "    AND 社員区分 = 0 "
	'UNION
	xShainSql = xShainSql & " UNION "
	'[P/A]自店舗・自店舗自部署データ	※P/Aは店舗・部署で判断
	xShainSql = xShainSql & " SELECT * "
	xShainSql = xShainSql & "      , 0 AS 応援ﾌﾗｸﾞ "
	xShainSql = xShainSql & "   FROM M_社員 "
	xShainSql = xShainSql & "  WHERE 企業CD = " & aplngSelKigyoCd
	xShainSql = xShainSql & "    AND CASE WHEN 新店舗開始日 <= '" & xTaishoDate & "' THEN 新店舗CD ELSE 店舗CD END = " & aplngSelTenpoCd
	If aplngSelBushoCd <> "NOSELECT" Then
	    xShainSql = xShainSql & "    AND CASE WHEN 新店舗開始日 <= '" & xTaishoDate & "' THEN 新部署CD ELSE 部署CD END = " & aplngSelBushoCd
	End If
	xShainSql = xShainSql & "    AND 社員区分 <> 0 "
	'UNION 
	xShainSql = xShainSql & " UNION "
	'[社員・P/A]他店舗・他部署のデータ	※自店舗の社員は除く！
	xShainSql = xShainSql & " SELECT M_社員.* "
	xShainSql = xShainSql & "      , 1 AS 応援ﾌﾗｸﾞ "
	xShainSql = xShainSql & "   FROM M_社員 "
	xShainSql = xShainSql & "   LEFT JOIN VM_従業員別応援先店舗 "
	xShainSql = xShainSql & "     ON M_社員.企業CD = VM_従業員別応援先店舗.企業CD "
	xShainSql = xShainSql & "    AND M_社員.社員CD = VM_従業員別応援先店舗.社員CD "
	xShainSql = xShainSql & "  WHERE M_社員.企業CD = " & aplngSelKigyoCd
	xShainSql = xShainSql & "    AND NOT (    CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd
	If aplngSelBushoCd <> "NOSELECT" Then
	    xShainSql = xShainSql & "             AND CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aplngSelBushoCd
	End If
	xShainSql = xShainSql & "            ) "
	xShainSql = xShainSql & "    AND NOT (    CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aplngSelTenpoCd
	xShainSql = xShainSql & "             AND M_社員.社員区分 = 0 "
	xShainSql = xShainSql & "            ) "
	xShainSql = xShainSql & "    AND ( VM_従業員別応援先店舗.応援先店舗CD = " & aplngSelTenpoCd
	xShainSql = xShainSql & "          OR "
	xShainSql = xShainSql & "          CASE WHEN VM_従業員別応援先店舗.新店舗開始日 <= '" & xTaishoDate & "' THEN VM_従業員別応援先店舗.新店舗CD ELSE VM_従業員別応援先店舗.店舗CD END = " & aplngSelTenpoCd
	xShainSql = xShainSql & "        ) "
	xShainSql = xShainSql & "    AND M_社員.応援区分 = 1 "

	'** ｻﾌﾞｸｴﾘの作成(ﾜｰｸ登録社員CD) **
	If CStr(aplngShainCode) = "0" Then
		'社員追加時⇒ﾜｰｸ登録社員
		xWorkSql = " SELECT 社員CD "
		xWorkSql = xWorkSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xWorkSql = xWorkSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionID & "'"
		xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "'"
		xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
		xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = '" & xTaishoDate & "'"
		xWorkSql = xWorkSql & " GROUP BY 社員CD "
	Else
		If CLng(apintKensaku) = 2 Then
            '代替時⇒ﾜｰｸ登録社員 + 選択社員
		    xWorkSql = " SELECT 社員CD "
		    xWorkSql = xWorkSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写"
		    xWorkSql = xWorkSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.SESSIONID = '" & apstrSessionID & "'"
		    xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.作成日時 = '" & apstrCreateDate & "'"
		    xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.サーバー名 = '" & cfGetServerName() & "'"
		    xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.年月日 = '" & apstrDate & "'"
		    xWorkSql = xWorkSql & "   AND ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.勤務区分, 2) <> 2"
		    xWorkSql = xWorkSql & " UNION "
		    xWorkSql = xWorkSql & " SELECT 社員CD "
		    xWorkSql = xWorkSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写"
		    xWorkSql = xWorkSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.SESSIONID = '" & apstrSessionID & "'"
		    xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.作成日時 = '" & apstrCreateDate & "'"
		    xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.サーバー名 = '" & cfGetServerName() & "'"
		    xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.年月日 = '" & apstrDateCopyTo & "'"
		    xWorkSql = xWorkSql & "   AND ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.勤務区分, 2) <> 2"
		    xWorkSql = xWorkSql & " UNION "
		    xWorkSql = xWorkSql & " SELECT TOP(1) " & aplngShainCode & " AS 社員CD "
		    xWorkSql = xWorkSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写"
		    xWorkSql = xWorkSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.SESSIONID = '" & apstrSessionID & "'"
		    xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.作成日時 = '" & apstrCreateDate & "'"
		    xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.サーバー名 = '" & cfGetServerName() & "'"
		    xWorkSql = xWorkSql & " GROUP BY 社員CD "
        Else
		    '社員入替時⇒選択社員
		    xWorkSql = " SELECT TOP(1) " & aplngShainCode & " AS 社員CD "
		    xWorkSql = xWorkSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		    xWorkSql = xWorkSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionID & "'"
		    xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "'"
		    xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
        End If
	End If

	'** ｻﾌﾞｸｴﾘの作成 **
	xOuenSql = ""
	If CStr(aplngShainCode) <> "0" Then
		'社員入替時(応援ﾃﾞｰﾀのある社員CD)
		xOuenSql = " UNION SELECT E_人員配置F.社員CD "
		xOuenSql = xOuenSql & "  FROM E_人員配置F "
		xOuenSql = xOuenSql & "  LEFT JOIN M_社員 "
		xOuenSql = xOuenSql & "    ON E_人員配置F.企業CD = M_社員.企業CD "
		xOuenSql = xOuenSql & "   AND E_人員配置F.社員CD = M_社員.社員CD "
		xOuenSql = xOuenSql & " WHERE E_人員配置F.企業CD = " & aplngSelKigyoCd
		xOuenSql = xOuenSql & "   AND E_人員配置F.年月日 = '" & xTaishoDate & "'"
		xOuenSql = xOuenSql & "   AND ( NOT (    E_人員配置F.店舗CD = " & aplngSelTenpoCd
		If aplngSelBushoCd <> "NOSELECT" Then
		    xOuenSql = xOuenSql & "              AND E_人員配置F.部署CD = " & aplngSelBushoCd
		Else
		    xOuenSql = xOuenSql & "              AND E_人員配置F.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END "
		End If
		xOuenSql = xOuenSql & "             ) "
		xOuenSql = xOuenSql & "         AND "
		xOuenSql = xOuenSql & "         E_人員配置F.勤務区分 <> 2 "
		xOuenSql = xOuenSql & "       ) "
		If CLng(apintKensaku) = 2 Then
		    '複写(社員代替)時(複写元・先に自店舗データがある社員CD)
		    xOuenSql = xOuenSql & " UNION SELECT E_人員配置F.社員CD "
		    xOuenSql = xOuenSql & "  FROM E_人員配置F "
	        xOuenSql = xOuenSql & "  LEFT JOIN M_社員 "
	        xOuenSql = xOuenSql & "    ON E_人員配置F.企業CD = M_社員.企業CD "
	        xOuenSql = xOuenSql & "   AND E_人員配置F.社員CD = M_社員.社員CD "
		    xOuenSql = xOuenSql & " WHERE E_人員配置F.企業CD = " & aplngSelKigyoCd
		    xOuenSql = xOuenSql & "   AND E_人員配置F.年月日 IN ('" & apstrDate & "', '" & apstrDateCopyTo & "') "
		    xOuenSql = xOuenSql & "   AND ( (    E_人員配置F.店舗CD = " & aplngSelTenpoCd
		    If aplngSelBushoCd <> "NOSELECT" Then
		        xOuenSql = xOuenSql & "              AND E_人員配置F.部署CD = " & aplngSelBushoCd
		    Else
		        xOuenSql = xOuenSql & "              AND E_人員配置F.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END "
		    End If
		    xOuenSql = xOuenSql & "             ) "
		    xOuenSql = xOuenSql & "         AND "
		    xOuenSql = xOuenSql & "         E_人員配置F.勤務区分 <> 2 "
		    xOuenSql = xOuenSql & "       ) "
		    xOuenSql = xOuenSql & "   AND E_人員配置F.社員CD NOT IN ("
		    xOuenSql = xOuenSql & "              SELECT 社員CD "
		    xOuenSql = xOuenSql & "                FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
		    xOuenSql = xOuenSql & "               WHERE SESSIONID = '" & apstrSessionID & "'"
		    xOuenSql = xOuenSql & "                 AND 作成日時 = '" & apstrCreateDate & "'"
    	    xOuenSql = xOuenSql & "                 AND サーバー名 = '" & cfGetServerName() & "'"
		    xOuenSql = xOuenSql & "                 AND 年月日 = '" & xTaishoDate & "')"
		End If

		xOuenSql = xOuenSql & " GROUP BY E_人員配置F.社員CD "
	End If

	If CStr(Right(SESSION("PROCID"),1)) = "1" Then
		'FCｼﾞｰ ﾛｸﾞｲﾝ時
		'**ｻﾌﾞｸｴﾘの作成**
		xFcTenpoSql = xFcTenpoSql & " SELECT 店舗CD "
		xFcTenpoSql = xFcTenpoSql & "   FROM M_店舗 "
		xFcTenpoSql = xFcTenpoSql & "  WHERE M_店舗.FCｵｰﾅｰ企業CD = " & Session("wk_ComCD")
	End If

	'**ﾒｲﾝSQLの作成**
	xSql = "  SELECT M_社員.社員CD "
	xSql = xSql & ", M_社員.氏名 "
	xSql = xSql & ", M_社員.応援ﾌﾗｸﾞ "
    'TODO18　表示用社員CDを追加
	xSql = xSql & ", M_社員.表示用社員CD "
	xSql = xSql & "  FROM ( " & xShainSql & ") M_社員 "
	xSql = xSql & "  LEFT JOIN M_店舗詳細"
	xSql = xSql & "    ON M_社員.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_社員.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN M_企業修正"
	xSql = xSql & "    ON M_社員.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_社員.企業CD = " & aplngSelKigyoCd
	If CStr(apintShainSpanFlg) = "1" Then
	'値指定
		If Clng(aplngShainCdFrom) <> 0 Then
        'TODO表示用社員CDに変更
		xSql = xSql & "   AND M_社員.表示用社員CD = " & aplngShainCdFrom
		End If
	Else
	'範囲指定
    'TODO表示用社員CDに変更
	xSql = xSql & "   AND M_社員.表示用社員CD >= " & aplngShainCdFrom
	xSql = xSql & "   AND M_社員.表示用社員CD <= " & aplngShainCdTo
	End If
	xSql = xSql & "   AND M_社員.入社年月日 <= '" & xTaishoDate & "'"
	xSql = xSql & "   AND (M_社員.退社年月日 >= '" & xTaishoDate & "' OR M_社員.退社年月日 IS NULL OR M_社員.退社年月日='')"
	If CStr(apintBirthDay) <> "3" Then
		'18歳未満・18歳以上の場合
		xSql = xSql & "   AND CASE WHEN M_社員.生年月日 = '9999/99/99' THEN 0"
		xSql = xSql & "            ELSE CASE WHEN CONVERT(VARCHAR,DATEADD(year,18,M_社員.生年月日),111) <= '" & xTaishoDate & "' THEN 2"
		xSql = xSql & "                      ELSE 1 "
		xSql = xSql & "                 END"
		xSql = xSql & "       END = " & CLng(apintBirthDay)
	End If
	If apstrShainName <> "" Then
		Select Case CStr(apstrShainSearch)
		Case "0" '曖昧
			xSql = xSql & "   AND M_社員.氏名 LIKE '%" & apstrShainName & "%'"
		Case "1" '完全一致
			xSql = xSql & "   AND M_社員.氏名 LIKE '"  & apstrShainName & "'"
		Case "2" '前方一致
			xSql = xSql & "   AND M_社員.氏名 LIKE '"  & apstrShainName & "%'"
		Case "3" '後方一致
			xSql = xSql & "   AND M_社員.氏名 LIKE '%" & apstrShainName & "'"
		End Select
	End If
	If IsArray(apstrKanriKubun) = True Then
		For xIdx = 0 To Ubound(apstrKanriKubun)
			xSql = xSql & "   AND (M_社員.管理区分  = " & Trim(apstrKanriKubun(xIdx))
			xSql = xSql & "     OR M_社員.管理区分2 = " & Trim(apstrKanriKubun(xIdx))
			xSql = xSql & "     OR M_社員.管理区分3 = " & Trim(apstrKanriKubun(xIdx)) & ")"
		Next
	End If
	'表示対象
	Select Case CStr(apintSyainTaisyou)
	Case "1"	'所属のみ
		xSql = xSql & "   AND M_社員.応援ﾌﾗｸﾞ = 0 "
	Case "2"	'応援のみ
		xSql = xSql & "   AND M_社員.応援ﾌﾗｸﾞ = 1 "
	Case "3"	'全員
	End Select
	'Work以外
	xSql = xSql & "   AND M_社員.社員CD NOT IN (" & xWorkSql & xOuenSql & ")"
	'FCｼﾞｰ ﾛｸﾞｲﾝ時
	If CStr(Right(SESSION("PROCID"),1)) = "1" Then
		xSql = xSql & "   AND CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END IN (" & xFcTenpoSql & ")"
	End If
	'閉店店舗対応
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"
	'ORDER BY
	xSql = xSql & " ORDER BY M_社員.応援ﾌﾗｸﾞ "
    'TODO表示用社員CDに変更
	xSql = xSql & "        , M_社員.表示用社員CD"
	'検索データの取得
	objConn.CommandTimeout = 60
	apintShainResult = cfMkSearchTbl(xSql, apintKensakuHoukou, CLng(apintSelKensu), aplngRcdNum, aplntShainCnt, apstrShainData, False)
	Select Case apintShainResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetShainAdd_ShainData(shainAddMeisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			aplngErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'データ無し処理
			aplngErrorCd = 21
			'JavaScript読込
			Call asJavaScript_ShainAddMeisai()
			Exit Function
	End Select


	afGetShainAdd_ShainData = True

End Function
%>

<%
Function afGetShainAdd_ChangeCheckData()
'************************************************************************
'*  関数名　　: Function afGetShainAdd_ChangeCheckData()
'*  機能概要　: 入替時入力チェックデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: ※入替チェックはしないため、コメントアウトされています
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xMotoData()
Dim xIdx
Dim xIndex
Dim xChkIdx
Dim xShainCode
Dim xCheckCnt
Dim xCheckData()

	afGetShainAdd_ChangeCheckData = False

	'元社員データを取得[自店舗ﾃﾞｰﾀのみ]
	Call asSetTimeData(apstrTimeArray , apstrShiftTime , xMotoData)


	'検索結果社員CDをカンマ編集
	xShainCode = ""
	For xIdx = 0 To Ubound(apstrShainData,2)
		If xIdx = 0 Then
			xShainCode = apstrShainData(0,xIdx)
		Else
			xShainCode = xShainCode & "," & apstrShainData(0,xIdx)
		End If
	Next

	'入力ﾁｪｯｸにかかるﾃﾞｰﾀを取得
	'[元ﾃﾞｰﾀと他店舗ﾃﾞｰﾀがかぶっているかどうか]
	xChkIdx = 0
	For xIdx = 0 To cfArrayCount(xMotoData,2) - 1
		If CStr(xMotoData(P_CON_TIME_OUEN,xIdx)) = P_CON_FLG_JIBUSHO Then
		'自店舗・自部署ﾃﾞｰﾀのみ
			xSql = ""
			xSql = xSql & "SELECT DISTINCT "
			xSql = xSql & "       E_人員配置F.社員CD "
			xSql = xSql & "  FROM E_人員配置F "
			xSql = xSql & "  LEFT JOIN M_社員 "
			xSql = xSql & "    ON E_人員配置F.企業CD = M_社員.企業CD "
			xSql = xSql & "   AND E_人員配置F.社員CD = M_社員.社員CD "
			xSql = xSql & " WHERE E_人員配置F.企業CD = " & aplngSelKigyoCd
			xSql = xSql & "   AND E_人員配置F.社員CD IN (" & xShainCode & ")"
			xSql = xSql & "   AND E_人員配置F.年月日 = '" & apstrDate & "'"
			xSql = xSql & "   AND CASE WHEN E_人員配置F.店舗CD = " & aplngSelTenpoCd
			If aplngSelBushoCd <> "NOSELECT" Then
			xSql = xSql & "                 AND E_人員配置F.部署CD = " & aplngSelBushoCd
			Else
			xSql = xSql & "                 AND E_人員配置F.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & apstrDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END "
			End If
			xSql = xSql & "            THEN 0 ELSE 1 END = 1 "
			If xMotoData(P_CON_TIME_START,xIdx) <= xMotoData(P_CON_TIME_END,xIdx) Then
				'元ﾃﾞｰﾀが出勤時間 <= 退勤時間 の場合
				xSql = xSql & "   AND ( ( E_人員配置F.出勤時間 >= '" & xMotoData(P_CON_TIME_START,xIdx) & "'"
				xSql = xSql & "           AND "
				xSql = xSql & "           E_人員配置F.出勤時間 <  '" & xMotoData(P_CON_TIME_END,xIdx) & "' )"
				xSql = xSql & "        OR "
				xSql = xSql & "         ( E_人員配置F.退勤時間 >  '" & xMotoData(P_CON_TIME_START,xIdx) & "'"
				xSql = xSql & "           AND "
				xSql = xSql & "           E_人員配置F.退勤時間 <= '" & xMotoData(P_CON_TIME_END,xIdx) & "' ) ) "
			Else
				'元ﾃﾞｰﾀが出勤時間 > 退勤時間 [日跨ぎ] の場合
				xSql = xSql & "   AND ( ( E_人員配置F.出勤時間 >= '" & xMotoData(P_CON_TIME_START,xIdx) & "'"
				xSql = xSql & "           AND "
				xSql = xSql & "           E_人員配置F.出勤時間 <= '24:00' )"
				xSql = xSql & "        OR "
				xSql = xSql & "         ( E_人員配置F.出勤時間 >= '24:00'"
				xSql = xSql & "           AND "
				xSql = xSql & "           E_人員配置F.出勤時間 <  '" & xMotoData(P_CON_TIME_END,xIdx) & "' )"
				xSql = xSql & "        OR "
				xSql = xSql & "         ( E_人員配置F.退勤時間 >  '" & xMotoData(P_CON_TIME_START,xIdx) & "'"
				xSql = xSql & "           AND "
				xSql = xSql & "           E_人員配置F.退勤時間 <= '24:00' )"
				xSql = xSql & "        OR "
				xSql = xSql & "         ( E_人員配置F.退勤時間 >= '24:00'"
				xSql = xSql & "           AND "
				xSql = xSql & "           E_人員配置F.退勤時間 <= '" & xMotoData(P_CON_TIME_END,xIdx) & "' ) ) "
			End If
			Select Case cfMkArraySearchData(xSql, xCheckCnt, xCheckData, False)
				Case SQL_NG
				'DBｴﾗｰ
					Call csOutputLogTxt(err.number, "afGetShainAdd_ChangeCheckData(shainAddMeisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
					aplngErrorCd = 99
					Exit Function
				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し
			End Select
		
			If xCheckCnt <> 0 Then
				'配列にｾｯﾄ
				ReDim Preserve apstrCheckOuenData(0, xChkIdx + Ubound(xCheckData,2))
				For xIndex = 0 To Ubound(xCheckData,2)
					apstrCheckOuenData(0, xChkIdx) = xCheckData(0, xIndex)
					xChkIdx = xChkIdx + 1
					aplngCheckOuenCnt = aplngCheckOuenCnt + 1
				Next
			End If
		End If
	Next

	'入力ﾁｪｯｸにかかるﾃﾞｰﾀを取得
	'[自店舗ﾃﾞｰﾀが存在するかどうか]
	xSql = ""
	xSql = xSql & "SELECT DISTINCT "
	xSql = xSql & "       E_人員配置F.社員CD "
	xSql = xSql & "  FROM E_人員配置F "
	xSql = xSql & "  LEFT JOIN M_社員 "
	xSql = xSql & "    ON E_人員配置F.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND E_人員配置F.社員CD = M_社員.社員CD "
	xSql = xSql & " WHERE E_人員配置F.企業CD = " & aplngSelKigyoCd
	xSql = xSql & "   AND E_人員配置F.社員CD IN (" & xShainCode & ")"
	xSql = xSql & "   AND E_人員配置F.年月日 = '" & apstrDate & "'"
	xSql = xSql & "   AND CASE WHEN E_人員配置F.店舗CD = " & aplngSelTenpoCd
	If aplngSelBushoCd <> "NOSELECT" Then
	xSql = xSql & "                 AND E_人員配置F.部署CD = " & aplngSelBushoCd
	Else
	xSql = xSql & "                 AND E_人員配置F.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & apstrDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END "
	End If
	xSql = xSql & "            THEN 0 ELSE 1 END = 0 "
	Select Case cfMkArraySearchData(xSql, apstrCheckJiTenCnt, apstrCheckJiTenData, False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetShainAdd_ChangeCheckData(shainAddMeisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			aplngErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
	End Select


	afGetShainAdd_ChangeCheckData = True

End Function
%>

<%
Function afSubWorkUpdate(vKbn)
'************************************************************************
'*  関数名　　: Function afSubWorkUpdate()
'*  機能概要　: ﾜｰｸ更新処理
'*  引数　　　: vKbn(処理判定区分)
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.09.22 勤怠シフト改修三次 by 内田
'************************************************************************
Dim xSql
Dim xCount
Dim xData()
Dim xShiftExistFlg	'ｼﾌﾄﾃﾞｰﾀ存在ﾌﾗｸﾞ
Dim xTaishoDate     '対象日付
Dim xTemp           '0:日～6:土 7:祝祭日
'ﾏｽﾀﾃﾞｰﾀ
Const CON_SHAIN_CD    = 0	'社員CD
Const CON_TENPO_CD    = 1	'店舗CD
Const CON_BUSHO_CD    = 2	'部署CD
Const CON_KINMU_KBN   = 3	'勤務区分
Const CON_WORK_TIME   = 4	'労働時間
Const CON_M_TENPO_CD  = 5	'所属店舗CD
Const CON_M_TENPO_NM  = 6	'所属店舗名称
Const CON_M_BUSHO_CD  = 7	'所属部署CD
Const CON_M_BUSHO_NM  = 8	'所属部署名称
Const CON_SHAIN_KBN   = 9	'社員区分
Const CON_SHAIN_NM    = 10	'氏名
Const CON_BIRTHDAY    = 11	'生年月日ﾌﾗｸﾞ
Const CON_RANK        = 12	'ﾗﾝｸ
Const CON_HYOUKA      = 13	'評価
Const CON_KANRI_1     = 14	'管理区分名称1
Const CON_KANRI_2     = 15	'管理区分名称2
Const CON_KANRI_3     = 16	'管理区分名称3
Const CON_COMMENT     = 17	'ｺﾒﾝﾄ
Const CON_COMMENT_FLG = 18	'ｺﾒﾝﾄﾌﾗｸﾞ
Const CON_PATTERN_NM  = 19	'ｼﾌﾄﾊﾟﾀｰﾝ略称
'TODO18 表示用社員CDを追加
Const CON_HYOJISHAIN_CD    = 20	'表示用社員CD



On Error Resume Next

	afSubWorkUpdate = False

    If vKbn = P_CON_ADD_SHIFT or vKbn = P_CON_ADD_MOTO Then
        'ｼﾌﾄ作成時or複写元
        xTaishoDate = apstrDate
    Else
        '複写先or表示用
        xTaishoDate = apstrDateCopyTo
    End If

	'◆◆曜日・祝日を取得◆◆
	xSql = "SELECT 年月日 FROM M_祝祭日 "
	xSql = xSql & " WHERE 年月日 = '" & xTaishoDate & "'"
	Select Case cfGetSearchData(xSql,xTemp,False)
		Case SQL_SUCCESS
			xTemp = 7
		Case SQL_DATA_NONE
			xTemp = Weekday(xTaishoDate) - 1
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSubWorkUpdate(shainAddMeisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
	End Select

	'◆◆ﾏｽﾀﾃﾞｰﾀ取得◆◆
	xSql = " SELECT M_社員.社員CD "
	xSql = xSql & "," & aplngSelTenpoCd & " AS 店舗CD "
	If aplngSelBushoCd <> "NOSELECT" Then
		xSql = xSql & "," & aplngSelBushoCd & " AS 部署CD "
	Else
		xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END AS 部署CD "
	End If
	xSql = xSql & ",NULL AS 勤務区分 "
	xSql = xSql & ",NULL AS 労時間 "
	xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 所属店舗CD "
	xSql = xSql & ",M_店舗.店舗名称 "
	xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 所属部署CD "
	xSql = xSql & ",M_部署.部署名称 "
	xSql = xSql & ",M_社員.社員区分 "
	xSql = xSql & ",M_社員.氏名 "
	xSql = xSql & ",CASE WHEN M_社員.生年月日 = '9999/99/99' THEN 0 "
	xSql = xSql & "      ELSE CASE WHEN CONVERT(VARCHAR,DATEADD(year,18,M_社員.生年月日),111) <= '" & xTaishoDate & "' THEN 2 "
	xSql = xSql & "                ELSE 1 "
	xSql = xSql & "           END"
	xSql = xSql & " END AS 生年月日ﾌﾗｸﾞ "
	xSql = xSql & ",M_社員.ｼﾌﾄ用ﾗﾝｸ "
	xSql = xSql & ",M_社員.評価 "
	xSql = xSql & ",ISNULL(WK_管理区分_1.管理区分名称,'') AS 管理区分名称1 "
	xSql = xSql & ",ISNULL(WK_管理区分_2.管理区分名称,'') AS 管理区分名称2 "
	xSql = xSql & ",ISNULL(WK_管理区分_3.管理区分名称,'') AS 管理区分名称3 "
	xSql = xSql & ",ISNULL(E_ｼﾌﾄ申請F.理由,'') AS 理由 "
	xSql = xSql & ",CASE WHEN ISNULL(E_ｼﾌﾄ申請F.理由,'') <> '' OR E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD IS NOT NULL THEN 1"
	xSql = xSql & "      ELSE 0 END AS ｺﾒﾝﾄﾌﾗｸﾞ "
	xSql = xSql & ",CASE WHEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD IS NULL "
	xSql = xSql & "     THEN '' "
	xSql = xSql & "     ELSE "
	xSql = xSql & "         CASE WHEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp & " <> 0 "
	xSql = xSql & "         THEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 "
	xSql = xSql & "         ELSE '' "
	xSql = xSql & "         END "
	xSql = xSql & "     END AS ﾊﾟﾀｰﾝ略称 "
    'TODO18 表示用社員CDを追加
    xSql = xSql & ",M_社員.表示用社員CD "
	xSql = xSql & "  FROM M_社員 "
	'JOIN(M_店舗)
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON M_店舗.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD = CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	'JOIN(M_部署)
	xSql = xSql & "  LEFT JOIN M_部署 "
	xSql = xSql & "    ON M_部署.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND M_部署.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END "
	'JOIN(M_管理区分)
	xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_1 "
	xSql = xSql & "    ON WK_管理区分_1.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND WK_管理区分_1.管理区分CD = M_社員.管理区分 "
	'JOIN(M_管理区分)
	xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_2 "
	xSql = xSql & "    ON WK_管理区分_2.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND WK_管理区分_2.管理区分CD = M_社員.管理区分2 "
	'JOIN(M_管理区分)
	xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_3 "
	xSql = xSql & "    ON WK_管理区分_3.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND WK_管理区分_3.管理区分CD = M_社員.管理区分3 "
	'JOIN(E_ｼﾌﾄ申請F)
	xSql = xSql & "  LEFT JOIN (SELECT 企業CD,社員CD,年月日,MAX(理由) AS 理由 "
	xSql = xSql & "               FROM E_ｼﾌﾄ申請F "
	xSql = xSql & "              GROUP BY 企業CD,社員CD,年月日 "
	xSql = xSql & "            ) E_ｼﾌﾄ申請F "
	xSql = xSql & "    ON E_ｼﾌﾄ申請F.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND E_ｼﾌﾄ申請F.社員CD = M_社員.社員CD "
	xSql = xSql & "   AND E_ｼﾌﾄ申請F.年月日 = '" & xTaishoDate & "'"
	'JOIN(E_ｼﾌﾄ申請ｺﾒﾝﾄF)
	xSql = xSql & "  LEFT JOIN (SELECT 企業CD, 社員CD "
	xSql = xSql & "               FROM E_ｼﾌﾄ申請ｺﾒﾝﾄF "
	xSql = xSql & "              WHERE 指定範囲開始日 <= '" & xTaishoDate & "'"
	xSql = xSql & "                AND 指定範囲終了日 >= '" & xTaishoDate & "'"
	xSql = xSql & "              GROUP BY 企業CD, 社員CD "
	xSql = xSql & "            )E_ｼﾌﾄ申請ｺﾒﾝﾄF  "
	xSql = xSql & "    ON E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND E_ｼﾌﾄ申請ｺﾒﾝﾄF.社員CD = M_社員.社員CD "
	'JOIN(M_ｼﾌﾄﾊﾟﾀｰﾝ)
	xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ "
	xSql = xSql & "    ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_社員.企業CD"
	xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xTemp
    xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 0 "
	'WHERE
	xSql = xSql & " WHERE M_社員.企業CD = " & aplngSelKigyoCd
	xSql = xSql & "   AND M_社員.社員CD = " & aplngNaibuSyainCd
	Select Case cfMkArraySearchData(xSql, xCount, xData, False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afSubWorkUpdate(shainAddMeisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			aplngErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			aplngErrorCd = 99
			Exit Function
	End Select

	'◆◆ｼﾌﾄﾃﾞｰﾀ(E_人員配置F)に存在するかﾁｪｯｸ◆◆
	Select Case afSearchShiftDataExist(aplngSelKigyoCd, aplngSelTenpoCd, aplngSelBushoCd, xData(CON_SHAIN_CD,0), xTaishoDate, vKbn)
		Case SQL_NG
		'DBｴﾗｰ
			aplngErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			xShiftExistFlg = False
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
			xShiftExistFlg = True
	End Select

	'◆◆ﾜｰｸ登録処理(E_人員配置に存在するデータで更新)◆◆
	'Insert文作成
	xSql = "INSERT INTO WE_ｼﾌﾄﾃﾞｰﾀ更新F( "
	xSql = xSql & "  SESSIONID "
	xSql = xSql & " ,作成日時 "
	xSql = xSql & " ,サーバー名 "
	xSql = xSql & " ,企業CD "
	xSql = xSql & " ,社員CD "
	xSql = xSql & " ,年月日 "
	xSql = xSql & " ,店舗CD "
	xSql = xSql & " ,部署CD "
	xSql = xSql & " ,勤務区分 "
	xSql = xSql & " ,出勤時間 "
	xSql = xSql & " ,退勤時間 "
	xSql = xSql & " ,労働時間 "
	xSql = xSql & " ,人件費 "
	xSql = xSql & " ,所属店舗CD "
	xSql = xSql & " ,所属店舗名称 "
	xSql = xSql & " ,所属部署CD "
	xSql = xSql & " ,所属部署名称 "
	xSql = xSql & " ,社員区分 "
	xSql = xSql & " ,氏名 "
	xSql = xSql & " ,生年月日ﾌﾗｸﾞ "
	xSql = xSql & " ,ﾗﾝｸ "
	xSql = xSql & " ,評価 "
	xSql = xSql & " ,管理区分名称1 "
	xSql = xSql & " ,管理区分名称2 "
	xSql = xSql & " ,管理区分名称3 "
	xSql = xSql & " ,ｺﾒﾝﾄ "
	xSql = xSql & " ,ｺﾒﾝﾄﾌﾗｸﾞ "
	xSql = xSql & " ,ｼﾌﾄ順 "
	xSql = xSql & " ,時間指定ﾌﾗｸﾞ "
	xSql = xSql & " ,労働時間ﾌﾗｸﾞ "
	xSql = xSql & " ,休憩時間ﾌﾗｸﾞ "
	xSql = xSql & " ,社員追加順 "
	xSql = xSql & " ,表示順 "
	xSql = xSql & " ,ｼﾌﾄﾊﾟﾀｰﾝ略称 "
	xSql = xSql & " ,ｼﾌﾄﾊﾟﾀｰﾝCD "
	If vKbn = P_CON_ADD_DISP or vKbn = P_CON_ADD_SAKI Then
	    '表示用or複写先
	    xSql = xSql & " ,複写元年月日 "
	    xSql = xSql & " ,複写ﾌﾗｸﾞ "
	End If
	xSql = xSql & " ,対象ﾌﾗｸﾞ "
    'TODO18 表示用社員CDを追加
    xSql = xSql & " ,表示用社員CD) "
	If xShiftExistFlg = True Then
		xSql = xSql & " SELECT "
		xSql = xSql & "'"  & apstrSessionID & "' AS SESSIONID "
		xSql = xSql & ",'" & apstrCreateDate & "' AS 作成日時 "
		xSql = xSql & ",'" & cfGetServerName() & "' AS サーバー名 "
		xSql = xSql & ","  & aplngSelKigyoCd & " AS 企業CD "
		xSql = xSql & ",ISNULL(E_人員配置F.社員CD," & xData(CON_SHAIN_CD,0) & ") AS 社員CD "
		xSql = xSql & ",'" & xTaishoDate & "' AS 年月日 "
		xSql = xSql & ",ISNULL(E_人員配置F.店舗CD," & xData(CON_TENPO_CD,0) & ") AS 店舗CD "
		xSql = xSql & ",ISNULL(E_人員配置F.部署CD," & xData(CON_BUSHO_CD,0) & ") AS 部署CD "
		xSql = xSql & ",E_人員配置F.勤務区分 "
		xSql = xSql & ",ISNULL(E_人員配置F.出勤時間,'') AS 出勤時間 "
		xSql = xSql & ",ISNULL(E_人員配置F.退勤時間,'') AS 退勤時間 "
		xSql = xSql & ",E_人員配置F.労働時間"
		xSql = xSql & ",E_人員配置F.人件費"
		xSql = xSql & ","  & xData(CON_M_TENPO_CD,0) & " AS 所属店舗CD "
		xSql = xSql & ",'" & xData(CON_M_TENPO_NM,0) & "' AS 所属店舗名称 "
		xSql = xSql & ","  & xData(CON_M_BUSHO_CD,0) & " AS 所属部署CD "
		xSql = xSql & ",'" & xData(CON_M_BUSHO_NM,0) & "' AS 所属部署名称 "
		xSql = xSql & ","  & xData(CON_SHAIN_KBN,0) & " AS 社員区分 "
		xSql = xSql & ",'" & xData(CON_SHAIN_NM,0) & "' AS 氏名 "
		xSql = xSql & ","  & xData(CON_BIRTHDAY,0) & " AS 生年月日ﾌﾗｸﾞ "
		xSql = xSql & ","  & xData(CON_RANK,0) & " AS ﾗﾝｸ "
		xSql = xSql & ",'" & xData(CON_HYOUKA,0) & "' AS 評価 "
		xSql = xSql & ",'" & xData(CON_KANRI_1,0) & "' AS 管理区分名称1 "
		xSql = xSql & ",'" & xData(CON_KANRI_2,0) & "' AS 管理区分名称2 "
		xSql = xSql & ",'" & xData(CON_KANRI_3,0) & "' AS 管理区分名称3 "
		xSql = xSql & ",'" & xData(CON_COMMENT,0) & "' AS ｺﾒﾝﾄ "
		xSql = xSql & ","  & xData(CON_COMMENT_FLG,0) & " AS ｺﾒﾝﾄﾌﾗｸﾞ "
		xSql = xSql & ",ROW_NUMBER() OVER (PARTITION BY E_人員配置F.企業CD,E_人員配置F.社員CD,E_人員配置F.年月日"
		xSql = xSql & "                    ORDER BY E_人員配置F.企業CD,E_人員配置F.社員CD,E_人員配置F.年月日,E_人員配置F.出勤時間) AS ｼﾌﾄ順 "
		xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ "
		xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ "
		xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ "
		xSql = xSql & ",MAX(社員追加順)+1 AS 社員追加順 "
		xSql = xSql & ",0 AS 表示順 "
		xSql = xSql & ",'" & xData(CON_PATTERN_NM,0) & "' AS ｼﾌﾄﾊﾟﾀｰﾝ略称 "

        xSql = xSql & ",CASE WHEN " & xData(CON_M_TENPO_CD,0) & " = '" & aplngSelTenpoCd & "' "
        If aplngSelBushoCd <> "NOSELECT" Then
	        xSql = xSql & "       AND " & xData(CON_M_BUSHO_CD,0) & " = '" & aplngSelBushoCd & "' "
        End If
        xSql = xSql & "    THEN CASE WHEN ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.ﾊﾟﾀｰﾝCD IS NULL THEN 0 ELSE ISNULL(E_勤怠F.ｼﾌﾄﾊﾟﾀｰﾝCD, 0) END "
        xSql = xSql & "    ELSE CASE WHEN ｼﾌﾄﾊﾟﾀｰﾝ_応援.ﾊﾟﾀｰﾝCD IS NULL THEN 0 ELSE ISNULL(E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD, 0) END END AS ｼﾌﾄﾊﾟﾀｰﾝCD "

	    If vKbn = P_CON_ADD_DISP or vKbn = P_CON_ADD_SAKI Then
	        '表示用or複写先
		    xSql = xSql & ",'" & apstrDate & "' AS 複写先年月日 "
	        xSql = xSql & ",1 AS 複写ﾌﾗｸﾞ "
	    End If
		xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ "
        'TODO18 表示用社員CDを追加
        xSql = xSql & ","  & xData(CON_HYOJISHAIN_CD,0) & " AS 表示用社員CD "
		xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
		xSql = xSql & " INNER JOIN E_人員配置F "
		xSql = xSql & "    ON E_人員配置F.企業CD = " & aplngSelKigyoCd
		xSql = xSql & "   AND E_人員配置F.社員CD = " & xData(CON_SHAIN_CD,0)
		xSql = xSql & "   AND E_人員配置F.年月日 = '" & xTaishoDate & "'"
	    xSql = xSql & "  LEFT JOIN E_勤怠F "
	    xSql = xSql & "    ON E_勤怠F.企業CD = E_人員配置F.企業CD"
	    xSql = xSql & "   AND E_勤怠F.社員CD = E_人員配置F.社員CD"
	    xSql = xSql & "   AND E_勤怠F.年月日 = E_人員配置F.年月日"
	    xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ AS ｼﾌﾄﾊﾟﾀｰﾝ_勤怠"
	    xSql = xSql & "    ON ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.企業CD =E_勤怠F.企業CD"
	    xSql = xSql & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.ﾊﾟﾀｰﾝCD = E_勤怠F.ｼﾌﾄﾊﾟﾀｰﾝCD"
	    xSql = xSql & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.表示制御区分 = 0"
	    If vKbn = P_CON_ADD_MOTO Then
	        xSql = xSql & " INNER JOIN M_社員 "
	        xSql = xSql & "    ON E_人員配置F.企業CD = M_社員.企業CD "
	        xSql = xSql & "   AND E_人員配置F.社員CD = M_社員.社員CD "
	        If aplngSelBushoCd <> "NOSELECT" Then
	            xSql = xSql & "   AND E_人員配置F.部署CD = " & aplngSelBushoCd
	        Else
	            xSql = xSql & "   AND E_人員配置F.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END "
	        End If
	        xSql = xSql & "   AND E_人員配置F.店舗CD = " & aplngSelTenpoCd
	    End If
        xSql = xSql & "  LEFT JOIN (SELECT E_応援F.企業CD, E_応援F.社員CD, E_応援F.年月日, E_応援F.店舗CD, E_応援F.部署CD, E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD "
        xSql = xSql & "               FROM E_応援F "
        xSql = xSql & "               LEFT JOIN M_社員 "
        xSql = xSql & "                 ON E_応援F.企業CD = M_社員.企業CD "
        xSql = xSql & "                AND E_応援F.社員CD = M_社員.社員CD "
        xSql = xSql & "              WHERE E_応援F.企業CD = " & aplngSelKigyoCd
        xSql = xSql & "                AND E_応援F.社員CD = " & xData(CON_SHAIN_CD,0)
        xSql = xSql & "                AND E_応援F.年月日 = '" & xTaishoDate & "'"
        xSql = xSql & "                AND E_応援F.店舗CD = " & aplngSelTenpoCd
        If aplngSelBushoCd <> "NOSELECT" Then
            xSql = xSql & "                AND E_応援F.部署CD = " & aplngSelBushoCd
        Else
            xSql = xSql & "                AND E_応援F.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END"
        End If
        xSql = xSql & "              GROUP BY E_応援F.企業CD, E_応援F.社員CD, E_応援F.年月日, E_応援F.店舗CD, E_応援F.部署CD, E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD "
        xSql = xSql & "             ) E_応援F "
        xSql = xSql & "    ON E_応援F.企業CD = E_人員配置F.企業CD"
        xSql = xSql & "   AND E_応援F.社員CD = E_人員配置F.社員CD"
        xSql = xSql & "   AND E_応援F.年月日 = E_人員配置F.年月日"
        xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ AS ｼﾌﾄﾊﾟﾀｰﾝ_応援"
        xSql = xSql & "    ON ｼﾌﾄﾊﾟﾀｰﾝ_応援.企業CD =E_応援F.企業CD"
        xSql = xSql & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_応援.ﾊﾟﾀｰﾝCD = E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD"
        xSql = xSql & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_応援.表示制御区分 = 0"
		xSql = xSql & " WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
	    If vKbn = P_CON_ADD_MOTO Then
    		xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.複写ﾌﾗｸﾞ = 0"
    	ElseIf vKbn = P_CON_ADD_SAKI Then
		    xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.複写ﾌﾗｸﾞ = 1"
		End If
		xSql = xSql & " GROUP BY E_人員配置F.企業CD"
		xSql = xSql & "        , E_人員配置F.社員CD"
		xSql = xSql & "        , E_人員配置F.年月日"
		xSql = xSql & "        , E_人員配置F.店舗CD"
		xSql = xSql & "        , E_人員配置F.部署CD"
		xSql = xSql & "        , E_人員配置F.勤務区分"
		xSql = xSql & "        , E_人員配置F.出勤時間"
		xSql = xSql & "        , E_人員配置F.退勤時間"
		xSql = xSql & "        , E_人員配置F.労働時間"
		xSql = xSql & "        , E_人員配置F.人件費"
		xSql = xSql & "        , E_勤怠F.ｼﾌﾄﾊﾟﾀｰﾝCD"
		xSql = xSql & "        , ｼﾌﾄﾊﾟﾀｰﾝ_勤怠.ﾊﾟﾀｰﾝCD"
        xSql = xSql & "        , E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD"
        xSql = xSql & "        , ｼﾌﾄﾊﾟﾀｰﾝ_応援.ﾊﾟﾀｰﾝCD"
	Else
		xSql = xSql & " SELECT "
		xSql = xSql & "'"  & apstrSessionID & "' AS SESSIONID "
		xSql = xSql & ",'" & apstrCreateDate & "' AS 作成日時 "
		xSql = xSql & ",'" & cfGetServerName() & "' AS サーバー名 "
		xSql = xSql & ","  & aplngSelKigyoCd & " AS 企業CD "
		xSql = xSql & ","  & xData(CON_SHAIN_CD,0) & " AS 社員CD "
		xSql = xSql & ",'" & xTaishoDate & "' AS 年月日 "
		xSql = xSql & ","  & xData(CON_TENPO_CD,0) & " AS 店舗CD "
		xSql = xSql & ","  & xData(CON_BUSHO_CD,0) & " AS 部署CD "
		xSql = xSql & ",2 AS 勤務区分 "
		xSql = xSql & ",'' AS 出勤時間 "
		xSql = xSql & ",'' AS 退勤時間 "
		xSql = xSql & ",0 AS 労働時間 "
		xSql = xSql & ",0 AS 人件費 "
		xSql = xSql & ","  & xData(CON_M_TENPO_CD,0) & " AS 所属店舗CD "
		xSql = xSql & ",'" & xData(CON_M_TENPO_NM,0) & "' AS 所属店舗名称 "
		xSql = xSql & ","  & xData(CON_M_BUSHO_CD,0) & " AS 所属部署CD "
		xSql = xSql & ",'" & xData(CON_M_BUSHO_NM,0) & "' AS 所属部署名称 "
		xSql = xSql & ","  & xData(CON_SHAIN_KBN,0) & " AS 社員区分 "
		xSql = xSql & ",'" & xData(CON_SHAIN_NM,0) & "' AS 氏名 "
		xSql = xSql & ","  & xData(CON_BIRTHDAY,0) & " AS 生年月日ﾌﾗｸﾞ "
		xSql = xSql & ","  & xData(CON_RANK,0) & " AS ﾗﾝｸ "
		xSql = xSql & ",'" & xData(CON_HYOUKA,0) & "' AS 評価 "
		xSql = xSql & ",'" & xData(CON_KANRI_1,0) & "' AS 管理区分名称1 "
		xSql = xSql & ",'" & xData(CON_KANRI_2,0) & "' AS 管理区分名称2 "
		xSql = xSql & ",'" & xData(CON_KANRI_3,0) & "' AS 管理区分名称3 "
		xSql = xSql & ",'" & xData(CON_COMMENT,0) & "' AS ｺﾒﾝﾄ "
		xSql = xSql & ","  & xData(CON_COMMENT_FLG,0) & " AS ｺﾒﾝﾄﾌﾗｸﾞ "
		xSql = xSql & ",0 AS ｼﾌﾄ順 "
		xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ "
		xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ "
		xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ "
		xSql = xSql & ",MAX(社員追加順)+1 AS 社員追加順 "
		xSql = xSql & ",1 AS 表示順 "
	    xSql = xSql & ",'' AS ｼﾌﾄﾊﾟﾀｰﾝ略称 "
	    xSql = xSql & ",0 AS ｼﾌﾄﾊﾟﾀｰﾝCD "
	    If vKbn = P_CON_ADD_DISP or vKbn = P_CON_ADD_SAKI Then
	        '表示用or複写先
		    xSql = xSql & ",'" & apstrDate & "' AS 複写先年月日 "
	        xSql = xSql & ",1 AS 複写ﾌﾗｸﾞ "
	    End If
		xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ "
        'TODO18 表示用社員CDを追加
        xSql = xSql & ","  & xData(CON_HYOJISHAIN_CD,0) & " AS 表示用社員CD "
		xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "   AND サーバー名 = '" & cfGetServerName() & "'"
	    If vKbn = P_CON_ADD_MOTO Then
    		xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.複写ﾌﾗｸﾞ = 0"
    	ElseIf vKbn = P_CON_ADD_SAKI Then
		    xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.複写ﾌﾗｸﾞ = 1"
		End If
        
	End If
	
	If vKbn = P_CON_ADD_MOTO or vKbn = P_CON_ADD_SAKI Then
	    '複写元or複写先
	    xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
	End If
	
	'SQL実行
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afSubWorkUpdate(shainAddMeisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		aplngErrorCd = 99
		Exit Function
	End If

	afSubWorkUpdate = True

End Function
%>

<%
Sub asMakeHtml_ShainMeisai()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_ShainMeisai()
'*  機能概要　: 社員追加・入替画面の検索結果画面作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xIdx
Dim xNextClass
Dim xBackClass
Dim xPageNum
Dim xPageMax
Dim xShainClass

	'ページ判定処理
	Select Case apintShainResult
		Case BUTTON_NONE
		'ボタン無し
			xBackClass = "noVisible"
			xNextClass = "noVisible"

		Case BUTTON_BACK
		'「前のデータ」表示
			xBackClass = ""
			xNextClass = "noVisible"

		Case BUTTON_NEXT
		'「次のデータ」表示
			xBackClass = "noVisible"
			xNextClass = ""

		Case BUTTON_BOTH
		'「前のデータ」・「次のデータ」表示
			xBackClass = ""
			xNextClass = ""

	End Select
	
	'SelectBoxのページ数取得
	xPageNum = aplngRcdNum / CLng(apintSelKensu) + 1
	xPageMax = ( aplntShainCnt + CLng(apintSelKensu) - 1) \ CLng(apintSelKensu)
%>

<%'●●次へ前へ●●%>
	<br>
<%	If CStr(apintShainResult) <> CStr(BUTTON_NONE) Then%>
	<table align="center" width="100%">
	<tr>
		<td align="center" width="50%">
			<img src="<%= G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgSearchShainPrev" alt="前のデータ" class="img_button <%= xBackClass %>" />
		</td>
		<td align="center" width="50%">
			<img src="<%= G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgSearchShainNext" alt="次のデータ" class="img_button <%= xNextClass %>" />
		</td>
	<tr>
	<table>
<%	End If%>

<%'●●社員情報明細●●%>
	<table class="tbl_border" width="100%">
	<tr>
		<td class="cell_header cell_center" colspan="2">
			件数：<strong><%= aplntShainCnt%></strong>件（
			<select id="selSearchShainPage" style="width: 45px">
<%			For xIdx = 1 To xPageMax %>
				<option value="<%= xIdx %>" <%If xIdx = xPageNum Then Response.Write "selected" %>><%= xIdx %></option>
<%			Next %>
			</select>
			 / <%= xPageMax %>ページ）
		</td>
	</tr>
	<tr>
		<td class="cell_header" width="20%">コード</td>
		<td class="cell_header" width="*">名称</td>
	</tr>
<%	For xIdx = 0 To UBound(apstrShainData, 2)
		xShainClass = "cell_field"
		If CStr(apstrShainData(2,xIdx)) = "1" Then
			xShainClass = "cell_ouen"
		End If%>
	<tr>
		<td class="<%= xShainClass %> cell_right">
			<a href="javascript:void(0);" onclick="asClickShainCodeName('<%= aplngShainCode %>',<%= apstrShainData(3,xIdx) %>);">
			<%= apstrShainData(3,xIdx) %>
			</a>
		</td>
		<td class="<%= xShainClass %> cell_left">
			<a href="javascript:void(0);" onclick="asClickShainCodeName('<%= aplngShainCode %>',<%= apstrShainData(3,xIdx) %>);">
			<%= apstrShainData(1,xIdx) %>
			</a>
		</td>
	</tr>
<%	Next%>
	</table>
	<br>

<form name="frmShainAddMeisai">
	<%'検索用hiddeen項目%>
	<input type="hidden" name="hidRcdNumber" value="<%= aplngRcdNum %>">
	<input type="hidden" name="hidSelKenssu" value="<%= apintSelKensu %>">

<%'※※入替チェックはしないため、コメントアウト※※%>
<!--
<%'	If aplngCheckOuenCnt <> 0 Then
'	'応援ﾃﾞｰﾀかぶり
'		For xIdx = 0 To Ubound(apstrCheckOuenData,2)%>
			<input type="hidden" name="hidOuenCheckCd" value="<%'= apstrCheckOuenData(0,xIdx) %>">
<%'		Next
'	End If
'	If apstrCheckJiTenCnt <> 0 Then
'	'自店舗ﾃﾞｰﾀ存在
'		For xIdx = 0 To Ubound(apstrCheckJiTenData,2)%>
			<input type="hidden" name="hidJiTenpoCheckCd" value="<%'= apstrCheckJiTenData(0,xIdx) %>">
<%'		Next
'	End If%>
-->
</form>

<%
End Sub
%>

<%
Sub asMakeHtml_ShainAddError(vErrCd)
'************************************************************************
'*  関数名　　: Sub asMakeHtml_ShainAddError() 
'*  機能概要　: エラー画面表示
'*  引数　　　: vErrCd :情報CD
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xErrorMessage

	Select Case Cstr(vErrCd)
		'●社員レイヤー●
		Case "21"
		'「検索データはありませんでした。」
			xErrorMessage = MSG_INF007

		'●共通エラー●
		Case "99"
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xErrorMessage = MSG_ERR001
	
	End Select
%>

<table id="idShainAddErrTable" border="0" cellspacing="0" cellpadding="0" align="center" height="50px" width="95%">
	<tr valign="center">
		<td nowrap align="center">
			<span style="color: red; font-weight: bold;"><%= xErrorMessage %></span>
		</td>
	</tr>
</table>

<script Language="JavaScript">
<!--

//読込処理
$(function () {

	//検索部表示
	$('.tr_hidden').show();
	$('#imgSubReturn').hide();
	$('#divSubKensakuTitle').attr('style','float:left;');

})

//-->
</script>

<%
End Sub
%>
