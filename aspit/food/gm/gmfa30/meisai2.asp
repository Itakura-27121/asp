<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 使用食材一括(未使用)登録画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2004/08/27 Ver 001 版数を001とする  by toho大森
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function afUpdateMsg()
{
	if (confirm("一括未使用登録を実行しますが、よろしいですか？")==false){	
		return false;
	}else{
	    frmMeisai.btnAllEntry.setAttribute("disabled", true);
	    frmMeisai.button1.setAttribute("disabled", true);
		frmMeisai.hidPhase.value=99;
		frmMeisai.submit();		
	}
}
-->
</script>
</head>

<%
Dim agvalTblData()		'検索結果データ
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agstrKensakuNm		'検索条件名称
Dim agintPhase			'フェイズ（0:検索,1:改ページ,2:選択分 3:未選択分 9:全件 99:更新）
Dim agintKensakuHoko	'検索方向
Dim agintDispCnt		'実表示件数
Dim agintFlg			'初期検索ﾌﾗｸﾞ
	
Dim agintHyojiKensu		'表示件数
Dim agintJyouken		'検索条件
Dim aglngTenpoCd		'店舗CD OR 業態CD
Dim agintDaibunrui		'大分類CD
Dim agintShokuzaiCD_F	'食材CD：開始 → 追加
Dim agintShokuzaiCD_T	'食材CD：終了 → 追加
Dim agintShokuzaiNM		'食材名 → 追加
Dim agstrTaisyoDate		'対象日付
	
Dim aglngKigyoCd		'企業CD
Dim agstrSysDate		'システム日付
Dim agstrSessionID		'セッションID
Dim agstrUserId			'ﾕｰｻﾞｰID

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if
	
Sub asMain()
'************************************************************************
'*  関数名　　: asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/08/27 Ver 001 版数を001とする  by toho大森
'************************************************************************

	if cint(Request("Taisyo_Year"))=0 then
		agstrTaisyoDate = ""
	else
		agstrTaisyoDate = Request("Taisyo_Year") & "/" & right("00" & cstr(request("Taisyo_Month")),2) & "/" & right("00" & cstr(request("Taisyo_Day")),2) 
	end if

	agintJyouken = Request("rdoJyoken")						'検索条件
	aglngTenpoCd = Request("selTenpoList")					'店舗or業態
	agintHyojiKensu = Request("selKensu")					'表示件数
	agintDaibunrui  = Request("selDaibunrui")				'大分類コード	
	agintShokuzaiCD_F  = trim(Request("txtShokuzaiCD_F"))	'食材CD：開始 		 
	agintShokuzaiCD_T  = trim(Request("txtShokuzaiCD_T"))	'食材CD：終了	 
	agintShokuzaiNM  = trim(Request("txtShokuzaiNM"))		'食材名： → 追加

	agintKensakuHoko = Request("hidKensakuHoukou")			'検索方向
	agintPhase		= Request("hidPhase")					'フェイズ(0:検索 1:選択のみ表示 2:選択分 3:全件 4：未選択のみ 5：未選択)
	agintRcdNum		= cint(Request("hidRcdNumber"))

	agstrUserId  = Session("LogonID")						'ﾕｰｻﾞｰID
	aglngKigyoCd = Session("Wk_ComCD")						'企業コード
	agstrSessionID	= Session.SessionID						'セッションID
	agstrSysDate	= Request("hidSysDate")					'作成日付

	if agstrSysDate="" then
		agstrSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	end if
	
	agintFlg="0"
	Select case cstr(agintPhase)
	case "0" '初期表示
		agintFlg="1"
		agintPhase="1"
		if not (afGetData()) then exit sub
		exit sub
	case "99","98" '更新
		if not (afUpdate()) then exit sub
		call asDisplayMsg(100-cint(agintPhase))
		exit sub
	end select
	
	if not (afGetData()) then exit sub
	
end sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData()
'*  版数　　　: 001
'*  機能概要　: VM企業(業態or店舗)食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/08/27 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql		'SQL

	if agintJyouken="0" then	'業態
'        xSql = "SELECT M.業態CD,M.業態名称, "
'        xSql = xSql & "(SELECT COUNT(*) AS 使用食材件数 FROM VM_企業業態食材 "
'        xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = M.業態CD "
'        xSql = xSql & " AND 取扱終了日 >= '" & Format(Now, "yyyy/mm/dd") & "'), "
'        xSql = xSql & "(SELECT COUNT(*) AS 未設定食材件数 FROM VM_企業業態食材 "
'        xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = M.業態CD "
'        xSql = xSql & " AND 取扱終了日 >= '" & Format(Now, "yyyy/mm/dd") & "' "
'        xSql = xSql & " AND 企業食材CD NOT IN( "
'        xSql = xSql & "   SELECT 食材CD FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
'        xSql = xSql & "   WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = M.業態CD "
'        xSql = xSql & "   GROUP BY 食材CD "
'        xSql = xSql & "   UNION "
'        xSql = xSql & "   SELECT 食材CD FROM M_ｵｰﾀﾞﾌﾞｯｸ "
'        xSql = xSql & "     LEFT JOIN M_店舗 "
'        xSql = xSql & "     ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD "
'        xSql = xSql & "     AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_店舗.店舗CD "
'        xSql = xSql & "   WHERE M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & aglngKigyoCd & " AND M_店舗.業態CD = M.業態CD "
'        xSql = xSql & "   GROUP BY 食材CD)) "
'        xSql = xSql & "FROM M_業態 AS M "
'        xSql = xSql & "LEFT JOIN VM_企業業態食材 AS VM "
'        xSql = xSql & "ON  M.企業CD=VM.企業CD AND M.業態CD=VM.業態CD "
'        xSql = xSql & "WHERE M.企業CD = " & aglngKigyoCd & " "
'        xSql = xSql & "AND 取扱終了日 >= '" & Format(Now, "yyyy/mm/dd") & "' "
'        xSql = xSql & "GROUP BY M.業態CD,M.業態名称 "
'        xSql = xSql & "ORDER BY M.業態CD "

		xSql = "SELECT M.業態CD,M.業態名称, COUNT(VM.企業食材CD) AS 使用食材件数, "
		xSql = xSql & "SUM(CASE WHEN OB.食材CD IS NULL AND VM.企業食材CD IS NOT NULL "
		xSql = xSql & "         THEN 1 ELSE 0 END) AS 未設定食材件数 "
		xSql = xSql & "FROM M_業態 AS M "
		xSql = xSql & "LEFT JOIN ( "
		xSql = xSql & "  SELECT 企業食材CD,企業CD,業態CD  FROM VM_企業業態食材 "
		xSql = xSql & "  WHERE 企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "  AND 取扱終了日 >= '" & Format(Now, "yyyy/mm/dd") & "') VM "
		xSql = xSql & "ON  M.企業CD=VM.企業CD "
		xSql = xSql & "AND M.業態CD=VM.業態CD "
		xSql = xSql & "LEFT JOIN ( "
		xSql = xSql & "  SELECT 食材CD,業態CD,企業CD FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WHERE 企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "  UNION "
		xSql = xSql & "  SELECT 食材CD,業態CD,M_ｵｰﾀﾞﾌﾞｯｸ.企業CD FROM M_ｵｰﾀﾞﾌﾞｯｸ,M_店舗 "
		xSql = xSql & "  WHERE M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "  AND M_ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_店舗.企業CD "
		xSql = xSql & "  AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD=M_店舗.店舗CD) OB "
		xSql = xSql & "ON  M.企業CD=OB.企業CD "
		xSql = xSql & "AND M.業態CD=OB.業態CD "
		xSql = xSql & "AND VM.企業食材CD=OB.食材CD "
		xSql = xSql & "WHERE M.企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "GROUP BY M.業態CD,M.業態名称 "
		xSql = xSql & "ORDER BY M.業態CD "

	else						'店舗
'        xSql = "SELECT M.店舗CD,M.店舗名称, "
'        xSql = xSql & "(SELECT COUNT(*) AS 使用食材件数 FROM VM_企業店舗食材 "
'        xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = M.店舗CD "
'        xSql = xSql & " AND 取扱終了日 >= '" & Format(Now, "yyyy/mm/dd") & "'), "
'        xSql = xSql & "(SELECT COUNT(*) AS 未設定食材件数 FROM VM_企業店舗食材 "
'        xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = M.店舗CD "
'        xSql = xSql & " AND 取扱終了日 >= '" & Format(Now, "yyyy/mm/dd") & "' "
'        xSql = xSql & " AND 企業食材CD NOT IN( "
'        xSql = xSql & "   SELECT 食材CD FROM M_ｵｰﾀﾞﾌﾞｯｸ "
'        xSql = xSql & "   WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = M.店舗CD "
'        xSql = xSql & "   GROUP BY 食材CD "
'        xSql = xSql & "   UNION "
'        xSql = xSql & "   SELECT 食材CD FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
'        xSql = xSql & "     LEFT JOIN M_店舗 "
'        xSql = xSql & "     ON  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD "
'        xSql = xSql & "     AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_店舗.業態CD "
'        xSql = xSql & "   WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & aglngKigyoCd & " AND M_店舗.店舗CD = M.店舗CD "
'        xSql = xSql & "   GROUP BY 食材CD)) "
'        xSql = xSql & "FROM M_店舗 AS M "
'        xSql = xSql & "LEFT JOIN VM_企業店舗食材 AS VM "
'        xSql = xSql & "ON M.企業CD=VM.企業CD AND M.店舗CD=VM.店舗CD "
'        xSql = xSql & "WHERE M.企業CD = " & aglngKigyoCd & " "
'        xSql = xSql & "AND 取扱終了日 >= '" & Format(Now, "yyyy/mm/dd") & "' "
'        xSql = xSql & "GROUP BY M.店舗CD,M.店舗名称 "
'        xSql = xSql & "ORDER BY M.店舗CD "

		xSql = "SELECT M.店舗CD,M.店舗名称, COUNT(VM.企業食材CD) AS 使用食材件数, "
		xSql = xSql & "SUM(CASE WHEN OB.食材CD IS NULL AND VM.企業食材CD IS NOT NULL "
		xSql = xSql & "         THEN 1 ELSE 0 END) AS 未設定食材件数 "
		xSql = xSql & "FROM M_店舗 AS M "
		xSql = xSql & "LEFT JOIN ( "
		xSql = xSql & "  SELECT 企業食材CD,企業CD,店舗CD  FROM VM_企業店舗食材 "
		xSql = xSql & "  WHERE 企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "  AND 取扱終了日 >= '" & Format(Now, "yyyy/mm/dd") & "') VM "
		xSql = xSql & "ON  M.企業CD=VM.企業CD "
		xSql = xSql & "AND M.店舗CD=VM.店舗CD "
		xSql = xSql & "LEFT JOIN ( "
		xSql = xSql & "  SELECT 食材CD,店舗CD,企業CD FROM M_ｵｰﾀﾞﾌﾞｯｸ WHERE 企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "  UNION "
		xSql = xSql & "  SELECT 食材CD,M_店舗.店舗CD,M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD FROM M_業態ｵｰﾀﾞﾌﾞｯｸ,M_店舗 "
		xSql = xSql & "  WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "  AND M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_店舗.企業CD "
		xSql = xSql & "  AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD=M_店舗.業態CD) OB "
		xSql = xSql & "ON  M.企業CD=OB.企業CD "
		xSql = xSql & "AND M.店舗CD=OB.店舗CD "
		xSql = xSql & "AND VM.企業食材CD=OB.食材CD "
		xSql = xSql & "WHERE M.企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "GROUP BY M.店舗CD,M.店舗名称 "
		xSql = xSql & "ORDER BY M.店舗CD "
	end if
	
	'検索データの取得 cfMkArraySearchData(SQL文、検索結果レコード数、結果格納配列、データベース接続解除)
	agintResultFlg = cfMkArraySearchData(xSql,agintRcdCnt,agvalTblData,false)
	
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		if cstr(agintFlg)="1" then
			call asDisplayMsg(3)	
			exit function	
		end if	
		agintDispCnt=-1
	case SQL_NG
		call asDisplayMsg(99)	
		exit function	
	case else
		agintDispCnt=ubound(agvalTblData,2)
	end select
	
	'HTML文作成
	call asEditHTML
	
end function
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/08/27 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql	'SQL

	afUpdate=false	'戻値初期化

'	xSql = " DELETE FROM M_使用食材選択 "
'	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
''	xSql = xSql & "   AND KeyCD=" & aglngTenpoCd
'	xSql = xSql & "   AND 区分=" & agintJyouken
'	if not(cfExecSql(xSql)) then
'		call asDisplayMsg(99)
'		exit function
'	end if
	
	xSql = " INSERT INTO M_使用食材選択 ("
	xSql = xSql & " 企業CD,KeyCD,区分,企業食材CD,ﾕｰｻﾞID,更新日付) "

	if agintJyouken="0" then	'業態
'        xSql = xSql & "SELECT M.企業CD,M.業態CD," & agintJyouken & ",企業食材CD, "
'        xSql = xSql & "'" & agstrUserId & "', "
'        xSql = xSql & "'" & Format(Now, "YYYY/MM/DD") & " " & Format(Now, "HH:NN:SS") & "'"
'        xSql = xSql & "FROM M_業態 AS M "
'        xSql = xSql & "LEFT JOIN ( "
'        xSql = xSql & "  SELECT 企業CD,業態CD,企業食材CD "
'        xSql = xSql & "  FROM VM_企業業態食材 AS VM2 "
'        xSql = xSql & "  WHERE 企業CD = " & aglngKigyoCd & " "
'        xSql = xSql & "  AND 取扱終了日 >= '" & Format(Now, "yyyy/mm/dd") & "' "
'        xSql = xSql & "  AND VM2.企業食材CD NOT IN( "
'        xSql = xSql & "    SELECT 食材CD FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
'        xSql = xSql & "    WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = VM2.業態CD "
'        xSql = xSql & "    GROUP BY 食材CD) "
'        xSql = xSql & "  ) AS MS "
'        xSql = xSql & "ON M.企業CD=MS.企業CD AND M.業態CD=MS.業態CD "
'        xSql = xSql & "WHERE M.企業CD=" & aglngKigyoCd & " "
'        xSql = xSql & "ORDER BY M.企業CD,M.業態CD,企業食材CD "

		xSql = xSql & "SELECT VM.企業CD,VM.業態CD," & agintJyouken & ",企業食材CD, "
		xSql = xSql & "'" & agstrUserId & "', "
		xSql = xSql & "'" & FORMAT(NOW,"YYYY/MM/DD") & " " & FORMAT(NOW,"HH:NN:SS") & "'"
		xSql = xSql & "FROM VM_企業業態食材 AS VM "
		xSql = xSql & "LEFT JOIN ( "
		xSql = xSql & "  SELECT 食材CD,業態CD,企業CD FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WHERE 企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "  UNION "
		xSql = xSql & "  SELECT 食材CD,業態CD,M_ｵｰﾀﾞﾌﾞｯｸ.企業CD FROM M_ｵｰﾀﾞﾌﾞｯｸ,M_店舗 "
		xSql = xSql & "  WHERE M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "  AND M_ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_店舗.企業CD "
		xSql = xSql & "  AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD=M_店舗.店舗CD) OB "
		xSql = xSql & "ON  VM.企業CD=OB.企業CD "
		xSql = xSql & "AND VM.業態CD=OB.業態CD "
		xSql = xSql & "AND VM.企業食材CD=OB.食材CD "
		xSql = xSql & "WHERE VM.企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "AND 取扱終了日 >= '" & Format(Now, "yyyy/mm/dd") & "' "
		xSql = xSql & "AND 食材CD IS NULL "
		xSql = xSql & "ORDER BY VM.企業CD,VM.業態CD,企業食材CD "
	else						'店舗
'        xSql = xSql & "SELECT M.企業CD,M.店舗CD," & agintJyouken & ",企業食材CD, "
'        xSql = xSql & "'" & agstrUserId & "', "
'        xSql = xSql & "'" & Format(Now, "YYYY/MM/DD") & " " & Format(Now, "HH:NN:SS") & "'"
'        xSql = xSql & "FROM M_店舗 AS M "
'        xSql = xSql & "LEFT JOIN ( "
'        xSql = xSql & "  SELECT 企業CD,店舗CD,企業食材CD "
'        xSql = xSql & "  FROM VM_企業店舗食材 AS VM2 "
'        xSql = xSql & "  WHERE 企業CD = " & aglngKigyoCd & " "
'        xSql = xSql & "  AND 取扱終了日 >= '" & Format(Now, "yyyy/mm/dd") & "' "
'        xSql = xSql & "  AND   VM2.企業食材CD NOT IN( "
'        xSql = xSql & "    SELECT 食材CD FROM M_ｵｰﾀﾞﾌﾞｯｸ "
'        xSql = xSql & "    WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = VM2.店舗CD "
'        xSql = xSql & "    GROUP BY 食材CD) "
'        xSql = xSql & "  ) AS MS "
'        xSql = xSql & "ON  M.企業CD=MS.企業CD AND M.店舗CD=MS.店舗CD "
'        xSql = xSql & "WHERE M.企業CD=" & aglngKigyoCd & " "
'        xSql = xSql & "ORDER BY M.企業CD,M.店舗CD,企業食材CD "

		xSql = xSql & "SELECT VM.企業CD,VM.店舗CD," & agintJyouken & ",企業食材CD, "
		xSql = xSql & "'" & agstrUserId & "', "
		xSql = xSql & "'" & FORMAT(NOW,"YYYY/MM/DD") & " " & FORMAT(NOW,"HH:NN:SS") & "'"
		xSql = xSql & "FROM VM_企業店舗食材 AS VM "
		xSql = xSql & "LEFT JOIN ( "
		xSql = xSql & "  SELECT 食材CD,店舗CD,企業CD FROM M_ｵｰﾀﾞﾌﾞｯｸ WHERE 企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "  UNION "
		xSql = xSql & "  SELECT 食材CD,M_店舗.店舗CD,M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD FROM M_業態ｵｰﾀﾞﾌﾞｯｸ,M_店舗 "
		xSql = xSql & "  WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "  AND M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_店舗.企業CD "
		xSql = xSql & "  AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD=M_店舗.業態CD) OB "
		xSql = xSql & "ON  VM.企業CD=OB.企業CD "
		xSql = xSql & "AND VM.店舗CD=OB.店舗CD "
		xSql = xSql & "AND VM.企業食材CD=OB.食材CD "
		xSql = xSql & "WHERE VM.企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "AND 取扱終了日 >= '" & Format(Now, "yyyy/mm/dd") & "' "
		xSql = xSql & "AND 食材CD IS NULL "
		xSql = xSql & "ORDER BY VM.企業CD,VM.店舗CD,企業食材CD "
	end if

	if not(cfExecSql(xSql)) then
		call asDisplayMsg(99)
		exit function
	end if
	
	afUpdate=true	'戻値設定
	
end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/08/27 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xIdx
	Dim xButtonNext
	Dim xButtonBack
	Dim xChecked
	Dim xDisabled

'HTML作成
%>
<body>
	<form action="meisai2.asp" method="post" name="frmMeisai">
	<!--ヘッダ部-->
	<div id="Layer_Top" style="ALIGN:left;position:absolute; width:100%; height:100%; z-index:2;top: 0px;">
	<TABLE WIDTH="95%" ALIGN="left" BORDER="0" CELLSPACING="0" CELLPADDING="0" background="../../common/images/gm.gif">
	<TR><TD>
	<TABLE ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<TR>
		<td width="100%" align="center" nowrap>
			<input type="button" value="一括未使用登録"
			       name="btnAllEntry" style="width:100px"
				   onclick="afUpdateMsg();">
			&nbsp;&nbsp;&nbsp;
			<INPUT type="button" value="閉じる" style="WIDTH: 80px"
			       onclick="top.window.close();" id=button1 name=button1>
			&nbsp;&nbsp;&nbsp;
			<FONT COLOR=red>※食材件数は取扱終了分を含んでいません。</FONT>

			<input type="hidden" name="selKensu" value="<% = agintHyojiKensu %>">			<!--表示件数-->
			<input type="hidden" name="selTenpoList" value="<% = aglngTenpoCd %>">			<!--店舗CD OR 業態CD-->
			<input type="hidden" name="selDaibunrui" value="<% = agintDaibunrui %>">		<!--大分類CD-->
			<input type="hidden" name="txtShokuzaiCD_F" value="<% = agintShokuzaiCD_F %>">	<!--食材CDFROM-->
			<input type="hidden" name="txtShokuzaiCD_T" value="<% = agintShokuzaiCD_T %>">	<!--食材CDTO-->
			<input type="hidden" name="txtShokuzaiNM" value="<% = agintShokuzaiNM %>">		<!--食材名称-->
			<input type="hidden" name="hidPhase" value="<%= agintPhase %>">					<!--ﾌｪｲｽﾞ-->
			<input type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
			<input type="hidden" name="hidRcdNumber" value="<%= agintRcdNum %>">			<!--開始ﾚｺｰﾄﾞ位置-->
			<input type="hidden" name="hidUpFlg" value="<%=Request("hidUpFlg")%>">			<!--更新ﾌﾗｸﾞ-->
			<input type="hidden" name="hidMeisaiCnt" value="<%= agintDispCnt %>">			<!--明細件数-->
			<input type="hidden" name="hidSysDate" value="<%= agstrSysDate %>">				<!--作成日付-->
			<input type="hidden" name="rdoJyoken" value="<%=agintJyouken%>">				<!--検索条件-->
			<input type="hidden" name="hidBkPhase" value="<%=Request("hidBkPhase")%>">		
			<input type="hidden" name="Taisyo_Year" value="<%=Request("Taisyo_Year")%>">		
			<input type="hidden" name="Taisyo_Month" value="<%=Request("Taisyo_Month")%>">		
			<input type="hidden" name="Taisyo_Day" value="<%=Request("Taisyo_Day")%>">		
		</td>
	</tr>
	</table>

	<!--見出し-->
	<table ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
	       bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
	       bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
	       bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" >
<%
	if agintJyouken="0" then	'業態
%>
		<td width="80px" align="center"><font color="white">業態コード</font></td>
		<td width="250px" align="center"><font color="white">業態名称</font></td>
<%
	else						'店舗
%>
		<td width="80px" align="center"><font color="white">店舗コード</font></td>
		<td width="250px" align="center"><font color="white">店舗名称</font></td>
<%
	end if
%>
		<td width="100px" align="center"><font color="white">使用食材件数</font></td>
		<td width="100px" align="center"><font color="white">OB未設定<BR>使用食材件数</font></td>
	</table>
	</TD></TR>
	</table>
	</div>

	<!--明細部-->
	<div id="Layer_Bottom" style="ALIGN:left;position:absolute; width:100%; height:100%; overflow: auto;z-index:1; top: 0px;">
	<!--ダミー行-->
	<BR><BR><BR><BR>
	<table ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
	       bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
	       bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
	       bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<%
	for xIdx =0 to agintDispCnt
%>
		<tr height="10px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--コード-->
			<td width="80px" height="10px" align="right"><% = agvalTblData(0,xIdx) %>
				<input type="hidden" name="hidSyokuCd" value="<% = agvalTblData(0,xIdx) %>"></td>
			<!--名称-->
			<td width="250px" height="10px"><% = cfSetSpace(agvalTblData(1,xIdx)) %></td>
			<!--使用食材件数-->
			<td width="100px" height="10px" align="right"><% = cfSetSpace(agvalTblData(2,xIdx)) %></td>
			<!--未設定食材件数-->
			<td width="100px" height="10px" align="right"><% = cfSetSpace(agvalTblData(3,xIdx)) %></td>
		</tr>
<%
	next
%>
	</table>
	</div>
	</form>
	</center>
	
</body>
</html>

<%
end sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/08/27 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xMsg
	Dim xLoad

	select case pMsgCd
	case 1
		xMsg = "更新が終了しました"
	case 2
		xMsg = ""
		xLoad = "parent.fraCommand.afFrmInfo();"
	case 3
		xMsg = "検索データがありません"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
%>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<FORM method="post" name=form1>
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font><BR>
			<INPUT type="button" value="閉じる" style="WIDTH: 80px"
			       onclick="top.window.close();" id=button1 name=button1>
			</center></td></tr>
	</table>
	</FORM>
</body>
</html>
<% 

End sub
%>
