<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: M_ﾒﾆｭｰのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*  更新履歴　　　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*  更新履歴      : Rev 17.7.6     No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) by 藤本
'*                : Rev 18.5.15  タイムアウトエラー改善(help-2489) by 末永
'*                : Rev 19.9.2   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*                : Rev 22.7.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
/*********検索実行後のコマンド画面の変更処理(検索データ無し)*************/
function CommandRedrawNone()
{
	frmCommand.hidCommandPhase.value=0;
	frmCommand.selHyoujiKensuList.value=parent.fraList.frmChgPage.selHyoujiKensuList.value;
	frmCommand.submit();
}
-->
</SCRIPT>

<%
    '-----定数-----
    Const P_CON_TENPO_KBN_ALL = 9   '店舗区分(全て)

    '--------------
	Dim agstrButtonNm		'フォームボタン名(value)
	Dim aglngKigyoCd		'企業CD
	Dim aglngGyotaiCd		'業態CD
	Dim aglngMenuCd		    'ﾒﾆｭｰCD
	Dim apstrBunrui1		'ﾒﾆｭｰ分類1
	Dim apstrBunrui2		'ﾒﾆｭｰ分類2
    Dim apblnJissekiExistsFlg  '実績存在ﾌﾗｸﾞ

    Dim apstrKitenDay       '基点日
	
	'メイン
	call Main
	'DB接続解除
	call cfCloseDatabase
	
Sub Main()
Dim xSql
Dim xCnt
Dim xIdx
Dim xTemp()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	aglngKigyoCd = Session("wk_ComCD")
    aglngGyotaiCd = Request("selGyotaiCd")
    aglngMenuCd = Request("txtMenuCd")
	
	'ﾒﾆｭｰ分類
	xSql = " SELECT ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類"
	xSql = xSql & " WHERE 企業CD= " & aglngKigyoCd 
	xSql = xSql & "   AND ﾒﾆｭｰ分類区分=1"
	if Request("radBunrui")="1" then
		if left(Request("selMenuBunrui1"),8)<>"NOSELECT" then
			xSql = xSql & "   AND ﾒﾆｭｰ分類CD IN (" & Request("selMenuBunrui1") & ")"
		else
			apstrBunrui1="NOSELECT"
		end if
	else
		if left(Request("selMenuGBunrui1"),8)<>"NOSELECT" then
			xSql = xSql & "   AND ﾒﾆｭｰ分類CD IN (" & Request("selMenuGBunrui1") & ")"
		else
			apstrBunrui1="NOSELECT"
		end if
	end if
	xSql = xSql & " ORDER BY ﾒﾆｭｰ分類CD"

	if apstrBunrui1<>"NOSELECT" then
		'検索データの取得
		select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
		case SQL_DATA_NONE,SQL_DATA_DEL
		case SQL_NG
		'Dbエラー時処理
			Call csOutputLogTxt(err.number, "Main(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf300")
			call asErrorHTML
			exit sub
		case else
			for xIdx=0 to xCnt-1
				apstrBunrui1 = apstrBunrui1 & "&nbsp;" & xTemp(0,xIdx) & "<br>"
			next
		end select
	end if
	
	'ﾒﾆｭｰ分類
	xSql = " SELECT ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類"
	xSql = xSql & " WHERE 企業CD= " & aglngKigyoCd 
	xSql = xSql & "   AND ﾒﾆｭｰ分類区分=2" 
	if Request("radBunrui")="1" then
		if left(Request("selMenuBunrui2"),8)<>"NOSELECT" then
			xSql = xSql & "   AND ﾒﾆｭｰ分類CD IN (" & Request("selMenuBunrui2") & ")"
		else
			apstrBunrui2="NOSELECT"
		end if
	else
		if left(Request("selMenuGBunrui2"),8)<>"NOSELECT" then
			xSql = xSql & "   AND ﾒﾆｭｰ分類CD IN (" & Request("selMenuGBunrui2") & ")"
		else
			apstrBunrui2="NOSELECT"
		end if
	end if
	xSql = xSql & " ORDER BY ﾒﾆｭｰ分類CD"

	if apstrBunrui2<>"NOSELECT" then
		'検索データの取得
		select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
		case SQL_DATA_NONE,SQL_DATA_DEL
		case SQL_NG
		'Dbエラー時処理
			Call csOutputLogTxt(err.number, "Main(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf300")
			call asErrorHTML
			exit sub
		case else
			for xIdx=0 to xCnt-1
				apstrBunrui2 = apstrBunrui2 & "&nbsp;" & xTemp(0,xIdx) & "<br>"
			next
		end select
	end if
	
	
	Select case Request("hidPhase")
	case 7
	'削除
        If Not afExistsMenuJisseki(apblnJissekiExistsFlg) Then
        'ﾒﾆｭｰﾃﾞｰﾀ実績存在チェック
		    call asErrorHTML
		    exit sub
        End If
		%>
		<body onload="CommandRedrawNone();">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
					<p><center><font color="red"><b>
                        <% If Not apblnJissekiExistsFlg Then %>
                            以下の内容を削除しますか？
                        <% Else %>
                            削除対象のメニューに対して以下のいずれかのデータが存在するため削除できません。<br>
                            レシピ情報／調理工程表／生産計画／生産実績／売上出庫
                        <% End If %>
					</b></font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "削除"
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body onload="CommandRedrawNone();">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red"><b>以下の内容を登録しますか？</b></font></center>
				<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonNm = "登録"
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body onload="CommandRedrawNone();">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red"><b>以下の内容で更新しますか？</b></font></center>
				<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "更新"
	End select

	call asEditHTML

End sub


Function afExistsMenuJisseki(vJissekiExistFlg)
'************************************************************************
'*  関数名　　: afExistsMenuJisseki
'*  機能概要　: ﾒﾆｭｰﾃﾞｰﾀの実績が存在するかどうかを返却する
'*  引数　　　: [!!ByRef!!]vMenuExistsFlg : 実績存在ﾌﾗｸﾞ
'*  戻り値　　: True : 成功    False : 失敗
'*  備考　　　:
'*  更新履歴  : Rev 17.7.6   新規作成(No.17_035 店舗メニューマスタ削除機能の本部利用可(s-693)) by 藤本
'************************************************************************

    afExistsMenuJisseki = False

    '・基点日の取得
    If Not afGetKitenDay() Then
        Exit Function
    End If

    '・レシピ存在チェック
    If Not afGetFlg_ExistsRecipe(aglngKigyoCd,aglngGyotaiCd,aglngMenuCd,vJissekiExistFlg) Then
        Exit Function
    End If

    '・調理工程表存在チェック
    If Not vJissekiExistFlg Then
        If Not afGetFlg_ExistsChouriKoutei(aglngKigyoCd,aglngGyotaiCd,aglngMenuCd,vJissekiExistFlg) Then
            Exit Function
        End If
    End If

    '・生産計画存在チェック
    If Not vJissekiExistFlg Then
        If Not afGetFlg_ExistsSeisanKeikaku(aglngKigyoCd,aglngGyotaiCd,aglngMenuCd,vJissekiExistFlg) Then
            Exit Function
        End If
    End If

    '・生産績存在チェック
    If Not vJissekiExistFlg Then
        If Not afGetFlg_ExistsSeisanJisseki(aglngKigyoCd,aglngGyotaiCd,aglngMenuCd,vJissekiExistFlg) Then
            Exit Function
        End If
    End If

    '・売上出庫実績存在チェック
    If Not vJissekiExistFlg Then
        If Not afGetFlg_ExistsShukko(aglngKigyoCd,aglngGyotaiCd,aglngMenuCd,vJissekiExistFlg) Then
            Exit Function
        End If
    End If

    afExistsMenuJisseki = True
End Function


function afGetKitenDay()
'************************************************************************
'*  関数名　　	: function afGetKitenDay() 
'*  機能概要　	: 決算日,月度ﾌﾗｸﾞより、基点日の取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功　,  False : 失敗
'*  備考　　　	:
'*  更新履歴    : Rev 17.7.6   新規作成(No.17_035 店舗メニューマスタ削除機能の本部利用可(s-693)) by 藤本
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xlngKensu				'件数
	Dim xarrData()				'配列ﾃﾞｰﾀ

    Dim xlngKessanDay              '決算日
    Dim xlngGatsudoFlg             '月度ﾌﾗｸﾞ
    Dim xstrGatsudo                '月度
    Dim xstrEndDay                 '月度終了日
	
	afGetKitenDay = false
	
	'決算日・月度ﾌﾗｸﾞを抽出
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = " & aglngKigyoCd

	Select Case cfMkArraySearchData(xSql,xlngKensu,xarrData,false)
	Case SQL_SUCCESS
    Case Else
	    'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetKitenDay(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End Select

	'年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞをセット
	xlngKessanDay = xarrData(0,0)
	xlngGatsudoFlg = xarrData(1,0)
	
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, xlngKessanDay, xlngGatsudoFlg, xstrGatsudo)
    Call csGetGetudoDate(xstrGatsudo, xlngKessanDay, xlngGatsudoFlg, apstrKitenDay, xstrEndDay)
	
	afGetKitenDay = true

End function


Function afGetFlg_ExistsRecipe(vKigyoCode,vGyotaiCode,vMenuCode,rMenuExistsFlg)
'************************************************************************
'*  関数名　　: afGetFlg_ExistsRecipe
'*  機能概要　: M_ﾚｼﾋﾟに該当ﾒﾆｭｰが存在するかどうかのフラグを取得する
'*  引数　　　: vKigyoCode : 企業CD
'*      　　　: vGyotaiCode: 業態CD
'*      　　　: vMenuCode  : ﾒﾆｭｰCD
'*      　　　: [!!ByRef!!]rMenuExistsFlg : 実績存在ﾌﾗｸﾞ
'*  戻り値　　: True:
'*  備考　　　:
'*  更新履歴  : Rev 17.7.6   新規作成(No.17_035 店舗メニューマスタ削除機能の本部利用可(s-693)) by 藤本
'************************************************************************
    Dim xSql
    Dim xTemp

    afGetFlg_ExistsRecipe = False

    xSql = ""
    xSql = xSql & " SELECT TOP 1 * "
    xSql = xSql & "   FROM M_ﾚｼﾋﾟ WITH(NOLOCK) "
    xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
    xSql = xSql & "    AND 業態CD = " & vGyotaiCode
    xSql = xSql & "    AND ﾒﾆｭｰCD = '" & vMenuCode & "'"
    xSql = xSql & "    AND ﾒﾆｭｰ区分 = 0 "  '半製品以外の通常ﾒﾆｭｰ

	'検索データの取得
	select case cfGetSearchData(xSql,xTemp,false)
    Case SQL_SUCCESS
            rMenuExistsFlg = True
	Case SQL_DATA_NONE
            rMenuExistsFlg = False
	Case Else
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "Main(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf300")
	    Call asErrorHTML
		Exit Function
	End Select

    afGetFlg_ExistsRecipe = True

End Function


Function afGetFlg_ExistsChouriKoutei(vKigyoCode,vGyotaiCode,vMenuCode,rMenuExistsFlg)
'************************************************************************
'*  関数名　　: afGetFlg_ExistsChouriKoutei
'*  機能概要　: C_調理工程表に該当ﾒﾆｭｰが存在するかどうかのフラグを取得する
'*  引数　　　: vKigyoCode : 企業CD
'*      　　　: vGyotaiCode: 業態CD
'*      　　　: vMenuCode  : ﾒﾆｭｰCD
'*      　　　: [!!ByRef!!]rMenuExistsFlg : 実績存在ﾌﾗｸﾞ
'*  戻り値　　: True:
'*  備考　　　:
'*  更新履歴  : Rev 17.7.6   新規作成(No.17_035 店舗メニューマスタ削除機能の本部利用可(s-693)) by 藤本
'************************************************************************
    Dim xSql
    Dim xTemp

    afGetFlg_ExistsChouriKoutei = False

    xSql = ""
    xSql = xSql & " SELECT TOP 1 * "
    xSql = xSql & "   FROM C_調理工程表 WITH(NOLOCK) "
    xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
    xSql = xSql & "    AND 業態CD = " & vGyotaiCode
    xSql = xSql & "    AND ﾒﾆｭｰCD = '" & vMenuCode & "'"
    xSql = xSql & "    AND ﾒﾆｭｰ区分 = 0 "  '半製品以外の通常ﾒﾆｭｰ

	'検索データの取得
	select case cfGetSearchData(xSql,xTemp,false)
    Case SQL_SUCCESS
            rMenuExistsFlg = True
	Case SQL_DATA_NONE
            rMenuExistsFlg = False
	Case Else
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "Main(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf300")
	    Call asErrorHTML
		Exit Function
	End Select

    afGetFlg_ExistsChouriKoutei = True

End Function

Function afGetFlg_ExistsSeisanKeikaku(vKigyoCode,vGyotaiCode,vMenuCode,rMenuExistsFlg)
'************************************************************************
'*  関数名　　: afGetFlg_ExistsSeisanKeikaku
'*  機能概要　: C_日別生産計画Fに該当ﾒﾆｭｰが存在するかどうかのフラグを取得する
'*  引数　　　: vKigyoCode : 企業CD
'*      　　　: vGyotaiCode: 業態CD
'*      　　　: vMenuCode  : ﾒﾆｭｰCD
'*      　　　: [!!ByRef!!]rMenuExistsFlg : 実績存在ﾌﾗｸﾞ
'*  戻り値　　: True:
'*  備考　　　:
'*  更新履歴  : Rev 17.7.6   新規作成(No.17_035 店舗メニューマスタ削除機能の本部利用可(s-693)) by 藤本
'************************************************************************
    Dim xSql
    Dim xTemp

    afGetFlg_ExistsSeisanKeikaku = False

    xSql = ""
    xSql = xSql & " SELECT TOP 1 * "
    xSql = xSql & "   FROM C_日別生産計画F WITH(NOLOCK) "
    xSql = xSql & "   INNER JOIN M_店舗 WITH(NOLOCK) "
    xSql = xSql & "      ON M_店舗.企業CD = C_日別生産計画F.企業CD"
    xSql = xSql & "     AND M_店舗.店舗CD = C_日別生産計画F.店舗CD"
    xSql = xSql & "     AND M_店舗.業態CD = " & vGyotaiCode
    xSql = xSql & "  WHERE C_日別生産計画F.企業CD = " & vKigyoCode
    xSql = xSql & "    AND C_日別生産計画F.ﾒﾆｭｰCD = '" & vMenuCode & "'"
    xSql = xSql & "    AND NOT EXISTS ( "
    xSql = xSql & "        SELECT * "
    xSql = xSql & "          FROM M_店舗ﾒﾆｭｰ WITH(NOLOCK) "
    xSql = xSql & "         WHERE M_店舗ﾒﾆｭｰ.企業CD = C_日別生産計画F.企業CD "
    xSql = xSql & "           AND M_店舗ﾒﾆｭｰ.店舗CD = C_日別生産計画F.店舗CD "
    xSql = xSql & "           AND EXISTS ( "
    xSql = xSql & "               SELECT * "
    xSql = xSql & "                 FROM M_店舗 WITH(NOLOCK) "
    xSql = xSql & "                WHERE M_店舗.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
    xSql = xSql & "                  AND M_店舗.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
    xSql = xSql & "                  AND M_店舗.業態CD = " & vGyotaiCode
    xSql = xSql & "           ) "
    xSql = xSql & "   ) "
	xSql = xSql & "   AND EXISTS ( "
	xSql = xSql & "        SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery(Right(SESSION("PROCID"),1),vKigyoCode,Trim(Session("LogonId")),P_CON_TENPO_KBN_ALL,apstrKitenDay,"0","0")
	xSql = xSql & "        ) AS 店舗サブクエリ "
	xSql = xSql & "        WHERE 店舗サブクエリ.企業CD = C_日別生産計画F.企業CD "
	xSql = xSql & "          AND 店舗サブクエリ.店舗CD = C_日別生産計画F.店舗CD "
	xSql = xSql & "   )"


	'検索データの取得
	select case cfGetSearchData(xSql,xTemp,false)
    Case SQL_SUCCESS
            rMenuExistsFlg = True
	Case SQL_DATA_NONE
            rMenuExistsFlg = False
	Case Else
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "Main(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf300")
	    Call asErrorHTML
		Exit Function
	End Select

    afGetFlg_ExistsSeisanKeikaku = True

End Function



Function afGetFlg_ExistsSeisanJisseki(vKigyoCode,vGyotaiCode,vMenuCode,rMenuExistsFlg)
'************************************************************************
'*  関数名　　: afGetFlg_ExistsSeisanKeikaku
'*  機能概要　: C_日別生産実績Fに該当ﾒﾆｭｰが存在するかどうかのフラグを取得する
'*  引数　　　: vKigyoCode : 企業CD
'*      　　　: vGyotaiCode: 業態CD
'*      　　　: vMenuCode  : ﾒﾆｭｰCD
'*      　　　: [!!ByRef!!]rMenuExistsFlg : 実績存在ﾌﾗｸﾞ
'*  戻り値　　: True:
'*  備考　　　:
'*  更新履歴  : Rev 17.7.6   新規作成(No.17_035 店舗メニューマスタ削除機能の本部利用可(s-693)) by 藤本
'************************************************************************
    Dim xSql
    Dim xTemp

    afGetFlg_ExistsSeisanJisseki = False

    xSql = ""
    xSql = xSql & " SELECT TOP 1 * "
    xSql = xSql & "   FROM C_日別生産実績F WITH(NOLOCK) "
    xSql = xSql & "   INNER JOIN M_店舗 WITH(NOLOCK) "
    xSql = xSql & "      ON M_店舗.企業CD = C_日別生産実績F.企業CD"
    xSql = xSql & "     AND M_店舗.店舗CD = C_日別生産実績F.店舗CD"
    xSql = xSql & "     AND M_店舗.業態CD = " & vGyotaiCode
    xSql = xSql & "  WHERE C_日別生産実績F.企業CD = " & vKigyoCode
    xSql = xSql & "    AND C_日別生産実績F.ﾒﾆｭｰCD = '" & vMenuCode & "'"
    xSql = xSql & "    AND NOT EXISTS ( "
    xSql = xSql & "        SELECT * "
    xSql = xSql & "          FROM M_店舗ﾒﾆｭｰ WITH(NOLOCK) "
    xSql = xSql & "         WHERE M_店舗ﾒﾆｭｰ.企業CD = C_日別生産実績F.企業CD "
    xSql = xSql & "           AND M_店舗ﾒﾆｭｰ.店舗CD = C_日別生産実績F.店舗CD "
    xSql = xSql & "           AND EXISTS ( "
    xSql = xSql & "               SELECT * "
    xSql = xSql & "                 FROM M_店舗 WITH(NOLOCK) "
    xSql = xSql & "                WHERE M_店舗.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
    xSql = xSql & "                  AND M_店舗.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
    xSql = xSql & "                  AND M_店舗.業態CD = " & vGyotaiCode
    xSql = xSql & "           ) "
    xSql = xSql & "   ) "
	xSql = xSql & "   AND EXISTS ( "
	xSql = xSql & "        SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery(Right(SESSION("PROCID"),1),vKigyoCode,Trim(Session("LogonId")),P_CON_TENPO_KBN_ALL,apstrKitenDay,"0","0")
	xSql = xSql & "        ) AS 店舗サブクエリ "
	xSql = xSql & "        WHERE 店舗サブクエリ.企業CD = C_日別生産実績F.企業CD "
	xSql = xSql & "          AND 店舗サブクエリ.店舗CD = C_日別生産実績F.店舗CD "
	xSql = xSql & "   )"

	'検索データの取得
	select case cfGetSearchData(xSql,xTemp,false)
    Case SQL_SUCCESS
            rMenuExistsFlg = True
	Case SQL_DATA_NONE
            rMenuExistsFlg = False
	Case Else
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "Main(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf300")
	    Call asErrorHTML
		Exit Function
	End Select

    afGetFlg_ExistsSeisanJisseki = True

End Function


Function afGetFlg_ExistsShukko(vKigyoCode,vGyotaiCode,vMenuCode,rMenuExistsFlg)
'************************************************************************
'*  関数名　　: afGetFlg_ExistsSeisanKeikaku
'*  機能概要　: G_出庫Fに該当ﾒﾆｭｰが存在するかどうかのフラグを取得する
'*  引数　　　: vKigyoCode : 企業CD
'*      　　　: vGyotaiCode: 業態CD
'*      　　　: vMenuCode  : ﾒﾆｭｰCD
'*      　　　: [!!ByRef!!]rMenuExistsFlg : 実績存在ﾌﾗｸﾞ
'*  戻り値　　: True:
'*  備考　　　:
'*  更新履歴  : Rev 17.7.6   新規作成(No.17_035 店舗メニューマスタ削除機能の本部利用可(s-693)) by 藤本
'*            : Rev 18.5.15  タイムアウトエラー改善(help-2489) by 末永
'************************************************************************
    Dim xSql
    Dim xTemp

    afGetFlg_ExistsShukko = False

    xSql = ""
    xSql = xSql & " SELECT TOP 1 * "
    xSql = xSql & "   FROM M_店舗 WITH(NOLOCK) "
    xSql = xSql & "   INNER JOIN MT_店舗選択表示 WITH(NOLOCK) "
    xSql = xSql & "      ON MT_店舗選択表示.表示企業CD = M_店舗.企業CD"
    xSql = xSql & "     AND MT_店舗選択表示.表示店舗CD = M_店舗.店舗CD"
    xSql = xSql & "     AND MT_店舗選択表示.表示切替日 >= '" & apstrKitenDay & "'"
    xSql = xSql & "   INNER JOIN G_出庫F WITH(NOLOCK)"
    xSql = xSql & "      ON M_店舗.企業CD = G_出庫F.企業CD"
    xSql = xSql & "     AND M_店舗.店舗CD = G_出庫F.店舗CD"
    xSql = xSql & "  WHERE M_店舗.企業CD = " & vKigyoCode
    xSql = xSql & "    AND M_店舗.業態CD = " & vGyotaiCode
    xSql = xSql & "    AND G_出庫F.ﾒﾆｭｰCD = '" & vMenuCode & "'"
    xSql = xSql & "    AND G_出庫F.出庫区分 = 0 "  '0:売上出庫
    xSql = xSql & "    AND NOT EXISTS ( "
    xSql = xSql & "        SELECT * "
    xSql = xSql & "          FROM M_店舗ﾒﾆｭｰ WITH(NOLOCK) "
    xSql = xSql & "         WHERE M_店舗ﾒﾆｭｰ.企業CD = M_店舗.企業CD "
    xSql = xSql & "           AND M_店舗ﾒﾆｭｰ.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "           AND EXISTS ( "
    xSql = xSql & "               SELECT * "
    xSql = xSql & "                 FROM M_店舗 WITH(NOLOCK) "
    xSql = xSql & "                WHERE M_店舗.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
    xSql = xSql & "                  AND M_店舗.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
    xSql = xSql & "                  AND M_店舗.業態CD = " & vGyotaiCode
    xSql = xSql & "           ) "
    xSql = xSql & "   ) "


	'検索データの取得
	select case cfGetSearchData(xSql,xTemp,false)
    Case SQL_SUCCESS
            rMenuExistsFlg = True
	Case SQL_DATA_NONE
            rMenuExistsFlg = False
	Case Else
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "Main(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf300")
	    Call asErrorHTML
		Exit Function
	End Select

    afGetFlg_ExistsShukko = True

End Function

%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2001/07/13 Ver 002 項目追加による修正  by 山村
'*  更新履歴　: 2013/07/16 原価・桁数変更対応 by 原田
'*  更新履歴  : Rev 17.7.6     No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) by 藤本
'*            ; Rev 19.9.2   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*            : Rev 22.7.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
'************************************************************************
Dim xSelBunrui			'分類設定区分
Dim xZeiRitsuKbnOld     '消費税率区分
Dim xZeiRitsuKbnNew     '新消費税率区分
Dim agblnResultFlg      '検索結果フラグ
Dim xExecuteButtonDisable  '削除ボタンの活性/非活性

	if Request("radBunrui")="0" then
		xSelBunrui="業態"
		if apstrBunrui1="NOSELECT" then
			apstrBunrui1="&nbsp;選択なし"
		end if
		if apstrBunrui2="NOSELECT" then
			apstrBunrui2="&nbsp;選択なし"
		end if
	else
		xSelBunrui="共通"
		if apstrBunrui1="NOSELECT" then
			apstrBunrui1="&nbsp;共通に準ずる"
		end if
		if apstrBunrui2="NOSELECT" then
			apstrBunrui2="&nbsp;共通に準ずる"
		end if
	end if

    if Request("radZeiRitsuKbnOld")="1" then
        xZeiRitsuKbnOld = "標準税率"
    else
        xZeiRitsuKbnOld = "軽減税率"
    end if
    
    select case Request("radZeiRitsuKbnNew")
    case "1"
        xZeiRitsuKbnNew = "標準税率"
    case "0"
        xZeiRitsuKbnNew = "軽減税率"
    case else
        xZeiRitsuKbnNew = ""
    end select

    '削除確認時、もし実績が存在しているﾒﾆｭｰであれば削除できないようにする
    If Request("hidPhase") = 7 And apblnJissekiExistsFlg Then
        xExecuteButtonDisable = " disabled "
    Else
        xExecuteButtonDisable = ""
    End If

	'HTML作成
%>
	<table align="center" border="1" cellpadding="1" cellSpacing="1" width="700px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="26px">
			<td width="13%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態コード</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = Request("selGyotaiCd") %></label>
				<input type="hidden" name="selGyotaiCd" value="<% = Request("selGyotaiCd") %>"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名称</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = Request("hidGyotaiNm") %></label>
				<input type="hidden" name="hidGyotaiNm" value="<% = Request("hidGyotaiNm") %>"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = Request("txtMenuCd") %></label>
				<input type="hidden" name="txtMenuCd" value="<% = Request("txtMenuCd") %>"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">分類設定区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = xSelBunrui %></label></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ分類1</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2"><label><% = apstrBunrui1 %></label></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ分類2</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2"><label><% = apstrBunrui2 %></label></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">販売チャネル</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = Request("hidHanbaichNm") %></label>
                <input type="hidden" name="hidHanbaichCd" value="<% = Request("hidHanbaichCd") %>">
			</td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">包材代</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = formatnumber(Request("txtHouzaidai"),0,-1,0,-1) %></label>
                <input type="hidden" name="txtHouzaidai" value="<% = Request("txtHouzaidai") %>">
			</td></tr>
		<tr HEIGHT="26px">
			<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了日</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<%if request("hidEndYear") & "/" & request("hidEndMonth") & "/" & request("hidEndDay") = "/99/99" then%>
				&nbsp
				<%else%>
					<%=request("hidEndYear") & "/" & request("hidEndMonth") & "/" & request("hidEndDay")%>
				<%end if%>
				<input type ="hidden" name="hidEndYear" value="<%=request("hidEndYear")%>">
				<input type ="hidden" name="hidEndMonth" value="<%=request("hidEndMonth")%>">
                <input type ="hidden" name="hidEndDay" value="<%=request("hidEndDay")%>">
              </td></tr>
		<tr HEIGHT="26px">
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp</td>
			<td width="44%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">現情報</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">新情報</font></td></tr>
		<tr HEIGHT="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">予約日</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp
				<%if request("hidStrYearOld") & "/" & request("hidStrMonthOld") & "/" & request("hidStrDayOld") = "/99/99" then%>
				&nbsp
				<%else%>
					<%=request("hidStrYearOld") & "/" & request("hidStrMonthOld") & "/" & request("hidStrDayOld")%>
				<%end if%>
				<input type ="hidden" name="hidStrYearOld" value="<%=request("hidStrYearOld")%>">
				<input type ="hidden" name="hidStrMonthOld" value="<%=request("hidStrMonthOld")%>">
                <input type ="hidden" name="hidStrDayOld" value="<%=request("hidStrDayOld")%>">
            <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%if request("hidStrYearNew") & "/" & request("hidStrMonthNew") & "/" & request("hidStrDayNew") = "/99/99" or request("hidStrYearNew") & "/" & request("hidStrMonthNew") & "/" & request("hidStrDayNew") = "//" then%>
				&nbsp
				<%else%>
					<%=request("hidStrYearNew") & "/" & request("hidStrMonthNew") & "/" & request("hidStrDayNew")%>
				<%end if%>
				<input type ="hidden" name="hidStrYearNew" value="<%=request("hidStrYearNew")%>">
				<input type ="hidden" name="hidStrMonthNew" value="<%=request("hidStrMonthNew")%>">
                <input type ="hidden" name="hidStrDayNew" value="<%=request("hidStrDayNew")%>"></tr>
		<tr HEIGHT="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ名称</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidMenuNmOld") %></label>
				<input type="hidden" name="hidMenuNmOld" value="<% = Request("hidMenuNmOld") %>"></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidMenuNmNew") %></label>
				<input type="hidden" name="hidMenuNmNew" value="<% = Request("hidMenuNmNew") %>"></td></tr>
		<tr HEIGHT="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門名称</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidBumonNmOld") %></label>
			<input type="hidden" name="selBumonCdOld" value="<% = Request("selBumonCdOld") %>"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
			<%if Request("selBumonCdNew") <> "NOSELECT" and Request("hidBumonNmNew") <> "選択なし" then%>
				<label><% = Request("hidBumonNmNew") %></label>
			<%end if%>
			<input type="hidden" name="selBumonCdNew" value="<% = Request("selBumonCdNew") %>"></td></tr>
		<tr HEIGHT="26px">
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">売価</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
			<label><% = formatnumber(Request("txtBaikaOld"),0,-1,0,-1) %></label>
			<input type="hidden" name="txtBaikaOld" value="<% = Request("txtBaikaOld") %>"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
			<%if Request("txtBaikaNew") <> "" then%>
				<label><% = formatnumber(Request("txtBaikaNew"),0,-1,0,-1) %></label>
			<%end if%>	
			<input type="hidden" name="txtBaikaNew" value="<% = Request("txtBaikaNew") %>"></td></tr>
		<tr HEIGHT="26px">
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注ﾘｰﾄﾞﾀｲﾑ</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
				<label><% = Request("txtTimeOld") %></label>
			<input type="hidden" name="txtTimeOld" value="<% = Request("txtTimeOld") %>"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
				<label><% = Request("txtTimeNew") %></label>
			<input type="hidden" name="txtTimeNew" value="<% = Request("txtTimeNew") %>"></td></tr>
		<tr HEIGHT="26px">
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">原価</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
				<label><% = formatnumber(Request("txtGenkaOld"),2,-1,0,-1) %></label>
			<input type="hidden" name="txtGenkaOld" value="<% = Request("txtGenkaOld") %>"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
			<%if Request("txtGenkaNew") <> "" then%>	
				<label><% = formatnumber(Request("txtGenkaNew"),2,-1,0,-1) %></label>
			<%end if%>		
			<input type="hidden" name="txtGenkaNew" value="<% = Request("txtGenkaNew") %>"></td></tr>
		<tr HEIGHT="26px">
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">原価率</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
				<% = formatnumber(Request("txtGenkaRateOld"),2,-1,0,-1) %>
			<input type="hidden" name="txtGenkaRateOld" value="<% = Request("txtGenkaRateOld") %>"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
			<%if Request("txtGenkaRateNew") <> "" then%>
				<% = formatnumber(Request("txtGenkaRateNew"),2,-1,0,-1) %>
			<%end if%>		
			<input type="hidden" name="txtGenkaRateNew" value="<% = Request("txtGenkaRateNew") %>"></td></tr>
		<tr HEIGHT="26px">
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ＡＢＣ区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidABCNmOld") %></label>
			<input type="hidden" name="selABCKbnOld" value="<% = Request("selABCKbnOld") %>"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidABCNmNew") %></label>
			<input type="hidden" name="selABCKbnNew" value="<% = Request("selABCKbnNew") %>"></td></tr>
		<tr HEIGHT="26px">
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidZeiKbnNmOld") %></label>
			<input type="hidden" name="selZeiKbnOld" value="<% = Request("selZeiKbnOld") %>"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidZeiKbnNmNew") %></label>
			<input type="hidden" name="selZeiKbnNew" value="<% = Request("selZeiKbnNew") %>"></td></tr>
		<tr HEIGHT="26px">
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税率区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = xZeiRitsuKbnOld %></label>
			<input type="hidden" name="radZeiRitsuKbnOld" value="<% = Request("radZeiRitsuKbnOld") %>"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = xZeiRitsuKbnNew %></label>
			<input type="hidden" name="radZeiRitsuKbnNew" value="<% = Request("radZeiRitsuKbnNew") %>"></td></tr>
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
		<td NOWRAP align="center">
			<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(frmKoushin.hidHanbaichCd.value == 'NOSELECT'){frmKoushin.hidHanbaichCd.value=0;};
                                                                                                           frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="btnKakunin" <% = xExecuteButtonDisable %>>
            <input type="hidden" name="selMenuBunrui1" value="<% = Request("selMenuBunrui1") %>">
            <input type="hidden" name="selMenuBunrui2" value="<% = Request("selMenuBunrui2") %>">
            <input type="hidden" name="selMenuGBunrui1" value="<% = Request("selMenuGBunrui1") %>">
            <input type="hidden" name="selMenuGBunrui2" value="<% = Request("selMenuGBunrui2") %>">
            <input type="hidden" name="radBunrui" value="<% = Request("radBunrui") %>">
            <input type="hidden" name="hidRecipe" value="<% = Request("hidRecipe") %>">
            <input type="hidden" name="hidRecipeNew" value="<% = Request("hidRecipeNew") %>">
			</td>
		<td NOWRAP align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn"></td>
	</table>
	</form>
	<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
		<input type="hidden" name="hidCommandPhase">
		<input type="hidden" name="selHyoujiKensuList"></form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: afTourokuChk
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2001/07/13 Ver 002 項目追加による修正  by 山村
'*  更新履歴　: 2012/04/18 Rev 12.04.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*            : Rev 22.7.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
'************************************************************************

on error resume next

	afTourokuChk = false
	
'	if cfConnectDatabase=false then
'		call asErrorHTML
'		exit function
'	end if
	
	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & Request("selGyotaiCd")  & " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "' "
	objRS.Open xStr,objConn,3

	if err<>0 then
		Call csOutputLogTxt(err.number, "afTourokuChk(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
		call asErrorHTML
		exit function
	end if

	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body onload="CommandRedrawNone();">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<center><font color="red" ><strong>ﾒﾆｭｰｺｰﾄﾞ「<% = Request("txtMenuCd") %>」はすでに登録済みです</strong></font>
			<p>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmMeisai">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="selGyotaiCd" value="<% = Request("selGyotaiCd") %>">
					<input type="hidden" name="txtMenuCd" value="<% = Request("txtMenuCd") %>">
					
					<input type="hidden" name="hidMenuNmOld" value="<% = Request("hidMenuNmOld") %>">
					<input type="hidden" name="txtTimeOld" value="<% = Request("txtTimeOld") %>">
					<input type="hidden" name="txtBaikaOld" value="<% = Request("txtBaikaOld") %>">
					<input type="hidden" name="selBumonCdOld" value="<% = Request("selBumonCdOld") %>">
					<input type="hidden" name="txtGenkaOld" value="<% = Request("txtGenkaOld") %>">
					<input type="hidden" name="txtGenkaRateOld" value="<% = Request("txtGenkaRateOld") %>">
					<input type="hidden" name="selABCKbnOld" value="<% = Request("selABCKbnOld") %>">
					<input type="hidden" name="selZeiKbnOld" value="<% = Request("selZeiKbnOld") %>">
					<input type="hidden" name="radZeiRitsuKbnOld" value="<% = Request("radZeiRitsuKbnOld") %>">
					<input type="hidden" name="hidMenuNmNew" value="<% = Request("hidMenuNmNew") %>">
					<input type="hidden" name="txtTimeNew" value="<% = Request("txtTimeNew") %>">
					<input type="hidden" name="txtBaikaNew" value="<% = Request("txtBaikaNew") %>">
					<input type="hidden" name="selBumonCdNew" value="<% = Request("selBumonCdNew") %>">
					<input type="hidden" name="txtGenkaNew" value="<% = Request("txtGenkaNew") %>">
					<input type="hidden" name="txtGenkaRateNew" value="<% = Request("txtGenkaRateNew") %>">
					<input type="hidden" name="selABCKbnNew" value="<% = Request("selABCKbnNew") %>">
					<input type="hidden" name="selZeiKbnNew" value="<% = Request("selZeiKbnNew") %>">
					<input type="hidden" name="radZeiRitsuKbnNew" value="<% = Request("radZeiRitsuKbnNew") %>">
                    <input type="hidden" name="hidHanbaichCd" value="<% = Request("hidHanbaichCd") %>">
                    <input type="hidden" name="txtHouzaidai" value="<% = Request("txtHouzaidai") %>">
					
					<input type ="hidden" name="hidEndYear" value="<%=request("hidEndYear")%>">
					<input type ="hidden" name="hidEndMonth" value="<%=request("hidEndMonth")%>">
                    <input type ="hidden" name="hidEndDay" value="<%=request("hidEndDay")%>">
					<input type ="hidden" name="hidStrYearOld" value="<%=request("hidStrYearOld")%>">
					<input type ="hidden" name="hidStrMonthOld" value="<%=request("hidStrMonthOld")%>">
                    <input type ="hidden" name="hidStrDayOld" value="<%=request("hidStrDayOld")%>">
                    <input type ="hidden" name="hidStrYearNew" value="<%=request("hidStrYearNew")%>">
					<input type ="hidden" name="hidStrMonthNew" value="<%=request("hidStrMonthNew")%>">
                    <input type ="hidden" name="hidStrDayNew" value="<%=request("hidStrDayNew")%>">
                    
                    <input type="hidden" name="selMenuBunrui1" value="<% = Request("selMenuBunrui1") %>">
                    <input type="hidden" name="selMenuBunrui2" value="<% = Request("selMenuBunrui2") %>">
                    <input type="hidden" name="selMenuGBunrui1" value="<% = Request("selMenuGBunrui1") %>">
                    <input type="hidden" name="selMenuGBunrui2" value="<% = Request("selMenuGBunrui2") %>">
                    <input type="hidden" name="radBunrui" value="<% = Request("radBunrui") %>">
					<input type="hidden" name="hidRecipe" value="<% = Request("hidRecipe") %>">
					<input type="hidden" name="hidRecipeNew" value="<% = Request("hidRecipeNew") %>">
                   
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
				<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
					<input type="hidden" name="hidCommandPhase">
					<input type="hidden" name="selHyoujiKensuList"></form>
				</center>
			</td></tr></table>
		</body>
		</html>
		<%
		'データベース接続解除
'		call cfCloseDatabase
		exit function
	end if
	'データベース接続解除
'	call cfCloseDatabase
	afTourokuChk = true
	
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: afKoushinChk
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2012/04/18 Rev 12.04.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************

on error resume next

	afKoushinChk = false
	
'	if cfConnectDatabase=false then
'		call asErrorHTML
'		exit function
'	end if
	
	'データ削除チェック
	xStr ="SELECT ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & Request("selGyotaiCd") & " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "' "
	objRS.Open xStr,objConn,3

	if err<>0 then
		Call csOutputLogTxt(err.number, "afKoushinChk(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf300")
		call asErrorHTML
		exit function
	end if

	if objRS.EOF then
		%>
		<body onload="CommandRedrawNone();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>ﾒﾆｭｰｺｰﾄﾞ「<% = Request("txtMenuCd") %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
			<input type="hidden" name="hidCommandPhase">
			<input type="hidden" name="selHyoujiKensuList"></form>
		</td></tr></table>
		</body>
		</html>
		<%
		'データベース接続解除
'		call cfCloseDatabase
		exit function
	end if
	'データベース接続解除
'	call cfCloseDatabase

	afKoushinChk = true
	
end function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/14 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成
	%>
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong>データベースエラー<br>(管理者に問い合わせてください)</strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>

	<%
end sub
%>