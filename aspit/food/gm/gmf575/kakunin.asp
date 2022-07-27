<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: M_ﾒﾆｭｰのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*  更新履歴      : Rev 17.7.6 No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) by 藤本
'*                : Rev 19.9.2   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*                : Rev 22.7.22  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<STYLE type="text/css">
<!--
.vb { visibility: visible; } /* 表示する */ 
.hd { visibility: hidden; } /* 表示しない */ 
-->
</STYLE>
</head>

<%
	call csRoundNumber
	call cfFmtPoint
%>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
	
-->
</SCRIPT>

<%
	Dim agstrButtonNm			'フォームボタン名(value)
	Dim aglngKigyoCd			'企業CD
	Dim apGyotaiCd				'業態CD 
	Dim aglngTenpoCd			'店舗CD
	Dim apintBunruiSetteiKbnCd	'分類設定区分CD
	Dim apintBunruiSetteiKbnNm	'分類設定区分名	
	Dim apStrMenuBunruiCd1		'メニュー分類CD１
	Dim apStrMenuBunruiCd2		'メニュー分類CD２
	Dim apStrMenuBunruiNm1		'メニュー分類名称１
	Dim apStrMenuBunruiNm2		'メニュー分類名称２
    Dim apStrMenuCode           'メニューCD
	Dim apStrZeiNmOld			'税区分名称
	Dim apStrZeiNmNew			'新税区分名称
    Dim apStrZeiRitsuKubnNmOld  '消費税率区分名称
    Dim apStrZeiRitsuKubnNmNew  '新消費税率区分名称
	Dim apStrBunruiValue1		'メニュー分類１の取得値
	Dim apStrBunruiValue2		'メニュー分類２の取得値
	Dim apLngRecipePrice		'ﾚｼﾋﾟ原価
	Dim apLngRecipePriceNew		'新ﾚｼﾋﾟ原価	
	Dim apLngRecipePriceRitu	'ﾚｼﾋﾟ原価率
	Dim apLngRecipePriceRituNew	'新ﾚｼﾋﾟ原価率
    Dim apblnJissekiExistsFlg   '実績存在ﾌﾗｸﾞ
	
	Dim agstrVisible
	
	'メイン
	call Main
	
Sub Main()
on error resume next
Dim xIndx
 
	'セッションチェック
	if not cfSessionChk then exit sub
	aglngKigyoCd = Session("wk_ComCD")
	
	xStr = "SELECT 業態CD FROM M_店舗" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " AND 店舗CD = " & Request("selTenpoCd")
	
	Select Case cfGetSearchData(xStr,apGyotaiCd,true)
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	case SQL_DATA_NONE
		call asDisplayMsg(1)
		exit sub
	end select	
	
	aglngTenpoCd = Request("selTenpoCd")		'店舗CD
    apStrMenuCode = Request("txtMenuCd")        'ﾒﾆｭｰCD
	apintBunruiSetteiKbnCd = Request("radKeyKubn")'分類設定区分
	apStrZeiNmOld = Request("selZeiKubnOld")	'税区分名称
	apStrZeiNmNew = Request("selZeiKubnNew")	'新税区分名称
	agstrVisible = Request("hidVisible")
	
	
	If Request("hidRecipePrice") = "" Then'ﾚｼﾋﾟ原価
		apLngRecipePrice = 0		
	Else
		apLngRecipePrice = Request("hidRecipePrice")
	End If

	If Request("hidRecipePriceNew") = "" Then'新ﾚｼﾋﾟ原価	
		apLngRecipePriceNew = 0		
	Else
		apLngRecipePriceNew = Request("hidRecipePriceNew")		
	End If

	If Request("hidRecipePriceRitu") = "" Then	'ﾚｼﾋﾟ原価率
		apLngRecipePriceRitu = 0
	Else
		apLngRecipePriceRitu = Request("hidRecipePriceRitu")
	End If

	If Request("hidRecipePriceRituNew") = "" Then	'新ﾚｼﾋﾟ原価率
	apLngRecipePriceRituNew = 0
	Else
	apLngRecipePriceRituNew = Request("hidRecipePriceRituNew")
	End If
	
		

	if apintBunruiSetteiKbnCd = "1" Then
		apintBunruiSetteiKbnNm = "店舗"
		apStrBunruiValue1 = Request("selBunruiList11")
		apStrBunruiValue2 = Request("selBunruiList21")
	Else
		apintBunruiSetteiKbnNm = "共通"
		apStrBunruiValue1 = Request("selBunruiList12")
		apStrBunruiValue2 = Request("selBunruiList22")
	End If
	
    'ﾒﾆｭｰ分類名称１取得
    If LEFT(apStrBunruiValue1,8) = "NOSELECT" Then
        If apintBunruiSetteiKbnCd = 1 Then
            apStrMenuBunruiNm1 = "選択なし"
            apStrBunruiValue1 = "NOSELECT"
        Else
            apStrMenuBunruiNm1 = "共通分類に準ずる"
            apStrBunruiValue1 = "NOSELECT"
        End If
    Else

		'データベース接続
		if cfConnectDatabase=false then
			call asDisplayMsg(99)
			exit sub
		end if
    
        apStrMenuBunruiCd1 = Split(apStrBunruiValue1, ",")

		
  '      If apintBunruiSetteiKbnCd = 1 Then

			xStr = " SELECT 企業CD, ﾒﾆｭｰ分類名称" & _
				   " FROM M_ﾒﾆｭｰ分類" & _
				   " WHERE 企業CD= " & aglngKigyoCd & _
				   " AND ﾒﾆｭｰ分類区分=1" & _
				   " AND ﾒﾆｭｰ分類CD IN(" & apStrBunruiValue1 & ")" & _
				   " ORDER BY ﾒﾆｭｰ分類CD"
        

			objRS.Open xStr, objConn
			apStrMenuBunruiNm1 = ""
			Do Until objRS.EOF
				If apStrMenuBunruiNm1 = "" Then
					apStrMenuBunruiNm1 = apStrMenuBunruiNm1 + objRS("ﾒﾆｭｰ分類名称")
				Else
					apStrMenuBunruiNm1 = apStrMenuBunruiNm1 + "<BR>&nbsp;" + objRS("ﾒﾆｭｰ分類名称")
				End If
			    objRS.MoveNext
			Loop
			objRS.Close

 '       End If     
		'データベース接続解除
		Call cfCloseDatabase

    End If

    'ﾒﾆｭｰ分類名称２取得
    If LEFT(apStrBunruiValue2,8) = "NOSELECT" Then
        If apintBunruiSetteiKbnCd = 1 Then
            apStrMenuBunruiNm2 = "選択なし"
            apStrBunruiValue2 = "NOSELECT"
        Else
            apStrMenuBunruiNm2 = "共通分類に準ずる"
            apStrBunruiValue2 = "NOSELECT"
        End If
    Else
		'データベース接続
		if cfConnectDatabase=false then
			call asDisplayMsg(99)
			exit sub
		end if
    
        apStrMenuBunruiCd2 = Split(apStrBunruiValue2, ",")

		
  '      If apintBunruiSetteiKbnCd = 1 Then

			xStr = " SELECT 企業CD, ﾒﾆｭｰ分類名称" & _
				   " FROM M_ﾒﾆｭｰ分類" & _
				   " WHERE 企業CD= " & aglngKigyoCd & _
				   " AND ﾒﾆｭｰ分類区分=2" & _
				   " AND ﾒﾆｭｰ分類CD IN(" & apStrBunruiValue2 & ")" & _
				   " ORDER BY ﾒﾆｭｰ分類CD"
        

			objRS.Open xStr, objConn
			apStrMenuBunruiNm2 = ""
			Do Until objRS.EOF
				If apStrMenuBunruiNm2 = "" Then
					apStrMenuBunruiNm2 = apStrMenuBunruiNm2 + objRS("ﾒﾆｭｰ分類名称")
				Else
					apStrMenuBunruiNm2 = apStrMenuBunruiNm2 + "<BR>&nbsp;" + objRS("ﾒﾆｭｰ分類名称")
				End If
			    objRS.MoveNext
			Loop
			objRS.Close

 '       End If     
		'データベース接続解除
		Call cfCloseDatabase

    End If

	If Request("txtHachuReadOld") = "" OR Request("txtHachuReadOld") = Empty Then
		Request("txtHachuReadOld") = "0"
	End If

	If Request("txtHachuReadNew") = "" OR Request("txtHachuReadNew") = Empty Then
		Request("txtHachuReadNew") = "0"
	End If

	'税区分名称
	Select Case Request("selZeiKubnOld")
		Case 0
			apStrZeiNmOld = "外税"
		Case 1
			apStrZeiNmOld = "内税"
		Case 2
			apStrZeiNmOld = "非課税"
	End Select	

	'新税区分名称
	Select Case Request("selZeiKubnNew")
	
		Case 0
			apStrZeiNmNew = "外税"
		Case 1
			apStrZeiNmNew = "内税"
		Case 2
			apStrZeiNmNew = "非課税"
	End Select

	if request("hidStrYearNew") & "/" & request("hidStrMonthNew") & "/" & request("hidStrDayNew") = "/99/99" OR request("hidStrYearNew") & "/" & request("hidStrMonthNew") & "/" & request("hidStrDayNew") = "//" then
		apStrZeiNmNew = ""
    End If
    
    '消費税率区分名称
    if Request("radZeiRitsuKubnOld")="1" then
        apStrZeiRitsuKubnNmOld = "標準税率"
    else
        apStrZeiRitsuKubnNmOld = "軽減税率"
    end if
    
    '新消費税率区分名称
    select case Request("radZeiRitsuKubnNew")
    case "1"
        apStrZeiRitsuKubnNmNew = "標準税率"
    case "0"
        apStrZeiRitsuKubnNmNew = "軽減税率"
    case else
        apStrZeiRitsuKubnNmNew = ""
    end select

	if request("hidStrYearNew") & "/" & request("hidStrMonthNew") & "/" & request("hidStrDayNew") = "/99/99" OR request("hidStrYearNew") & "/" & request("hidStrMonthNew") & "/" & request("hidStrDayNew") = "//" then
		apStrZeiRitsuKubnNmNew = ""
    End If
    
    If Not afExistsMenuJisseki(apblnJissekiExistsFlg) Then
		Call asDisplayMsg(99)
		Exit Sub
    End If	

	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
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
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容を登録しますか？</font></center>
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidGyotaiCd" value="<% = apGyotaiCd %>">				
				
		<%
		agstrButtonNm = "登録"
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容で更新しますか？</font></center>
				<input type="hidden" name="hidPhase" value="1">
				<input type="hidden" name="hidGyotaiCd" value="<% = apGyotaiCd %>">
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
'*  更新履歴  : 2017.7.6 新規作成(No.17_035 店舗メニューマスタ削除機能の本部利用可(s-693)) by 藤本
'************************************************************************
           
    afExistsMenuJisseki = False

    '・レシピ存在チェック
    If Not afGetFlg_ExistsRecipe(aglngKigyoCd,aglngTenpoCd,apStrMenuCode,vJissekiExistFlg) Then
        Exit Function
    End If

    '・調理工程表存在チェック
    If Not vJissekiExistFlg Then
        If Not afGetFlg_ExistsChouriKoutei(aglngKigyoCd,aglngTenpoCd,apStrMenuCode,vJissekiExistFlg) Then
            Exit Function
        End If
    End If

    '・生産計画存在チェック
    If Not vJissekiExistFlg Then
        If Not afGetFlg_ExistsSeisanKeikaku(aglngKigyoCd,aglngTenpoCd,apStrMenuCode,vJissekiExistFlg) Then
            Exit Function
        End If
    End If

    '・生産実績存在チェック
    If Not vJissekiExistFlg Then
        If Not afGetFlg_ExistsSeisanJisseki(aglngKigyoCd,aglngTenpoCd,apStrMenuCode,vJissekiExistFlg) Then
            Exit Function
        End If
    End If

    '・売上出庫実績存在チェック
    If Not vJissekiExistFlg Then
        If Not afGetFlg_ExistsShukko(aglngKigyoCd,aglngTenpoCd,apStrMenuCode,vJissekiExistFlg) Then
            Exit Function
        End If
    End If

    afExistsMenuJisseki = True
End Function


Function afGetFlg_ExistsRecipe(vKigyoCode,vTenpoCode,vMenuCode,rMenuExistsFlg)
'************************************************************************
'*  関数名　　: afGetFlg_ExistsRecipe
'*  機能概要　: M_ﾚｼﾋﾟに該当ﾒﾆｭｰが存在するかどうかのフラグを取得する
'*  引数　　　: vKigyoCode : 企業CD
'*      　　　: vTenpoCode : 店舗CD
'*      　　　: vMenuCode  : ﾒﾆｭｰCD
'*      　　　: [!!ByRef!!]rMenuExistsFlg : 実績存在ﾌﾗｸﾞ
'*  戻り値　　: True:
'*  備考　　　:
'*  更新履歴  : 2017.7.6 新規作成(No.17_035 店舗メニューマスタ削除機能の本部利用可(s-693)) by 藤本
'************************************************************************
    Dim xSql
    Dim xTemp

    afGetFlg_ExistsRecipe = False

    xSql = ""
    xSql = xSql & " SELECT TOP 1 * "
    xSql = xSql & "   FROM M_店舗ﾚｼﾋﾟ WITH(NOLOCK) "
    xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
    xSql = xSql & "    AND 店舗CD = " & vTenpoCode
    xSql = xSql & "    AND ﾒﾆｭｰCD = '" & vMenuCode & "'"
    xSql = xSql & "    AND ﾒﾆｭｰ区分 = 0 "  '半製品以外の通常ﾒﾆｭｰ

	'検索データの取得
	select case cfGetSearchData(xSql,xTemp,True)
    Case SQL_SUCCESS
            rMenuExistsFlg = True
	Case SQL_DATA_NONE
            rMenuExistsFlg = False
	Case Else
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "Main(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf575")
		call asDisplayMsg(99)
		Exit Function
	End Select

    afGetFlg_ExistsRecipe = True

End Function


Function afGetFlg_ExistsChouriKoutei(vKigyoCode,vTenpoCode,vMenuCode,rMenuExistsFlg)
'************************************************************************
'*  関数名　　: afGetFlg_ExistsChouriKoutei
'*  機能概要　: C_調理工程表に該当ﾒﾆｭｰが存在するかどうかのフラグを取得する
'*  引数　　　: vKigyoCode : 企業CD
'*      　　　: vTenpoCode : 店舗CD
'*      　　　: vMenuCode  : ﾒﾆｭｰCD
'*      　　　: [!!ByRef!!]rMenuExistsFlg : 実績存在ﾌﾗｸﾞ
'*  戻り値　　: True:
'*  備考　　　:
'*  更新履歴  : 2017.7.6 新規作成(No.17_035 店舗メニューマスタ削除機能の本部利用可(s-693)) by 藤本
'************************************************************************
    Dim xSql
    Dim xTemp

    afGetFlg_ExistsChouriKoutei = False

    xSql = ""
    xSql = xSql & " SELECT TOP 1 * "
    xSql = xSql & "   FROM C_調理工程表 WITH(NOLOCK) "
    xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
    xSql = xSql & "    AND 店舗CD = " & vTenpoCode
    xSql = xSql & "    AND ﾒﾆｭｰCD = '" & vMenuCode & "'"
    xSql = xSql & "    AND ﾒﾆｭｰ区分 = 0 "  '半製品以外の通常ﾒﾆｭｰ

	'検索データの取得
	select case cfGetSearchData(xSql,xTemp,True)
    Case SQL_SUCCESS
            rMenuExistsFlg = True
	Case SQL_DATA_NONE
            rMenuExistsFlg = False
	Case Else
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "Main(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf575")
		call asDisplayMsg(99)
		Exit Function
	End Select

    afGetFlg_ExistsChouriKoutei = True

End Function


Function afGetFlg_ExistsSeisanKeikaku(vKigyoCode,vTenpoCode,vMenuCode,rMenuExistsFlg)
'************************************************************************
'*  関数名　　: afGetFlg_ExistsSeisanKeikaku
'*  機能概要　: C_日別生産計画Fに該当ﾒﾆｭｰが存在するかどうかのフラグを取得する
'*  引数　　　: vKigyoCode : 企業CD
'*      　　　: vTenpoCode : 店舗CD
'*      　　　: vMenuCode  : ﾒﾆｭｰCD
'*      　　　: [!!ByRef!!]rMenuExistsFlg : 実績存在ﾌﾗｸﾞ
'*  戻り値　　: True:
'*  備考　　　:
'*  更新履歴  : 2017.7.6 新規作成(No.17_035 店舗メニューマスタ削除機能の本部利用可(s-693)) by 藤本
'************************************************************************
    Dim xSql
    Dim xTemp

    afGetFlg_ExistsSeisanKeikaku = False

    xSql = ""
    xSql = xSql & " SELECT TOP 1 * "
    xSql = xSql & "   FROM C_日別生産計画F WITH(NOLOCK) "
    xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
    xSql = xSql & "    AND 店舗CD = " & vTenpoCode
    xSql = xSql & "    AND ﾒﾆｭｰCD = '" & vMenuCode & "'"

	'検索データの取得
	select case cfGetSearchData(xSql,xTemp,True)
    Case SQL_SUCCESS
            rMenuExistsFlg = True
	Case SQL_DATA_NONE
            rMenuExistsFlg = False
	Case Else
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "Main(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf575")
		call asDisplayMsg(99)
		Exit Function
	End Select

    afGetFlg_ExistsSeisanKeikaku = True

End Function


Function afGetFlg_ExistsSeisanJisseki(vKigyoCode,vTenpoCode,vMenuCode,rMenuExistsFlg)
'************************************************************************
'*  関数名　　: afGetFlg_ExistsSeisanKeikaku
'*  機能概要　: C_日別生産実績Fに該当ﾒﾆｭｰが存在するかどうかのフラグを取得する
'*  引数　　　: vKigyoCode : 企業CD
'*      　　　: vTenpoCode : 店舗CD
'*      　　　: vMenuCode  : ﾒﾆｭｰCD
'*      　　　: [!!ByRef!!]rMenuExistsFlg : 実績存在ﾌﾗｸﾞ
'*  戻り値　　: True:
'*  備考　　　:
'*  更新履歴  : 2017.7.6 新規作成(No.17_035 店舗メニューマスタ削除機能の本部利用可(s-693)) by 藤本
'************************************************************************
    Dim xSql
    Dim xTemp

    afGetFlg_ExistsSeisanJisseki = False

    xSql = ""
    xSql = xSql & " SELECT TOP 1 * "
    xSql = xSql & "   FROM C_日別生産実績F WITH(NOLOCK) "
    xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
    xSql = xSql & "    AND 店舗CD = " & vTenpoCode
    xSql = xSql & "    AND ﾒﾆｭｰCD = '" & vMenuCode & "'"

	'検索データの取得
	select case cfGetSearchData(xSql,xTemp,True)
    Case SQL_SUCCESS
            rMenuExistsFlg = True
	Case SQL_DATA_NONE
            rMenuExistsFlg = False
	Case Else
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "Main(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf575")
		call asDisplayMsg(99)
		Exit Function
	End Select

    afGetFlg_ExistsSeisanJisseki = True

End Function


Function afGetFlg_ExistsShukko(vKigyoCode,vTenpoCode,vMenuCode,rMenuExistsFlg)
'************************************************************************
'*  関数名　　: afGetFlg_ExistsSeisanKeikaku
'*  機能概要　: G_出庫Fに該当ﾒﾆｭｰが存在するかどうかのフラグを取得する
'*  引数　　　: vKigyoCode : 企業CD
'*      　　　: vTenpoCode : 店舗CD
'*      　　　: vMenuCode  : ﾒﾆｭｰCD
'*      　　　: [!!ByRef!!]rMenuExistsFlg : 実績存在ﾌﾗｸﾞ
'*  戻り値　　: True:
'*  備考　　　:
'*  更新履歴  : 2017.7.6 新規作成(No.17_035 店舗メニューマスタ削除機能の本部利用可(s-693)) by 藤本
'************************************************************************
    Dim xSql
    Dim xTemp

    afGetFlg_ExistsShukko = False

    xSql = ""
    xSql = xSql & " SELECT TOP 1 * "
    xSql = xSql & "   FROM G_出庫F WITH(NOLOCK) "
    xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
    xSql = xSql & "    AND 店舗CD = " & vTenpoCode
    xSql = xSql & "    AND ﾒﾆｭｰCD = '" & vMenuCode & "'"
    xSql = xSql & "    AND 出庫区分 = 0 "  '0:売上出庫

	'検索データの取得
	select case cfGetSearchData(xSql,xTemp,True)
    Case SQL_SUCCESS
            rMenuExistsFlg = True
	Case SQL_DATA_NONE
            rMenuExistsFlg = False
	Case Else
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "Main(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf575")
		call asDisplayMsg(99)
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
'*  更新履歴　: 2013/07/16		　 原価・桁数変更対応 by 原田
'*            : Rev 17.7.6   No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) by 藤本
'*            ; Rev 19.9.2   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*            : Rev 22.7.22  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
'************************************************************************

	Dim agblnResultFlg      '検索結果フラグ
    Dim xExecuteButtonDisable  '削除ボタンの活性/非活性

    '削除確認時、もし実績が存在しているﾒﾆｭｰであれば削除できないようにする
    If Request("hidPhase") = 7 And apblnJissekiExistsFlg Then
        xExecuteButtonDisable = " disabled "
    Else
        xExecuteButtonDisable = ""
    End If
    
	'HTML作成
%>
	<table align="center" border="1" cellpadding="1" cellSpacing="1" width="510px" HEIGHT="26px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="4">&nbsp;<label><% = Request("selTenpoCd") %></label>
			<input type="hidden" name="selTenpoCd" value="<% = Request("selTenpoCd") %>"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="4">&nbsp;<label><% = Request("hidTenpoNm") %></label>
			<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="4">&nbsp;<label><% = Request("txtMenuCd") %></label>
			<input type="hidden" name="txtMenuCd" value="<% = Request("txtMenuCd") %>"></td></tr>		
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">分類設定区分</font></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="4">&nbsp;<label><% = apintBunruiSetteiKbnNm %></label>
			<input type="hidden" name="radKeyKubn" value="<% = apintBunruiSetteiKbnCd %>"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ分類1</font></td>
		<td  height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="4">&nbsp;<label><% = apStrMenuBunruiNm1 %></label>
			<input type="hidden" name="selBunruiList11" value="<% = apStrBunruiValue1 %>"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ分類2</font></td>
		<td  height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="4">&nbsp;<label><% = apStrMenuBunruiNm2 %></label>
			<input type="hidden" name="selBunruiList21" value="<% = apStrBunruiValue2 %>"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">販売チャネル</font></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="4">&nbsp;<label><% = Request("hidHanbaichNm") %></label>
            <input type="hidden" name="hidHanbaichCd" value="<% = Request("hidHanbaichCd") %>"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">包材代</font></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="4">&nbsp;<label><% = Request("txtHouzaidai") %></label>
            <input type="hidden" name="txtHouzaidai" value="<% = Request("txtHouzaidai") %>"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了日</font></td>
		<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="4">
			<%if request("hidEndYear") & "/" & request("hidEndMonth") & "/" & request("hidEndDay") = "/99/99" then%>
			&nbsp
			<%else%>
				<%=request("hidEndYear") & "/" & request("hidEndMonth") & "/" & request("hidEndDay")%>
			<%end if%>
			<input type ="hidden" name="hidEndYear" value="<%=request("hidEndYear")%>">
			<input type ="hidden" name="hidEndMonth" value="<%=request("hidEndMonth")%>">
            <input type ="hidden" name="hidEndDay" value="<%=request("hidEndDay")%>">
          </td></tr>
    <tr>
		   <td noWrap width="110px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp</td>
		   <td width="50%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" colspan="2"><font color="white">現情報</font></td>
		   <td width="50%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" colspan="2"><font color="white">新情報</font></td>
		   
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">予約日</font></td>
		<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<%if request("hidStrYearOld") & "/" & request("hidStrMonthOld") & "/" & request("hidStrDayOld") = "/99/99" then%>
			&nbsp
			<%else%>
				<%=request("hidStrYearOld") & "/" & request("hidStrMonthOld") & "/" & request("hidStrDayOld")%>
			<%end if%>
			<input type ="hidden" name="hidStrYearOld" value="<%=request("hidStrYearOld")%>">
			<input type ="hidden" name="hidStrMonthOld" value="<%=request("hidStrMonthOld")%>">
            <input type ="hidden" name="hidStrDayOld" value="<%=request("hidStrDayOld")%>">
        <td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<%if request("hidStrYearNew") & "/" & request("hidStrMonthNew") & "/" & request("hidStrDayNew") = "/99/99" OR request("hidStrYearNew") & "/" & request("hidStrMonthNew") & "/" & request("hidStrDayNew") = "//" then%>
			&nbsp
			<%else%>
				<%=request("hidStrYearNew") & "/" & request("hidStrMonthNew") & "/" & request("hidStrDayNew")%>
			<%end if%>
			<input type ="hidden" name="hidStrYearNew" value="<%=request("hidStrYearNew")%>">
			<input type ="hidden" name="hidStrMonthNew" value="<%=request("hidStrMonthNew")%>">
            <input type ="hidden" name="hidStrDayNew" value="<%=request("hidStrDayNew")%>"></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ名称</font></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = Request("hidMenuNmOld") %></label>
			<input type="hidden" name="hidMenuNmOld" value="<% = Request("hidMenuNmOld") %>"></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = Request("hidMenuNmNew") %></label>
			<input type="hidden" name="hidMenuNmNew" value="<% = Request("hidMenuNmNew") %>"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門名称</font></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = Request("hidBumonNmOld") %></label>
			<input type="hidden" name="selBumonCdOld" value="<% = Request("selBumonCdOld") %>"></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;
		<%if Request("selBumonCdNew") <> "NOSELECT" AND Request("hidBumonNmNew") <> "選択なし" then%>
				<label><% = Request("hidBumonNmNew") %></label>
		<%end if%>
		<input type="hidden" name="selBumonCdNew" value="<% = Request("selBumonCdNew") %>"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注リードタイム</font></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2" >&nbsp;<label><% =Request("txtHachuReadOld")%></label>
			<input type="hidden" name="txtHachuReadOld" value="<% = Request("txtHachuReadOld") %>"></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2" >&nbsp;<label><% =Request("txtHachuReadNew")%></label>
			<input type="hidden" name="txtHachuReadNew" value="<% = Request("txtHachuReadNew") %>"></td></tr>
	<tr>
		<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">売価</font></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = formatnumber(Request("txtBaikaOld"),0,-1,0,-1) %></label>
			<input type="hidden" name="txtBaikaOld" value="<% = Request("txtBaikaOld") %>"></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;
		<%if Request("txtBaikaNew") <> "" then%>
			<label><% = formatnumber(Request("txtBaikaNew"),0,-1,0,-1) %></label>
		<%end if%>
			<input type="hidden" name="txtBaikaNew" value="<% = Request("txtBaikaNew") %>"></td></tr>
	<tr>
		<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">原価</font></td>
		<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"colspan="2">&nbsp;<label><% = formatnumber(Request("txtGenkaOld"),2,-1,0,-1) %></label>
			<input type="hidden" name="txtGenkaOld" value="<% = Request("txtGenkaOld") %>"><!--</td>			
			
		<td width="100px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" style="text-align:right"><label <%=agstrVisible%>><%=formatnumber(apLngRecipePrice,0,-1,0,-1)%></label>-->
			<input type="hidden" name="hidRecipePrice" value="<% = apLngRecipePrice %>"></td>
		<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
		<%if Request("txtGenkaNew") <> "" then%>
			<label><% = formatnumber(Request("txtGenkaNew"),2,-1,0,-1) %></label>
		<%end if%>	
			<input type="hidden" name="txtGenkaNew" value="<% = Request("txtGenkaNew") %>"><!--</td>
		<td width="100px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" style="text-align:right"><label <%=agstrVisible%>><%=formatnumber(apLngRecipePriceNew,0,-1,0,-1)%></label>-->
			<input type="hidden" name="hidRecipePriceNew" value="<% = apLngRecipePriceNew %>"></td></tr>
	<tr>
		<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">原価率</font></td>
		
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"colspan="2">&nbsp;<label><% = formatnumber(Request("txtGenkaRateOld"),2,-1,0,-1) %></label>
			<input type="hidden" name="txtGenkaRateOld" value="<% = Request("txtGenkaRateOld") %>"><!--</td>
		
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" style="text-align:right">&nbsp;<label id="idRecipePriceRitu" <%=agstrVisible%>><%=formatnumber(apLngRecipePriceRitu,2,-1,0,-1)%></label>-->
			<input type="hidden" name="hidRecipePriceRitu" value="<% = apLngRecipePriceRitu %>"><!--</td>-->
		</td>
		
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
		<%if Request("txtGenkaRateNew") <> "" then%>
			<label><% = formatnumber(Request("txtGenkaRateNew"),2,-1,0,-1) %></label>
		<%end if%>
			<input type="hidden" name="txtGenkaRateNew" value="<% = Request("txtGenkaRateNew") %>"><!--</td>
		
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" style="text-align:right">&nbsp;<label id="idRecipePriceRituNew" <%=agstrVisible%>><%=formatnumber(apLngRecipePriceRituNew,2,-1,0,-1)%></label>-->
		<input type="hidden" name="hidRecipePriceRituNew" value="<% = apLngRecipePriceRituNew %>"></td></tr>
	
	<tr>
		<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税区分</font></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2" >&nbsp;<label><% = apStrZeiNmOld %></label>
			<input type="hidden" name="selZeiKubnOld" value="<% = Request("selZeiKubnOld")	 %>"></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2" >&nbsp;<label><% = apStrZeiNmNew %></label>
			<input type="hidden" name="selZeiKubnNew" value="<% = Request("selZeiKubnNew") %>"></td></tr>	
	<tr>
		<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税率区分</font></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2" >&nbsp;<label><% = apStrZeiRitsuKubnNmOld %></label>
		<input type="hidden" name="radZeiRitsuKubnOld" value="<% = Request("radZeiRitsuKubnOld") %>"></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2" >&nbsp;<label><% = apStrZeiRitsuKubnNmNew %></label>
		<input type="hidden" name="radZeiRitsuKubnNew" value="<% = Request("radZeiRitsuKubnNew") %>"></td></tr>
	</table>
	<p>
	<table align="center" border="0" cellPadding="1" cellSpacing="1" width="350px">
	<tr>
		<td NOWRAP align="center">
			<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(frmKoushin.hidHanbaichCd.value == 'NOSELECT'){frmKoushin.hidHanbaichCd.value=0;};
                                                                                                              frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="btnKakunin"  <% = xExecuteButtonDisable %></td>
		<td NOWRAP align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn"></td></tr>
	</table>
	</form>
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
'*  更新履歴　: 2001/09/13 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2012/04/18 Rev 12.4.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*  更新履歴  : Rev 17.7.6 No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) by 藤本
'************************************************************************

on error resume next

	afTourokuChk = false
	
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if
	
	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰCD FROM M_店舗ﾒﾆｭｰ" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & Request("selTenpoCd") 
	xStr = xStr & " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "' "
	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
		exit function
	end if

	if objRS.EOF then
		afTourokuChk = true
	else
		call asDisplayMsg(1)
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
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
'*  更新履歴　: 2001/09/13 Ver 001 版数を001とする  by 山村
'************************************************************************

on error resume next

	afKoushinChk = false
	
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if
	
	'データ削除チェック
	xStr ="SELECT ﾒﾆｭｰCD FROM M_店舗ﾒﾆｭｰ" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & Request("selTenpoCd") 
	xStr = xStr & " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "' "
	objRS.Open xStr,objConn
	if err<>0 then
		call asDisplayMsg(99)
		exit function
	end if

	if objRS.EOF then
		call asDisplayMsg(2)
		exit function
	else
		afKoushinChk = true
	end if
	'データベース接続解除
	call cfCloseDatabase
	
end function
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/13 Ver 001 版数を001とする  by 山村
'*            : Rev 22.7.22  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水       
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "メニューコード「" & Request("txtMenuCd") & "」は、すでに登録済みです"
	case 2
		apstrMsg = "メニューコード「" & Request("txtMenuCd") & "」は、すでにデータが削除されています"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
%>
	
<body>
	<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font>
			</center>
<%
	if apintMsgCd=1 then
%>
			<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmMeisai">
				<input type="hidden" name="hidPhase" value="4">
				<input type="hidden" name="hidGyotaiCd" value="<% = apGyotaiCd %>">
				<input type="hidden" name="selTenpoCd" value="<% = Request("selTenpoCd") %>">
				<input type="hidden" name="txtMenuCd" value="<% = Request("txtMenuCd") %>">
				<input type="hidden" name="radKeyKubn" value="<% = apintBunruiSetteiKbnCd %>">
				<input type="hidden" name="selBunruiList11" value="<% = Request("selBunruiList11") %>">
				<input type="hidden" name="selBunruiList21" value="<% = Request("selBunruiList21") %>">
				<input type="hidden" name="selBunruiList12" value="<% = Request("selBunruiList12") %>">
				<input type="hidden" name="selBunruiList22" value="<% = Request("selBunruiList22") %>">
				<input type="hidden" name="hidRecipePrice" value="<% = Request("hidRecipePrice") %>">
				<input type="hidden" name="hidRecipePriceNew" value="<% = Request("hidRecipePriceNew") %>">
				<input type="hidden" name="hidRecipePriceRitu" value="<% = Request("hidRecipePriceRitu") %>">
				<input type="hidden" name="hidRecipePriceRituNew" value="<% = Request("hidRecipePriceRituNew") %>">
                <input type="hidden" name="hidHanbaichCd" value="<% = Request("hidHanbaichCd") %>">
                <input type="hidden" name="hidHouzaidai" value="<% = Request("hidHouzaidai") %>">
				
				<input type="hidden" name="hidMenuNmOld" value="<% = Request("hidMenuNmOld") %>">
				<input type="hidden" name="txtHachuReadOld" value="<% = Request("txtHachuReadOld") %>">
				<input type="hidden" name="txtBaikaOld" value="<% = Request("txtBaikaOld") %>">
				<input type="hidden" name="selBumonCdOld" value="<% = Request("selBumonCdOld") %>">
				<input type="hidden" name="txtGenkaOld" value="<% = Request("txtGenkaOld") %>">
				<input type="hidden" name="txtGenkaRateOld" value="<% = Request("txtGenkaRateOld") %>">
				<input type="hidden" name="selZeiKubnOld" value="<% = Request("selZeiKubnOld") %>">
				
				<input type="hidden" name="hidMenuNmNew" value="<% = Request("hidMenuNmNew") %>">
				<input type="hidden" name="txtHachuReadNew" value="<% = Request("txtHachuReadNew") %>">
				<input type="hidden" name="txtBaikaNew" value="<% = Request("txtBaikaNew") %>">
				<input type="hidden" name="selBumonCdNew" value="<% = Request("selBumonCdNew") %>">
				<input type="hidden" name="txtGenkaNew" value="<% = Request("txtGenkaNew") %>">
				<input type="hidden" name="txtGenkaRateNew" value="<% = Request("txtGenkaRateNew") %>">
				<input type="hidden" name="selZeiKubnNew" value="<% = Request("selZeiKubnNew") %>">
				
				<input type ="hidden" name="hidEndYear" value="<%=request("hidEndYear")%>">
				<input type ="hidden" name="hidEndMonth" value="<%=request("hidEndMonth")%>">
                <input type ="hidden" name="hidEndDay" value="<%=request("hidEndDay")%>">
				<input type ="hidden" name="hidStrYearOld" value="<%=request("hidStrYearOld")%>">
				<input type ="hidden" name="hidStrMonthOld" value="<%=request("hidStrMonthOld")%>">
                <input type ="hidden" name="hidStrDayOld" value="<%=request("hidStrDayOld")%>">
                <input type ="hidden" name="hidStrYearNew" value="<%=request("hidStrYearNew")%>">
				<input type ="hidden" name="hidStrMonthNew" value="<%=request("hidStrMonthNew")%>">
                <input type ="hidden" name="hidStrDayNew" value="<%=request("hidStrDayNew")%>">
                    
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
			<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
				<input type="hidden" name="hidCommandPhase">
				<input type="hidden" name="selHyoujiKensuList"></form>
<%	
	end if
%>
		</td></tr>
	</table>
</body>
	
</html>
<% 

End sub
%>

