<!-- Rev12.11.6 include.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■定数宣言
	'検索条件インデックス
	Const P_CON_JYOKEN_ID                  = 0	'検索ID
	Const P_CON_JYOKEN_MITUMORINUM_FROM    = 1	'見積書番号From
	Const P_CON_JYOKEN_MITUMORINUM_TO      = 2	'見積書番号To
	Const P_CON_JYOKEN_MITUMORINUM_KUBUN   = 3	'見積書番号区分
	Const P_CON_JYOKEN_MITUMORITANTO_KUBUN = 4	'見積担当者区分
	Const P_CON_JYOKEN_MITUMORITANTO_CODE  = 5	'見積担当者ｺｰﾄﾞ
	Const P_CON_JYOKEN_MITUMORITANTO_NAME  = 6	'見積担当者名
	Const P_CON_JYOKEN_RYOHANTEN_CODE      = 7	'量販店ｺｰﾄﾞ
	Const P_CON_JYOKEN_RYOHANTEN_NAME      = 8	'量販店名
	Const P_CON_JYOKEN_TOKUISAKI_CODE      = 9	'得意先ｺｰﾄﾞ
	Const P_CON_JYOKEN_TOKUISAKI_NAME      = 10	'得意先名
	Const P_CON_JYOKEN_TEISHUTUDATE_FROM   = 11	'提出日From
	Const P_CON_JYOKEN_TEISHUTUDATE_TO     = 12	'提出日To
	Const P_CON_JYOKEN_H_KEYWORD_NAME      = 13	'ﾍｯﾀﾞｷｰﾜｰﾄﾞ
	Const P_CON_JYOKEN_H_KEYWORD_KUBUN     = 14	'ﾍｯﾀﾞｷｰﾜｰﾄﾞ区分
	Const P_CON_JYOKEN_HAKKOU_KUBUN        = 15	'発行区分
	Const P_CON_JYOKEN_KKSHNCODE_FROM      = 16	'KK商品コードFrom
	Const P_CON_JYOKEN_KKSHNCODE_TO        = 17	'KK商品コードTo
	Const P_CON_JYOKEN_KKSHNCODE_KUBUN     = 18	'KK商品コード区分
	Const P_CON_JYOKEN_JANCODE_FROM        = 19	'JANコードFrom
	Const P_CON_JYOKEN_JANCODE_TO          = 20	'JANコードTo
	Const P_CON_JYOKEN_JANCODE_KUBUN       = 21	'JANコード区分
	Const P_CON_JYOKEN_JICODE_FROM         = 22	'JIコードFrom
	Const P_CON_JYOKEN_JICODE_TO           = 23	'JIコードTo
	Const P_CON_JYOKEN_JICODE_KUBUN        = 24	'JIコード区分
	Const P_CON_JYOKEN_SHNNM               = 25	'商品名称
	Const P_CON_JYOKEN_SHNNM_KUBUN         = 26	'商品名称区分
	Const P_CON_JYOKEN_KIKAKU              = 27	'規格
	Const P_CON_JYOKEN_KIKAKU_KUBUN        = 28	'規格区分
	Const P_CON_JYOKEN_JANMKCODE           = 29	'JANメーカーコード
	Const P_CON_JYOKEN_JANMKNAME           = 30	'JANメーカー名
	Const P_CON_JYOKEN_JANMKNAME_KUBUN     = 31	'JANメーカー名区分
	Const P_CON_JYOKEN_MKCODE              = 32	'メーカーコード
	Const P_CON_JYOKEN_MKNAME              = 33	'メーカー名
	Const P_CON_JYOKEN_MKNAME_KUBUN        = 34	'メーカー名区分
	Const P_CON_JYOKEN_SHIIRESAKICODE      = 35	'仕入先コード
	Const P_CON_JYOKEN_SHIIRESAKINAME      = 36	'仕入先名
	Const P_CON_JYOKEN_SHIIRESAKI_KUBUN    = 37	'仕入先区分
	Const P_CON_JYOKEN_M_KEYWORD_NAME      = 38	'明細キーワード
	Const P_CON_JYOKEN_M_KEYWORD_KUBUN     = 39	'明細キーワード区分
	Const P_CON_JYOKEN_SAIYO               = 40	'採用

	
	'■変数宣言
	'ワークの検索条件保持配列
	' 列0 : 入力条件
	Dim apintJyoken_WorkJyokenCnt
	Dim aparrJyoken_WorkJyokenTbl()
	
%>

<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="jyoken_A1_01_MitumoriNumber.asp"-->
<!--#INCLUDE FILE="jyoken_A1_02_MitumoriTantoChk.asp"-->
<!--#INCLUDE FILE="jyoken_A1_03_MitumoriTantoCode.asp"-->
<!--#INCLUDE FILE="jyoken_A1_04_MitumoriTantoName.asp"-->
<!--#INCLUDE FILE="jyoken_A1_05_RyohantenCode.asp"-->
<!--#INCLUDE FILE="jyoken_A1_06_RyohantenName.asp"-->
<!--#INCLUDE FILE="jyoken_A1_07_TokuisakiCode.asp"-->
<!--#INCLUDE FILE="jyoken_A1_08_TokuisakiName.asp"-->
<!--#INCLUDE FILE="jyoken_A1_09_Gyotai.asp"-->
<!--#INCLUDE FILE="jyoken_A1_10_TeishutuDate.asp"-->
<!--#INCLUDE FILE="jyoken_A1_11_HKeyWord.asp"-->
<!--#INCLUDE FILE="jyoken_A1_12_HakkouKbn.asp"-->

<!--#INCLUDE FILE="jyoken_A2_01_KKShnCode.asp"-->
<!--#INCLUDE FILE="jyoken_A2_02_JANCode.asp"-->
<!--#INCLUDE FILE="jyoken_A2_03_JICode.asp"-->
<!--#INCLUDE FILE="jyoken_A2_04_ShnName.asp"-->
<!--#INCLUDE FILE="jyoken_A2_05_Kikaku.asp"-->
<!--#INCLUDE FILE="jyoken_A2_06_JanMakerCode.asp"-->
<!--#INCLUDE FILE="jyoken_A2_07_JanMakerName.asp"-->
<!--#INCLUDE FILE="jyoken_A2_08_MakerCode.asp"-->
<!--#INCLUDE FILE="jyoken_A2_09_MakerName.asp"-->
<!--#INCLUDE FILE="jyoken_A2_10_ShiiresakiCode.asp"-->
<!--#INCLUDE FILE="jyoken_A2_11_ShiiresakiName.asp"-->
<!--#INCLUDE FILE="jyoken_A2_12_MKeyWord.asp"-->
<!--#INCLUDE FILE="jyoken_A2_13_Saiyo.asp"-->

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
	If afInitialize_Jyoken_MitumoriNumber()    = False Then Exit Function
	If afInitialize_Jyoken_MitumoriTantoChk()  = False Then Exit Function
	If afInitialize_Jyoken_MitumoriTantoCode() = False Then Exit Function
	If afInitialize_Jyoken_MitumoriTantoName() = False Then Exit Function
	If afInitialize_Jyoken_RyohantenCode()     = False Then Exit Function
	If afInitialize_Jyoken_RyohantenName()     = False Then Exit Function
	If afInitialize_Jyoken_TokuisakiCode()     = False Then Exit Function
	If afInitialize_Jyoken_TokuisakiName()     = False Then Exit Function
	If afInitialize_Jyoken_Gyotai()            = False Then Exit Function
	If afInitialize_Jyoken_TeishutuDate()      = False Then Exit Function
	If afInitialize_Jyoken_HKeyWord()          = False Then Exit Function
	If afInitialize_Jyoken_HakkouKbn()         = False Then Exit Function

	'A2
	If afInitialize_Jyoken_KKShnCode()         = False Then Exit Function
	If afInitialize_Jyoken_JANCode()           = False Then Exit Function
	If afInitialize_Jyoken_JICode()            = False Then Exit Function
	If afInitialize_Jyoken_ShnName()           = False Then Exit Function
	If afInitialize_Jyoken_Kikaku()            = False Then Exit Function
	If afInitialize_Jyoken_JanMakerCode()      = False Then Exit Function
	If afInitialize_Jyoken_JanMakerName()      = False Then Exit Function
	If afInitialize_Jyoken_MakerCode()         = False Then Exit Function
	If afInitialize_Jyoken_MakerName()         = False Then Exit Function
	If afInitialize_Jyoken_ShiiresakiCode()    = False Then Exit Function
	If afInitialize_Jyoken_ShiiresakiName()    = False Then Exit Function
	If afInitialize_Jyoken_MKeyWord()          = False Then Exit Function
	If afInitialize_Jyoken_Saiyo()             = False Then Exit Function

	
	'入力対象となる検索インデックスの既存データを削除
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WUR_K_見積検索条件"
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
	
On Error Resume Next
	
	afRegistWorkJyoken = False
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'--------------------------------------------------------
	' ① 『WUR_K_見積検索条件』の登録
	'--------------------------------------------------------
	'DELETE
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WUR_K_見積検索条件"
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
	xSql = xSql & "INSERT INTO WUR_K_見積検索条件"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 検索ID"
	xSql = xSql & "     , 見積書番号From"
	xSql = xSql & "     , 見積書番号To"
	xSql = xSql & "     , 見積書番号区分"
	xSql = xSql & "     , 見積担当者区分"
	xSql = xSql & "     , 見積担当者ｺｰﾄﾞ"
	xSql = xSql & "     , 見積担当者名"
	xSql = xSql & "     , 量販店ｺｰﾄﾞ"
	xSql = xSql & "     , 量販店名"
	xSql = xSql & "     , 得意先ｺｰﾄﾞ"
	xSql = xSql & "     , 得意先名"
	xSql = xSql & "     , 提出日From"
	xSql = xSql & "     , 提出日To"
	xSql = xSql & "     , ﾍｯﾀﾞｷｰﾜｰﾄﾞ"
	xSql = xSql & "     , ﾍｯﾀﾞｷｰﾜｰﾄﾞ区分"
	xSql = xSql & "     , 発行区分"
	xSql = xSql & "     , KK商品コードFrom"
	xSql = xSql & "     , KK商品コードTo"
	xSql = xSql & "     , KK商品コード区分"
	xSql = xSql & "     , JANコードFrom"
	xSql = xSql & "     , JANコードTo"
	xSql = xSql & "     , JANコード区分"
	xSql = xSql & "     , JIコードFrom"
	xSql = xSql & "     , JIコードTo"
	xSql = xSql & "     , JIコード区分"
	xSql = xSql & "     , 商品名称"
	xSql = xSql & "     , 商品名称区分"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 規格区分"
	xSql = xSql & "     , JANメーカーコード"
	xSql = xSql & "     , JANメーカー名"
	xSql = xSql & "     , JANメーカー区分"
	xSql = xSql & "     , メーカーコード"
	xSql = xSql & "     , メーカー名"
	xSql = xSql & "     , メーカー区分"
	xSql = xSql & "     , 仕入先コード"
	xSql = xSql & "     , 仕入先名"
	xSql = xSql & "     , 仕入先区分"
	xSql = xSql & "     , 明細キーワード"
	xSql = xSql & "     , 明細キーワード区分"
	xSql = xSql & "     , 採用"
	xSql = xSql & ") VALUES ("
	xSql = xSql & "       '" & xSessionId & "'"
	xSql = xSql & "     , '" & xWorkDateTime & "'"
	xSql = xSql & "     ,  " & xJyokenId
	xSql = xSql & "     , '" & Trim(CStr(Request("hidMitumoriNumberFrom"))) & "'"	'積書番号From
	xSql = xSql & "     , '" & Trim(CStr(Request("hidMitumoriNumberTo"))) & "'"		'見積書番号To
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidMitumoriNumberKubun")))		'見積書番号区分
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidIncMitumoriTantoChk")))		'見積担当者チェック
	xSql = xSql & "     , '" & Trim(CStr(Request("hidMitumoriTantoCode"))) & "'"	'見積担当者ｺｰﾄﾞ
	xSql = xSql & "     , '" & Trim(objBASP.Base64(Trim(CStr(Request("hidMitumoriTantoName"))), 5)) & "'"	'見積担当者名
	xSql = xSql & "     , '" & Trim(CStr(Request("hidRyohantenCode"))) & "'"		'量販店ｺｰﾄﾞ
	xSql = xSql & "     , '" & Trim(objBASP.Base64(Trim(CStr(Request("hidRyohantenName"))), 5)) & "'"	'量販店名
	xSql = xSql & "     , '" & Trim(CStr(Request("hidTokuisakiCode"))) & "'"		'得意先ｺｰﾄﾞ
	xSql = xSql & "     , '" & Trim(objBASP.Base64(Trim(CStr(Request("hidTokuisakiName"))), 5)) & "'"	'得意先名
	xSql = xSql & "     , '" & Trim(CStr(Request("hidTeishutuDateFrom"))) & "'"		'提出日From
	xSql = xSql & "     , '" & Trim(CStr(Request("hidTeishutuDateTo"))) & "'"		'提出日To
	xSql = xSql & "     , '" & Trim(objBASP.Base64(Trim(CStr(Request("hidHKeyWord"))), 5)) & "'"		'ﾍｯﾀﾞｷｰﾜｰﾄﾞ
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidHKeyWordKubun")))				'ﾍｯﾀﾞｷｰﾜｰﾄﾞ区分
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidHakkouKbn")))					'発行区分
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKKShnCodeFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidKKShnCodeTo"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidKKShnCodeKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidJANCodeFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidJANCodeTo"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidJANCodeKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidJICodeFrom"))) & "'"
	xSql = xSql & "     , '" & Trim(CStr(Request("hidJICodeTo"))) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidJICodeKubun")))
	xSql = xSql & "     , '" & Trim(objBASP.Base64(Trim(CStr(Request("hidShnName"))), 5)) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidShnNameKubun")))
	xSql = xSql & "     , '" & Trim(objBASP.Base64(Trim(CStr(Request("hidKikaku"))), 5)) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidKikakuKubun")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidJanMakerCode"))) & "'"
	xSql = xSql & "     , '" & Trim(objBASP.Base64(Trim(CStr(Request("hidJanMakerName"))), 5)) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidJanMakerNameKbn")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidMakerCode"))) & "'"
	xSql = xSql & "     , '" & Trim(objBASP.Base64(Trim(CStr(Request("hidMakerName"))), 5)) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidMakerNameKbn")))
	xSql = xSql & "     , '" & Trim(CStr(Request("hidShiiresakiCode"))) & "'"
	xSql = xSql & "     , '" & Trim(objBASP.Base64(Trim(CStr(Request("hidShiiresakiName"))), 5)) & "'"
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidShiiresakiKbn")))	'仕入先区分
	xSql = xSql & "     , '" & Trim(objBASP.Base64(Trim(CStr(Request("hidMKeyWord"))), 5)) & "'"	'明細キーワード
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidMKeyWordKubun")))	'明細キーワード区分
	xSql = xSql & "     ,  " & Trim(CStr(Request("hidSaiyo")))			'採用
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
		For Each xstrKKShnCode In xarrKKShnCode
			xstrKKShnCode = Trim(xstrKKShnCode)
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
						xSql = xSql & ") VALUES ( "
						xSql = xSql & "       '" & xSessionId & "'"
						xSql = xSql & "     , '" & xWorkDateTime & "'"
						xSql = xSql & "     ,  " & xJyokenId
						xSql = xSql & "     , '" & xstrKKShnCode & "'"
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
		For Each xstrJANCode In xarrJANCode
			xstrJANCode = Trim(xstrJANCode)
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
						xSql = xSql & ") VALUES ( "
						xSql = xSql & "       '" & xSessionId & "'"
						xSql = xSql & "     , '" & xWorkDateTime & "'"
						xSql = xSql & "     ,  " & xJyokenId
						xSql = xSql & "     , '" & xstrJANCode & "'"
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
		For Each xstrJICode In xarrJICode
			xstrJICode = Trim(xstrJICode)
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
						xSql = xSql & ") VALUES ( "
						xSql = xSql & "       '" & xSessionId & "'"
						xSql = xSql & "     , '" & xWorkDateTime & "'"
						xSql = xSql & "     ,  " & xJyokenId
						xSql = xSql & "     , '" & xstrJICode & "'"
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
	' ⑤ 『WUR_K_見積検索条件_見積書番号』の登録
	'--------------------------------------------------------
	'DELETE
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WUR_K_見積検索条件_見積書番号"
	xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & xWorkDateTime & "'"
	xSql = xSql & "   AND 検索ID = " & xJyokenId
	objConn.execute(xSql)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	End If
	'INSERT (入力が有る場合のみ)
	If (CInt(Trim(CStr(Request("hidMitumoriNumberKubun")))) = P_CON_SEARCH_KUBUN_CODE_MULTI) _
			And (Trim(CStr(Request("hidMitumoriNumberMulti"))) <> "") Then
		'CSVを配列化し、順番にワーク登録
		Dim xstrMitumoriNumber, xarrMitumoriNumber
		xarrMitumoriNumber = Split(Trim(CStr(Request("hidMitumoriNumberMulti"))), ",")
		For Each xstrMitumoriNumber In xarrMitumoriNumber
			xstrMitumoriNumber = Trim(xstrMitumoriNumber)
			If xstrMitumoriNumber <> "" Then
				'存在チェック
				xSql = ""
				xSql = xSql & "SELECT 見積書番号"
				xSql = xSql & "  FROM WUR_K_見積検索条件_見積書番号"
				xSql = xSql & " WHERE SESSIONID  = '" & xSessionId & "'"
				xSql = xSql & "   AND 作成日時   = '" & xWorkDateTime & "'"
				xSql = xSql & "   AND 検索ID     =  " & xJyokenId
				xSql = xSql & "   AND 見積書番号 = '" & xstrMitumoriNumber & "'"
				'SQL実行
				Select Case cfMkArraySearchDataSecond(xSql, xintTemp, xarrTemp, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
						Exit Function
					Case SQL_DATA_NONE
						'データが存在しない場合のみ登録処理を実行
						xSql = ""
						xSql = xSql & "INSERT INTO WUR_K_見積検索条件_見積書番号"
						xSql = xSql & "     ( SESSIONID"
						xSql = xSql & "     , 作成日時"
						xSql = xSql & "     , 検索ID"
						xSql = xSql & "     , 見積書番号"
						xSql = xSql & ") VALUES ( "
						xSql = xSql & "       '" & xSessionId & "'"
						xSql = xSql & "     , '" & xWorkDateTime & "'"
						xSql = xSql & "     ,  " & xJyokenId
						xSql = xSql & "     , '" & xstrMitumoriNumber & "'"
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
	' ⑥ 『WUR_K_見積検索条件_業態コード』の登録
	'--------------------------------------------------------
	'DELETE
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WUR_K_見積検索条件_業態コード"
	xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & xWorkDateTime & "'"
	xSql = xSql & "   AND 検索ID = " & xJyokenId
	objConn.execute(xSql)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	End If
	'INSERT (入力が有る場合のみ)
	If (Trim(CStr(Request("hidGyotai"))) <> "") Then
		'CSVを配列化し、順番にワーク登録
		Dim xstrGyotai, xarrGyotai
		xarrGyotai = Split(Trim(CStr(Request("hidGyotai"))), ",")
		For Each xstrGyotai In xarrGyotai
			xstrGyotai = Trim(xstrGyotai)
			If xstrGyotai <> "" Then
				'存在チェック
				xSql = ""
				xSql = xSql & "SELECT 業態コード"
				xSql = xSql & "  FROM WUR_K_見積検索条件_業態コード"
				xSql = xSql & " WHERE SESSIONID  = '" & xSessionId & "'"
				xSql = xSql & "   AND 作成日時   = '" & xWorkDateTime & "'"
				xSql = xSql & "   AND 検索ID     =  " & xJyokenId
				xSql = xSql & "   AND 業態コード = '" & xstrGyotai & "'"
				'SQL実行
				Select Case cfMkArraySearchDataSecond(xSql, xintTemp, xarrTemp, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afRegistWorkJyoken(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
						Exit Function
					Case SQL_DATA_NONE
						'データが存在しない場合のみ登録処理を実行
						xSql = ""
						xSql = xSql & "INSERT INTO WUR_K_見積検索条件_業態コード"
						xSql = xSql & "     ( SESSIONID"
						xSql = xSql & "     , 作成日時"
						xSql = xSql & "     , 検索ID"
						xSql = xSql & "     , 業態コード"
						xSql = xSql & ") VALUES ( "
						xSql = xSql & "       '" & xSessionId & "'"
						xSql = xSql & "     , '" & xWorkDateTime & "'"
						xSql = xSql & "     ,  " & xJyokenId
						xSql = xSql & "     , '" & xstrGyotai & "'"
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
	xSql = xSql & "     , 見積書番号From"
	xSql = xSql & "     , 見積書番号To"
	xSql = xSql & "     , 見積書番号区分"
	xSql = xSql & "     , 見積担当者区分"
	xSql = xSql & "     , 見積担当者ｺｰﾄﾞ"
	xSql = xSql & "     , 見積担当者名"
	xSql = xSql & "     , 量販店ｺｰﾄﾞ"
	xSql = xSql & "     , 量販店名"
	xSql = xSql & "     , 得意先ｺｰﾄﾞ"
	xSql = xSql & "     , 得意先名"
	xSql = xSql & "     , 提出日From"
	xSql = xSql & "     , 提出日To"
	xSql = xSql & "     , ﾍｯﾀﾞｷｰﾜｰﾄﾞ"
	xSql = xSql & "     , ﾍｯﾀﾞｷｰﾜｰﾄﾞ区分"
	xSql = xSql & "     , 発行区分"
	xSql = xSql & "     , KK商品コードFrom"
	xSql = xSql & "     , KK商品コードTo"
	xSql = xSql & "     , KK商品コード区分"
	xSql = xSql & "     , JANコードFrom"
	xSql = xSql & "     , JANコードTo"
	xSql = xSql & "     , JANコード区分"
	xSql = xSql & "     , JIコードFrom"
	xSql = xSql & "     , JIコードTo"
	xSql = xSql & "     , JIコード区分"
	xSql = xSql & "     , 商品名称"
	xSql = xSql & "     , 商品名称区分"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 規格区分"
	xSql = xSql & "     , JANメーカーコード"
	xSql = xSql & "     , JANメーカー名"
	xSql = xSql & "     , JANメーカー区分"
	xSql = xSql & "     , メーカーコード"
	xSql = xSql & "     , メーカー名"
	xSql = xSql & "     , メーカー区分"
	xSql = xSql & "     , 仕入先コード"
	xSql = xSql & "     , 仕入先名"
	xSql = xSql & "     , 仕入先区分"
	xSql = xSql & "     , 明細キーワード"
	xSql = xSql & "     , 明細キーワード区分"
	xSql = xSql & "     , 採用"
	xSql = xSql & "  FROM WUR_K_見積検索条件 WITH(NOLOCK) "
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
		Case "見積書番号"       : Call asCreateHtml_JyokenInput_MitumoriNumber()
		Case "見積書担当者"     : Call asCreateHtml_JyokenInput_MitumoriTantoChk()
		Case "見積書担当者ｺｰﾄﾞ" : Call asCreateHtml_JyokenInput_MitumoriTantoCode()
		Case "見積書担当者名"   : Call asCreateHtml_JyokenInput_MitumoriTantoName()
		Case "量販店ｺｰﾄﾞ"       : Call asCreateHtml_JyokenInput_RyohantenCode()
		Case "量販店名"         : Call asCreateHtml_JyokenInput_RyohantenName()
		Case "得意先ｺｰﾄﾞ"       : Call asCreateHtml_JyokenInput_TokuisakiCode()
		Case "得意先名"         : Call asCreateHtml_JyokenInput_TokuisakiName()
		Case "業態"             : Call asCreateHtml_JyokenInput_Gyotai()
		Case "提出日"           : Call asCreateHtml_JyokenInput_TeishutuDate()
		Case "Hｷｰﾜｰﾄﾞ"          : Call asCreateHtml_JyokenInput_HKeyWord()
		Case "発行区分"         : Call asCreateHtml_JyokenInput_HakkouKbn()

		'A2
		Case "ＫＫ商品ｺｰﾄﾞ"     : Call asCreateHtml_JyokenInput_KKShnCode()
		Case "ＪＡＮｺｰﾄﾞ"       : Call asCreateHtml_JyokenInput_JANCode()
		Case "ＪＩｺｰﾄﾞ"         : Call asCreateHtml_JyokenInput_JICode()
		Case "商品名称"         : Call asCreateHtml_JyokenInput_ShnName()
		Case "規格"             : Call asCreateHtml_JyokenInput_Kikaku()
		Case "JANﾒｰｶｰｺｰﾄﾞ"      : Call asCreateHtml_JyokenInput_JanMakerCode()
		Case "JANﾒｰｶｰ名"        : Call asCreateHtml_JyokenInput_JanMakerName()
		Case "ﾒｰｶｰｺｰﾄﾞ"         : Call asCreateHtml_JyokenInput_MakerCode()
		Case "ﾒｰｶｰ名"           : Call asCreateHtml_JyokenInput_MakerName()
		Case "仕入先ｺｰﾄﾞ"       : Call asCreateHtml_JyokenInput_ShiiresakiCode()
		Case "仕入先名"         : Call asCreateHtml_JyokenInput_ShiiresakiName()
		Case "Mｷｰﾜｰﾄﾞ"          : Call asCreateHtml_JyokenInput_MKeyWord()
		Case "採用情報"         : Call asCreateHtml_JyokenInput_Saiyo()
	End Select
End Sub
%>


<%
'全条件の入力用のJavasriptを生成する
Sub asCreateHtml_JyokenJavascript_AllJyoken()
	'A1
	Call asCreateHtml_JyokenJavascript_MitumoriNumber()
	Call asCreateHtml_JyokenJavascript_MitumoriTantoChk()
	Call asCreateHtml_JyokenJavascript_MitumoriTantoCode()
	Call asCreateHtml_JyokenJavascript_MitumoriTantoName()
	Call asCreateHtml_JyokenJavascript_RyohantenCode()
	Call asCreateHtml_JyokenJavascript_RyohantenName()
	Call asCreateHtml_JyokenJavascript_TokuisakiCode()
	Call asCreateHtml_JyokenJavascript_TokuisakiName()
	Call asCreateHtml_JyokenJavascript_Gyotai()
	Call asCreateHtml_JyokenJavascript_TeishutuDate()
	Call asCreateHtml_JyokenJavascript_HKeyWord()
	Call asCreateHtml_JyokenJavascript_HakkouKbn()

	'A2
	Call asCreateHtml_JyokenJavascript_KKShnCode()
	Call asCreateHtml_JyokenJavascript_JANCode()
	Call asCreateHtml_JyokenJavascript_JICode()
	Call asCreateHtml_JyokenJavascript_ShnName()
	Call asCreateHtml_JyokenJavascript_Kikaku()
	Call asCreateHtml_JyokenJavascript_JanMakerCode()
	Call asCreateHtml_JyokenJavascript_JanMakerName()
	Call asCreateHtml_JyokenJavascript_MakerCode()
	Call asCreateHtml_JyokenJavascript_MakerName()
	Call asCreateHtml_JyokenJavascript_ShiiresakiCode()
	Call asCreateHtml_JyokenJavascript_ShiiresakiName()
	Call asCreateHtml_JyokenJavascript_MKeyWord()
	Call asCreateHtml_JyokenJavascript_Saiyo()
End Sub
%>

<%
'全条件の入力値セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_AllJyoken()
	'A1
	Call asCreateHtml_Hidden_MitumoriNumber()
	Call asCreateHtml_Hidden_MitumoriTantoChk()
	Call asCreateHtml_Hidden_MitumoriTantoCode()
	Call asCreateHtml_Hidden_MitumoriTantoName()
	Call asCreateHtml_Hidden_RyohantenCode()
	Call asCreateHtml_Hidden_RyohantenName()
	Call asCreateHtml_Hidden_TokuisakiCode()
	Call asCreateHtml_Hidden_TokuisakiName()
	Call asCreateHtml_Hidden_Gyotai()
	Call asCreateHtml_Hidden_TeishutuDate()
	Call asCreateHtml_Hidden_HKeyWord()
	Call asCreateHtml_Hidden_HakkouKbn()

	'A2
	Call asCreateHtml_Hidden_KKShnCode()
	Call asCreateHtml_Hidden_JANCode()
	Call asCreateHtml_Hidden_JICode()
	Call asCreateHtml_Hidden_ShnName()
	Call asCreateHtml_Hidden_Kikaku()
	Call asCreateHtml_Hidden_JanMakerCode()
	Call asCreateHtml_Hidden_JanMakerName()
	Call asCreateHtml_Hidden_MakerCode()
	Call asCreateHtml_Hidden_MakerName()
	Call asCreateHtml_Hidden_ShiiresakiCode()
	Call asCreateHtml_Hidden_ShiiresakiName()
	Call asCreateHtml_Hidden_MKeyWord()
	Call asCreateHtml_Hidden_Saiyo()
End Sub
%>

<%
'全条件のAjaxPost用のhiddenのHTMLを生成する
Sub asCreateHtml_AjaxPost_AllJyoken()
	'A1
	Call asCreateHtml_AjaxPost_MitumoriNumber()
	Call asCreateHtml_AjaxPost_MitumoriTantoChk()
	Call asCreateHtml_AjaxPost_MitumoriTantoCode()
	Call asCreateHtml_AjaxPost_MitumoriTantoName()
	Call asCreateHtml_AjaxPost_RyohantenCode()
	Call asCreateHtml_AjaxPost_RyohantenName()
	Call asCreateHtml_AjaxPost_TokuisakiCode()
	Call asCreateHtml_AjaxPost_TokuisakiName()
	Call asCreateHtml_AjaxPost_Gyotai()
	Call asCreateHtml_AjaxPost_TeishutuDate()
	Call asCreateHtml_AjaxPost_HKeyWord()
	Call asCreateHtml_AjaxPost_HakkouKbn()

	'A2
	Call asCreateHtml_AjaxPost_KKShnCode()
	Call asCreateHtml_AjaxPost_JANCode()
	Call asCreateHtml_AjaxPost_JICode()
	Call asCreateHtml_AjaxPost_ShnName()
	Call asCreateHtml_AjaxPost_Kikaku()
	Call asCreateHtml_AjaxPost_JanMakerCode()
	Call asCreateHtml_AjaxPost_JanMakerName()
	Call asCreateHtml_AjaxPost_MakerCode()
	Call asCreateHtml_AjaxPost_MakerName()
	Call asCreateHtml_AjaxPost_ShiiresakiCode()
	Call asCreateHtml_AjaxPost_ShiiresakiName()
	Call asCreateHtml_AjaxPost_MKeyWord()
	Call asCreateHtml_AjaxPost_Saiyo()
End Sub
%>

<%
'全条件の表示用HTMLを生成する
Sub asCreateHtml_JyokenDisplay_AllJyoken(xJyokenName)
	Select Case xJyokenName
		'A1
		Case "見積書番号"       : Call asCreateHtml_JyokenDisplay_MitumoriNumber()
		Case "見積書担当者"     : Call asCreateHtml_JyokenDisplay_MitumoriTantoChk()
		Case "見積書担当者ｺｰﾄﾞ" : Call asCreateHtml_JyokenDisplay_MitumoriTantoCode()
		Case "見積書担当者名"   : Call asCreateHtml_JyokenDisplay_MitumoriTantoName()
		Case "量販店ｺｰﾄﾞ"       : Call asCreateHtml_JyokenDisplay_RyohantenCode()
		Case "量販店名"         : Call asCreateHtml_JyokenDisplay_RyohantenName()
		Case "得意先ｺｰﾄﾞ"       : Call asCreateHtml_JyokenDisplay_TokuisakiCode()
		Case "得意先名"         : Call asCreateHtml_JyokenDisplay_TokuisakiName()
		Case "業態"             : Call asCreateHtml_JyokenDisplay_Gyotai()
		Case "提出日"           : Call asCreateHtml_JyokenDisplay_TeishutuDate()
		Case "Hｷｰﾜｰﾄﾞ"          : Call asCreateHtml_JyokenDisplay_HKeyWord()
		Case "発行区分"         : Call asCreateHtml_JyokenDisplay_HakkouKbn()

		'A2
		Case "ＫＫ商品ｺｰﾄﾞ"     : Call asCreateHtml_JyokenDisplay_KKShnCode()
		Case "ＪＡＮｺｰﾄﾞ"       : Call asCreateHtml_JyokenDisplay_JANCode()
		Case "ＪＩｺｰﾄﾞ"         : Call asCreateHtml_JyokenDisplay_JICode()
		Case "商品名称"         : Call asCreateHtml_JyokenDisplay_ShnName()
		Case "規格"             : Call asCreateHtml_JyokenDisplay_Kikaku()
		Case "JANﾒｰｶｰｺｰﾄﾞ"      : Call asCreateHtml_JyokenDisplay_JanMakerCode()
		Case "JANﾒｰｶｰ名"        : Call asCreateHtml_JyokenDisplay_JanMakerName()
		Case "ﾒｰｶｰｺｰﾄﾞ"         : Call asCreateHtml_JyokenDisplay_MakerCode()
		Case "ﾒｰｶｰ名"           : Call asCreateHtml_JyokenDisplay_MakerName()
		Case "仕入先ｺｰﾄﾞ"       : Call asCreateHtml_JyokenDisplay_ShiiresakiCode()
		Case "仕入先名"         : Call asCreateHtml_JyokenDisplay_ShiiresakiName()
		Case "Mｷｰﾜｰﾄﾞ"          : Call asCreateHtml_JyokenDisplay_MKeyWord()
		Case "採用情報"         : Call asCreateHtml_JyokenDisplay_Saiyo()
	End Select
End Sub
%>

<%
'条件表示の共通部
Sub asCreateHtml_JyokenDisplay_Common(xHeader, xField)
	If Trim(xField) <> "" Then
		%>
		<tr>
			<td class="joken_header" nowrap>
				<%= xHeader%>
			</td>
			<td class="joken_field">
				<%= xField%>
			</td>
		</tr>
		<%
	End If
End Sub
%>

<%
'入力済み検索条件を元にSQLのWHERE句を生成する
Function afCreateSQL_Where_AllJyoken(xSessionId, xWorkDateTime)
	Dim xIdx
	Dim xSql
	
	afCreateSQL_Where_AllJyoken = ""
	
	'ワークから入力済み検索条件を取得する
	If Not afGetWorkJyoken(xSessionId, xWorkDateTime, "") Then
		Exit Function
	End If
	
	If apintJyoken_WorkJyokenCnt = 0 Then
		Exit Function
	End If
	
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		'A1
		xSql = xSql & afCreateSQL_Where_MitumoriNumber    (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_MitumoriTantoChk  (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_MitumoriTantoCode (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_MitumoriTantoName (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_RyohantenCode     (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_RyohantenName     (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_TokuisakiCode     (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_TokuisakiName     (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_Gyotai            (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_TeishutuDate      (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_HKeyWord          (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_HakkouKbn         (xSessionId, xWorkDateTime, xIdx)
		'A2
		xSql = xSql & afCreateSQL_Where_KKShnCode         (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_JANCode           (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_JICode            (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_ShnName           (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_Kikaku            (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_JanMakerCode      (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_JanMakerName      (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_MakerCode         (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_MakerName         (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_ShiiresakiCode    (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_ShiiresakiName    (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_MKeyWord          (xSessionId, xWorkDateTime, xIdx)
		xSql = xSql & afCreateSQL_Where_Saiyo             (xSessionId, xWorkDateTime, xIdx)
	Next
	
	'正常終了
	afCreateSQL_Where_AllJyoken = xSql
	
End Function
%>

