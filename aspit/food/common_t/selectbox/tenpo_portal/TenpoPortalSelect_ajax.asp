<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../include.asp"-->
<!--#INCLUDE FILE="../common.asp"-->
<%
'************************************************************************
'*  ファイル名	: TenpoPortalSelect_ajax.asp
'*  機能概要	: ポータル向け店舗セレクトボックスの中身を変更する
'*  備考		:
'*  更新履歴	: Rev 11.6.20 新規作成 by 鈴木
'*          	: Rev 13.1.16 直営/FC別の表示機能追加 by 井上
'************************************************************************
	Dim xIdx
	Dim xIdx2
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrSelKigyoCd
	Dim xstrLogonKigyoCd
	Dim xstrLogonId
	Dim xstrKitenDay
	Dim xstrTenpoKbn
	Dim xstrInitSelected
	Dim xstrTenpoIndexCsv
	Dim xstrPortalId
	Dim xstrTenpoInitKbn
	Dim xstrFcKigyo

	'オプション配列
	' 列0:店舗インデックス
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	' 列3:OPTIONのID名
	' 列4:OPTIONのNAME名
	Dim xintOptionIdx
	Dim xarrOptionTbl()
	Dim xarrSubOptionTbl()
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrMode          = Trim(CStr(Request("hidMode")))
	xstrLogonKigyoCd  = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonId       = Trim(CStr(Request("hidLogonId")))
	xstrKitenDay      = Trim(CStr(Request("hidKintnDay")))
	xstrTenpoKbn      = Trim(CStr(Request("hidTenpoKbn")))
	xstrInitSelected  = Trim(CStr(Request("hidInitSelected")))
	xstrTenpoIndexCsv = Trim(CStr(Request("hidTenpoIndexCsv")))
	xstrSelKigyoCd    = Trim(CStr(Request("hidSelKigyoCd")))
	xstrPortalId      = Trim(CStr(Request("hidPortalId")))
	xstrTenpoInitKbn  = Trim(CStr(Request("hidTenpoInitKbn")))
	xstrFcKigyo       = Trim(CStr(Request("hidFcKigyo")))
	
	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	'本部ログイン時の売上ポータルのみ、直営/FC別の表示を行なう
	If  xstrMode = "0" and xstrPortalId = "1" Then

		xSql = ""
		xSql = xSql & "SELECT WK_TBL.表示企業CD"
		xSql = xSql & "     , WK_TBL.表示店舗CD"
		xSql = xSql & "     , WK_TBL.表示名称"
		xSql = xSql & "     , WK_TBL.表示順"
		xSql = xSql & "     , WK_TBL.表示店舗計区分"
		xSql = xSql & "     , WK_TBL.FC企業CD"
		xSql = xSql & "     , WK_TBL.企業略称"
		xSql = xSql & "  FROM ("
		'全店舗表示用
		xSql = xSql & "  SELECT 0 AS 表示店舗計区分"
		xSql = xSql & "       , 表示企業CD"
		xSql = xSql & "       , 表示店舗CD"
		xSql = xSql & "       , 表示名称"
		xSql = xSql & "       , 表示順"
		xSql = xSql & "       , 0 AS FC企業CD"
		xSql = xSql & "       , '' AS 企業略称"
		xSql = xSql & "    FROM MT_店舗選択表示"
		xSql = xSql & "   WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "     AND 表示切替日 >= '" & xstrKitenDay & "'"
		If xstrTenpoIndexCsv <> "" Then
			xSql = xSql & "   AND 表示順 IN (" & xstrTenpoIndexCsv & ")"
		End If
		Select Case xstrTenpoKbn
			Case "0" '店舗
				xSql = xSql & "     AND 表示店舗区分 = 0"
			Case "1" '店舗+本部
				xSql = xSql & "     AND 表示店舗区分 IN (0, 1)"
			Case "2" '店舗+配送
				xSql = xSql & "     AND 表示店舗区分 IN (0, 2)"
			Case "3" '本部+配送
				xSql = xSql & "     AND 表示店舗区分 IN (1, 2)"
			Case "4" '配送
				xSql = xSql & "     AND 表示店舗区分 = 2"
		End Select
		'直営店計表示用
		xSql = xSql & "   UNION"
		xSql = xSql & "  SELECT 1 AS 表示店舗計区分"
		xSql = xSql & "       , MT_店舗選択表示.表示企業CD"
		xSql = xSql & "       , MT_店舗選択表示.表示店舗CD"
		xSql = xSql & "       , MT_店舗選択表示.表示名称"
		xSql = xSql & "       , MT_店舗選択表示.表示順"
		xSql = xSql & "       , 0 AS FC企業CD"
		xSql = xSql & "       , '' AS 企業略称"
		xSql = xSql & "    FROM MT_店舗選択表示"
		xSql = xSql & "   INNER JOIN M_店舗"
		xSql = xSql & "      ON MT_店舗選択表示.表示企業CD=M_店舗.企業CD"
		xSql = xSql & "     AND MT_店舗選択表示.表示店舗CD=M_店舗.店舗CD"
		xSql = xSql & "   WHERE MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "     AND MT_店舗選択表示.表示切替日 >= '" & xstrKitenDay & "'"
		If xstrTenpoIndexCsv <> "" Then
			xSql = xSql & "   AND 表示順 IN (" & xstrTenpoIndexCsv & ")"
		End If
		Select Case xstrTenpoKbn
			Case "0" '店舗
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 = 0"
			Case "1" '店舗+本部
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 IN (0, 1)"
			Case "2" '店舗+配送
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 IN (0, 2)"
			Case "3" '本部+配送
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 IN (1, 2)"
			Case "4" '配送
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 = 2"
		End Select
		xSql = xSql & "     AND (M_店舗.真FC区分=0"
		xSql = xSql & "      OR (M_店舗.真FC区分=1"
		xSql = xSql & "     AND  M_店舗.FCｵｰﾅｰ企業CD=0"
		xSql = xSql & "     AND  M_店舗.FCｻﾞｰ企業CD<>0))"
		'FC店計表示用
		xSql = xSql & "   UNION"
		xSql = xSql & "  SELECT 2 AS 表示店舗計区分"
		xSql = xSql & "       , MT_店舗選択表示.表示企業CD"
		xSql = xSql & "       , MT_店舗選択表示.表示店舗CD"
		xSql = xSql & "       , MT_店舗選択表示.表示名称"
		xSql = xSql & "       , MT_店舗選択表示.表示順"
		xSql = xSql & "       , 0 AS FC企業CD"
		xSql = xSql & "       , '' AS 企業略称"
		xSql = xSql & "    FROM MT_店舗選択表示"
		xSql = xSql & "   INNER JOIN M_店舗"
		xSql = xSql & "      ON MT_店舗選択表示.表示企業CD=M_店舗.企業CD"
		xSql = xSql & "     AND MT_店舗選択表示.表示店舗CD=M_店舗.店舗CD"
		xSql = xSql & "   WHERE MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "     AND MT_店舗選択表示.表示切替日 >= '" & xstrKitenDay & "'"
		If xstrTenpoIndexCsv <> "" Then
			xSql = xSql & "   AND 表示順 IN (" & xstrTenpoIndexCsv & ")"
		End If
		Select Case xstrTenpoKbn
			Case "0" '店舗
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 = 0"
			Case "1" '店舗+本部
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 IN (0, 1)"
			Case "2" '店舗+配送
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 IN (0, 2)"
			Case "3" '本部+配送
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 IN (1, 2)"
			Case "4" '配送
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 = 2"
		End Select
		xSql = xSql & "     AND ((M_店舗.真FC区分=1"
		xSql = xSql & "     AND M_店舗.FCｵｰﾅｰ企業CD<>0)"
		xSql = xSql & "      OR (M_店舗.真FC区分=1"
		xSql = xSql & "     AND M_店舗.FCｵｰﾅｰ企業CD=0"
		xSql = xSql & "     AND M_店舗.FCｻﾞｰ企業CD=0))"
		'各FC企業計表示用
		xSql = xSql & "   UNION"
		xSql = xSql & "  SELECT 3 AS 表示店舗計区分"
		xSql = xSql & "       , MT_店舗選択表示.表示企業CD"
		xSql = xSql & "       , MT_店舗選択表示.表示店舗CD"
		xSql = xSql & "       , MT_店舗選択表示.表示名称"
		xSql = xSql & "       , MT_店舗選択表示.表示順"
		xSql = xSql & "       , M_店舗.FCｵｰﾅｰ企業CD AS FC企業CD"
		xSql = xSql & "       , M_企業.企業略称 AS 企業略称"
		xSql = xSql & "    FROM MT_店舗選択表示"
		xSql = xSql & "   INNER JOIN M_店舗"
		xSql = xSql & "      ON MT_店舗選択表示.表示企業CD=M_店舗.企業CD"
		xSql = xSql & "     AND MT_店舗選択表示.表示店舗CD=M_店舗.店舗CD"
		xSql = xSql & "   INNER JOIN M_企業"
		xSql = xSql & "      ON M_店舗.FCｵｰﾅｰ企業CD=M_企業.企業CD"	
		xSql = xSql & "   WHERE MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "     AND MT_店舗選択表示.表示切替日 >= '" & xstrKitenDay & "'"
		If xstrTenpoIndexCsv <> "" Then
			xSql = xSql & "   AND 表示順 IN (" & xstrTenpoIndexCsv & ")"
		End If
		Select Case xstrTenpoKbn
			Case "0" '店舗
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 = 0"
			Case "1" '店舗+本部
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 IN (0, 1)"
			Case "2" '店舗+配送
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 IN (0, 2)"
			Case "3" '本部+配送
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 IN (1, 2)"
			Case "4" '配送
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 = 2"
		End Select
		xSql = xSql & "     AND M_店舗.真FC区分=1"
		xSql = xSql & "     AND M_店舗.FCｵｰﾅｰ企業CD<>0"
		'企業設定なし表示用
		xSql = xSql & "   UNION"
		xSql = xSql & "  SELECT 4 AS 表示店舗計区分"
		xSql = xSql & "       , MT_店舗選択表示.表示企業CD"
		xSql = xSql & "       , MT_店舗選択表示.表示店舗CD"
		xSql = xSql & "       , MT_店舗選択表示.表示名称"
		xSql = xSql & "       , MT_店舗選択表示.表示順"
		xSql = xSql & "       , 0 AS FC企業CD"
		xSql = xSql & "       , '' AS 企業略称"
		xSql = xSql & "    FROM MT_店舗選択表示"
		xSql = xSql & "   INNER JOIN M_店舗"
		xSql = xSql & "      ON MT_店舗選択表示.表示企業CD=M_店舗.企業CD"
		xSql = xSql & "     AND MT_店舗選択表示.表示店舗CD=M_店舗.店舗CD"
		xSql = xSql & "   INNER JOIN M_企業"
		xSql = xSql & "      ON MT_店舗選択表示.表示企業CD=M_企業.企業CD"	
		xSql = xSql & "   WHERE MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "     AND MT_店舗選択表示.表示切替日 >= '" & xstrKitenDay & "'"
		If xstrTenpoIndexCsv <> "" Then
			xSql = xSql & "   AND 表示順 IN (" & xstrTenpoIndexCsv & ")"
		End If
		Select Case xstrTenpoKbn
			Case "0" '店舗
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 = 0"
			Case "1" '店舗+本部
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 IN (0, 1)"
			Case "2" '店舗+配送
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 IN (0, 2)"
			Case "3" '本部+配送
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 IN (1, 2)"
			Case "4" '配送
				xSql = xSql & "     AND MT_店舗選択表示.表示店舗区分 = 2"
		End Select
		xSql = xSql & "     AND M_店舗.真FC区分=1"
		xSql = xSql & "     AND M_店舗.FCｵｰﾅｰ企業CD=0"
		xSql = xSql & "     AND M_店舗.FCｻﾞｰ企業CD=0"
		xSql = xSql & "       ) WK_TBL"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       WK_TBL.表示店舗計区分"
		xSql = xSql & "      ,WK_TBL.FC企業CD"
		xSql = xSql & "      ,WK_TBL.表示順"
	Else
		xSql = ""
		xSql = xSql & "SELECT 表示企業CD"
		xSql = xSql & "     , 表示店舗CD"
		xSql = xSql & "     , 表示名称"
		xSql = xSql & "     , 表示順"
		Select Case xstrMode
			Case "0"
				xSql = xSql & "  FROM MT_店舗選択表示"
			Case "1"
				xSql = xSql & "  FROM MT_店舗選択表示_See"
			Case "2"
				xSql = xSql & "  FROM MT_店舗選択表示_Sor"
			Case "3"
				xSql = xSql & "  FROM MT_店舗選択表示_Svr"
		End Select
		xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
		If xstrMode = "3" Then
			xSql = xSql & "   AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonId & "'"
		End If
		xSql = xSql & "   AND 表示切替日 >= '" & xstrKitenDay & "'"
		If xstrSelKigyoCd <> "0" Then
			xSql = xSql & "   AND 表示企業CD = " & xstrSelKigyoCd
		End If
		If xstrTenpoIndexCsv <> "" Then
			xSql = xSql & "   AND 表示順 IN (" & xstrTenpoIndexCsv & ")"
		End If
		Select Case xstrTenpoKbn
			Case "0" '店舗
				xSql = xSql & "   AND 表示店舗区分 = 0"
			Case "1" '店舗+本部
				xSql = xSql & "   AND 表示店舗区分 IN (0, 1)"
			Case "2" '店舗+配送
				xSql = xSql & "   AND 表示店舗区分 IN (0, 2)"
			Case "3" '本部+配送
				xSql = xSql & "   AND 表示店舗区分 IN (1, 2)"
			Case "4" '配送
				xSql = xSql & "   AND 表示店舗区分 = 2"
		End Select
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       表示順"
	End If

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(fcTenpoSelect_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "fcTenpoSelect")	
			Response.End()
		Case SQL_DATA_NONE
			Response.End()
	End Select

	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	Dim xSelectedFlag
	xintOptionIdx = -1
	xSelectedFlag = False
	
	If xstrMode = "0" and xstrPortalId = "1" Then
		Dim xTenpoCount
		Dim xTenpoCount0
		Dim xTenpoCount1
		Dim xTenpoCount2
		Dim xTenpoCount4
		Dim xTenpokeiKbn
		Dim xTenpoCsv
		Dim xKigyoRnm
		Dim xFcKigyoCd
		Dim xFcKigyoCnt
		Dim xSetFlg
		Dim xDispFlg
		xIdx2        = -1
		xTenpoCount  = 0
		xTenpoCount0 = 1
		xTenpoCount1 = 0
		xTenpoCount2 = 0
		xTenpoCount4 = 0
		xTenpokeiKbn = 0
		xTenpoCsv    = ""
		xKigyoRnm    = ""
		xFcKigyoCd   = 0
		xFcKigyoCnt  = 0
		xSetFlg      = False
		'DB取得項目が存在する場合配列に追加
		If CInt(xTempCnt) > 0 Then
			'合計行の作成
			xIdx = 0
			Do Until xIdx > UBound(xTempTbl, 2)
				If xTenpoCsv = "" Then
					xTenpoCsv = CStr(xTempTbl(3, xIdx))
				Else
					xTenpoCsv = xTenpoCsv & "," & CStr(xTempTbl(3, xIdx))
				End If
				xTenpokeiKbn = xTempTbl(4, xIdx)
				xFcKigyoCd   = xTempTbl(5, xIdx)
				xKigyoRnm    = xTempTbl(6, xIdx)
				xTenpoCount  = xTenpoCount + 1
				xIdx         = xIdx + 1
				'合計行を作成するか判定
				If xIdx > UBound(xTempTbl, 2) Then
					xSetFlg = True
				ElseIf xTenpokeiKbn <> xTempTbl(4, xIdx) Or (xTenpokeiKbn = 3 And CLng(xFcKigyoCd) <> CLng(xTempTbl(5, xIdx))) Then
					xSetFlg = True
				End If
				'合計行作成
				If xSetFlg = True Then
					'出力対象店舗が１店舗のみの場合、合計行の出力なし
					If xTenpokeiKbn <> 0 Or xTenpoCount <> 1 Then
						'合計行を作成
						xIdx2 = xIdx2 + 1
						Redim Preserve xarrSubOptionTbl(4, xIdx2)			
						Select Case xTenpokeiKbn
							Case 0
								xarrSubOptionTbl(0, xIdx2) = xTenpoCsv
								xarrSubOptionTbl(1, xIdx2) = "全店舗　" & xTenpoCount & "店舗"
								xTenpoCount0 = xTenpoCount
							Case 1
								xarrSubOptionTbl(0, xIdx2) = xTenpoCsv
								xarrSubOptionTbl(1, xIdx2) = "直営店計　" & xTenpoCount & "店舗"
								xTenpoCount1 = xTenpoCount
							Case 2
								xarrSubOptionTbl(0, xIdx2) = xTenpoCsv
								xarrSubOptionTbl(1, xIdx2) = "FC店計　" & xTenpoCount & "店舗"
								xTenpoCount2 = xTenpoCount
							Case 3
								xarrSubOptionTbl(0, xIdx2) = xTenpoCsv
								xarrSubOptionTbl(1, xIdx2) = xKigyoRnm & "企業計　" & xTenpoCount & "店舗"
								xFcKigyoCnt = xFcKigyoCnt + 1
							Case 4
								xarrSubOptionTbl(0, xIdx2) = xTenpoCsv
								xarrSubOptionTbl(1, xIdx2) = "企業設定なし計　" & xTenpoCount & "店舗"
								xTenpoCount4 = xTenpoCount
						End Select
						'初期選択値の場合はselectedフラグを立てる
						If xstrTenpoInitKbn = CStr(xTenpokeiKbn) And (xTenpokeiKbn <> 3 Or CLng(xFcKigyoCd) = CLng(xstrFcKigyo)) Then
							xarrSubOptionTbl(2, xIdx2) = "1"
							xSelectedFlag = True
						Else
							xarrSubOptionTbl(2, xIdx2) = "0"
						End If
						xarrSubOptionTbl(3, xIdx2) = "idTenpoSelectOption_" & xTenpokeiKbn & "_0_" & xFcKigyoCd
						xarrSubOptionTbl(4, xIdx2) = "nameTenpoSelectOption_" & xTenpokeiKbn & "_" & xFcKigyoCd & "_0"
						'変数初期化
						xTenpoCount  = 0
						xTenpoCsv    = ""
						xKigyoRnm    = ""
						xSetFlg      = False
					End If
				End If
			Loop
			
			'単一店舗の場合、合計行は出力しない
			If xTenpoCount0 > 1 Then
				'控えから表示用配列に移す
				For xIdx = 0 To xIdx2
					xDispFlg = False
					Select Case xarrSubOptionTbl(3, xIdx)
						'直営店計の場合
						Case "idTenpoSelectOption_1_0_0"
							If xTenpoCount2 <> 0 Then
								xDispFlg = True
							End If
						'FC店計の場合
						Case "idTenpoSelectOption_2_0_0"
							If xTenpoCount1 <> 0 Then
								'FC企業が複数企業の場合のみ作成
								If xFcKigyoCnt > 1 Or (xFcKigyoCnt = 1 And xTenpoCount4 <> 0) Then
									xDispFlg = True
								End If
							End If
						Case Else
							xDispFlg = True
					End Select
					
					If xDispFlg = True Then
						xintOptionIdx = xintOptionIdx + 1
						Redim Preserve xarrOptionTbl(4, xintOptionIdx)
						xarrOptionTbl(0, xintOptionIdx) = xarrSubOptionTbl(0, xIdx)
						xarrOptionTbl(1, xintOptionIdx) = xarrSubOptionTbl(1, xIdx)
						xarrOptionTbl(2, xintOptionIdx) = xarrSubOptionTbl(2, xIdx)
						xarrOptionTbl(3, xintOptionIdx) = xarrSubOptionTbl(3, xIdx)
						xarrOptionTbl(4, xintOptionIdx) = xarrSubOptionTbl(4, xIdx)
					End If
				Next
			End If
			
			'店舗明細行の作成
			xTenpokeiKbn = 0
			For xIdx = 0 To xTenpoCount0 - 1
				xintOptionIdx = xintOptionIdx + 1
				Redim Preserve xarrOptionTbl(4, xintOptionIdx)
				xarrOptionTbl(0, xintOptionIdx) = xTempTbl(3, xIdx)
				xarrOptionTbl(1, xintOptionIdx) = xTempTbl(2, xIdx)
				'初期選択値の場合はselectedフラグを立てる
				If (xstrTenpoInitKbn = CStr(xTenpokeiKbn)) And (xstrInitSelected = CStr(xTempTbl(3, xIdx))) Then
					xarrOptionTbl(2, xintOptionIdx) = "1"
					xSelectedFlag = True
				Else
					xarrOptionTbl(2, xintOptionIdx) = "0"
				End If
				xarrOptionTbl(3, xintOptionIdx) = "idTenpoSelectOption_" & xTenpokeiKbn & "_" & xTempTbl(3, xIdx)
				xarrOptionTbl(4, xintOptionIdx) = "nameTenpoSelectOption_" & xTenpokeiKbn & "_" & xTempTbl(0, xIdx) & "_" & xTempTbl(1, xIdx)
			Next
		End If
	Else
		If CInt(xTempCnt) >= 2 Then
			'選択無し行を作成
			xintOptionIdx = xintOptionIdx + 1
			Redim xarrOptionTbl(4, xintOptionIdx)
			xarrOptionTbl(0, xintOptionIdx) = "0"
			xarrOptionTbl(1, xintOptionIdx) = xTempTbl(2, 0) & "　他" & CInt(xTempCnt)-1 & "店舗"
			xarrOptionTbl(2, xintOptionIdx) = "0"
			xarrOptionTbl(3, xintOptionIdx) = "idTenpoSelectOption_0"
			xarrOptionTbl(4, xintOptionIdx) = "nameTenpoSelectOption_0_0"
		End If
		'DB取得項目が存在する場合配列に追加
		If CInt(xTempCnt) > 0 Then
			For xIdx = 0 To UBound(xTempTbl, 2)
				xintOptionIdx = xintOptionIdx + 1
				Redim Preserve xarrOptionTbl(4, xintOptionIdx)
				xarrOptionTbl(0, xintOptionIdx) = xTempTbl(3, xIdx)
				xarrOptionTbl(1, xintOptionIdx) = xTempTbl(2, xIdx)
				'初期選択値の場合はselectedフラグを立てる
				If (InStr(xstrInitSelected, ",") = 0) And (xstrInitSelected = CStr(xTempTbl(3, xIdx))) Then
					xarrOptionTbl(2, xintOptionIdx) = "1"
					xSelectedFlag = True
				Else
					xarrOptionTbl(2, xintOptionIdx) = "0"
				End If
				xarrOptionTbl(3, xintOptionIdx) = "idTenpoSelectOption_" & xTempTbl(3, xIdx)
				xarrOptionTbl(4, xintOptionIdx) = "nameTenpoSelectOption_" & xTempTbl(0, xIdx) & "_" & xTempTbl(1, xIdx)
			Next
		End If
	End If
	
	'初期選択設定がなかった場合最初の行を初期選択
	If xSelectedFlag = False Then
		xarrOptionTbl(2, 0) = "1"
	End If
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If xintOptionIdx <> -1 Then
		For xIdx = 0 To UBound(xarrOptionTbl, 2)
%>
<option id="<%= xarrOptionTbl(3, xIdx)%>" name="<%= xarrOptionTbl(4, xIdx)%>" value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%></option>
<%
		Next
	End If
%>
