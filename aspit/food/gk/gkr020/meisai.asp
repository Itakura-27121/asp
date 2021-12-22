<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Buffer = TRUE%>
<%
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2001/02/14 Ver 001 版数を001とする  by 田中
'*              : 2006/06/20 Ver 6.6.20 優先出力コード、表示順の追加、
'*              :                       処理単位でのステータスアップ追加、
'*              :                       WZ_操作監視履歴への出力追加 by T.Yoshimura
'*              : 2007/03/27 Rev7.3.27 合計行表示対応, ActiveReport2化 by 安倍
'*              : 2010/03/30 Ver 003 SVF化、ストアドからASPに処理を移植 by 鈴木
'*              : 2012/01/20 Rev 12.01.20 支払区分による支払予定日調整機能追加 by 酒匂
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
	
	'■ 変数宣言
	Dim apintErrCd			'エラーコード
	Dim apstrSysDate		'システム日付
	'検索条件引継値
	Dim apstrReqKigyoCd		'企業CD
	Dim apstrReqYoteiFrom	'支払予定日From
	Dim apstrReqYoteiTo		'支払予定日To
	Dim apintReqDisp		'優先出力コード
	Dim apintReqSort		'表示順
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<script Language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgNyuryoku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
	parent.fraCommand.imgNyuryoku.src="../images/nyuryoku.gif";
}
-->
</script>
</head>

<%
	'主処理
	Call asMain
%>

<%	
Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'******* 進捗バー初期化 *******
	apcntStatus=20
	Call csSetPGSTATUS_H()
	
	'ｼｽﾃﾑ値取得
	apstrSysDate      = cfSetDatetime()
	'引継値取得
	apstrReqKigyoCd   = Request("hidKigyoCd")
	apstrReqYoteiFrom = Trim(CStr(Request("selFrom_Y"))) & "/" & Trim(CStr(Request("selFrom_M"))) & "/" & Trim(CStr(Request("selFrom_D")))
	apstrReqYoteiTo   = Trim(CStr(Request("selTo_Y"))) & "/" & Trim(CStr(Request("selTo_M"))) & "/" & Trim(CStr(Request("selTo_D")))
	apintReqDisp      = CInt(Trim(CStr(Request("hidDisp"))))
	apintReqSort      = CInt(Trim(CStr(Request("hidSort"))))
	
	'******* 進捗バー + 2 *******
	Call csSetPGSTATUS_Bar(2)
	
	'DB接続
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):DB接続ｴﾗｰ(" & err.Description & ")", "Error", "gkr020")
		apintErrCd = 99
		Call asErrorHTML()
		Exit Sub
	End If
	
	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End if
	
	'******* 進捗バー + 2 *******
	'Call csSetPGSTATUS_Bar(1)
	
	'ワークデータ登録
	If Not afInsertWorkData() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'******* 進捗バー + 2 *******
	Call csSetPGSTATUS_Bar(2)
	
	'レポート表示
	If Not afOpenRpt() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase

End Sub
%>

<%
Function afInsertWorkData()
'************************************************************************
'*  関数名      : Function afInsertWorkData()
'*  版数        : 001
'*  機能概要    : ワークデータ作成
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2010/03/30 Ver 001 新規作成(ストアドから処理を移植) by 鈴木
'*              : 2012/01/20 Rev 12.01.20 支払区分による支払予定日調整機能追加 by 酒匂
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xarrKSDataTbl()		'M_企業仕入先データ保持配列
	Dim xintKSDataCnt		'M_企業仕入先データ件数
	Dim xarrSyukusaiDataTbl()	'M_祝祭日データ保持配列
	Dim xintSyukusaiDataCnt		'M_祝祭日データ件数
	Dim xIdxSyukusai			'M_祝祭日用ﾙｰﾌﾟｶｳﾝﾀ
	Dim xarrTempDataTbl()	'一時データ保持配列
	Dim xintTempDataCnt		'一時データ件数
	Dim xcurZandaka_Zen		'前回残高金額
	Dim xcurZandaka			'残高金額
	Dim xblnGetZandakaFlg	'前回残高取得フラグ(初回処理時のみ取得する)
	Dim xblnDispKigyoInfo	'企業情報表示フラグ
	Dim xstrDispKigyoNm		'表示企業名称
	'M_企業仕入先別データ
	Dim xstrKSShiireCd		'仕入先CD
	Dim xstrKSShiireNm		'仕入先略称
	Dim xintKSShimeDay		'締日
	Dim xintKSPaySite		'支払サイト
	Dim xstrKSPayDate		'支払日
	Dim xstrKSPayCd			'支払先CD
	Dim xstrKSPayKubun		'支払区分（1:土日祝祭日前 2:土日祝祭日明け 0:土日祝祭日考慮しない）
	'支払予定日ループ用データ
	Dim xstrPayYoteiDate	'支払予定日
	Dim xstrKasanDate		'加算処理日付
	Dim xstrShiireDateFrom	'仕入期間From
	Dim xstrShimeDate		'締日	
	'その他データ
	Dim xstrKaikakeShimeDate	'買掛締年月日
	Dim xcurKaikakeZan		'当月買掛残高
	Dim xcurShiireMoney		'仕入金額
	Dim xcurSyouhiTax		'消費税金額
	Dim xcurPayMoney		'支払金額
	Dim xintAddDay          '支払日調整用（1or-1)
	Dim xHeijituFlg			'平日判定用
	
On Error Resume Next
	
	afInsertWorkData = False
	
	'M_企業仕入先のデータを取得
	xSql = ""
	xSql = xSql & "SELECT M_企業仕入先.仕入先CD"
	xSql = xSql & "     , M_企業仕入先.仕入先略称"
	xSql = xSql & "     , M_企業仕入先.締日"
	xSql = xSql & "     , M_企業仕入先.支払サイト"
	xSql = xSql & "     , M_企業仕入先.支払日"
	xSql = xSql & "     , IsNull(M_企業仕入先.自社仕入先CD, ' ')"
	xSql = xSql & "     , 支払区分"
	xSql = xSql & "  FROM M_企業仕入先"
	xSql = xSql & " WHERE M_企業仕入先.企業CD = " & apstrReqKigyoCd
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業仕入先.仕入先CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintKSDataCnt, xarrKSDataTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr020")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 1
			Exit Function
	End Select
	
	'企業表示名称を取得
	xSql = ""
	xSql = xSql & "SELECT IsNull(M_帳票表示設定.表示ﾌﾗｸﾞL, 1)"
	xSql = xSql & "     , CASE WHEN IsNull(M_帳票表示設定.表示名称区分L, 1) = 0"
	xSql = xSql & "            THEN M_企業.企業名称"
	xSql = xSql & "            ELSE M_企業.企業略称"
	xSql = xSql & "        END "
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT M_帳票表示設定.*"
	xSql = xSql & "          FROM M_帳票表示設定 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_帳票表示設定 WK_TBL WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_帳票表示設定.企業CD = WK_TBL.企業CD"
	xSql = xSql & "                   AND (   WK_TBL.店舗CD = " & Session("wk_BrcCd")
	xSql = xSql & "                        OR WK_TBL.店舗CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_帳票表示設定.店舗CD = MAX(WK_TBL.店舗CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_帳票表示設定"
	xSql = xSql & "    ON M_企業.企業CD = M_帳票表示設定.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & apstrReqKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr020")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 3
			Exit Function
		Case SQL_SUCCESS
			xblnDispKigyoInfo = CInt(Trim(CStr(xarrTempDataTbl(0, 0)))) = 1
			xstrDispKigyoNm   = Trim(CStr(xarrTempDataTbl(1, 0)))
	End Select
	
	
	'M_祝祭日のデータを取得（ずれこむ可能性があるため前後1ヶ月も取得）
	xSql = ""
	xSql = xSql & "SELECT 年月日 FROM M_祝祭日 "
	xSql = xSql & " WHERE 年月日 between '" & Format(DateAdd("m", -1, apstrReqYoteiFrom), "yyyy/mm/dd") & "'"
	xSql = xSql & "                  and '" & Format(DateAdd("m",  1, apstrReqYoteiTO),   "yyyy/mm/dd") & "'"
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintSyukusaiDataCnt, xarrSyukusaiDataTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afInsertWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr020")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
	End Select	
	
	
	'▼▼▼▼▼▼ M_企業仕入先データ毎ループ - ここから ▼▼▼▼▼▼
	For xIdx = 0 To xintKSDataCnt - 1
	
		'******* 進捗バー + 2 *******
		Call csSetPGSTATUS_Bar(1)
		
		'M_企業仕入先別変数にデータセット
		xstrKSShiireCd   = Trim(CStr(xarrKSDataTbl(0, xIdx)))
		xstrKSShiireNm   = Trim(CStr(xarrKSDataTbl(1, xIdx)))
		xintKSShimeDay      = CInt(Trim(CStr(xarrKSDataTbl(2, xIdx))))
		xintKSPaySite   = CInt(Trim(CStr(xarrKSDataTbl(3, xIdx))))
		xstrKSPayDate   = CInt(Trim(CStr(xarrKSDataTbl(4, xIdx))))
		xstrKSPayCd = Trim(CStr(xarrKSDataTbl(5, xIdx)))
		If (apintReqDisp <> 2) Or (xstrKSPayCd = "") Then
			xstrKSPayCd = xstrKSShiireCd
		End If
		xstrKSPayKubun =  CInt(Trim(CStr(xarrKSDataTbl(6, xIdx))))
		
		'変数を初期化
		xblnGetZandakaFlg = True
		xcurZandaka_Zen = 0
		
		
		'加算処理日付を設定
		Select Case xstrKSPayKubun
		Case 0,1	'0:土日祝祭日考慮しない 1:土日祝祭日前
			xstrKasanDate = apstrReqYoteiFrom
		Case 2		'2:土日祝祭日明け（ずれこむ可能性があるため1ヶ月前から調査）
			xstrKasanDate = Format(DateAdd("m", -1, apstrReqYoteiFrom), "yyyy/mm/dd")
		End Select
		
		
		'支払予定日を設定
		If xstrKSPayDate = 99 Then
			'月末の場合
			xstrPayYoteiDate = Format(DateAdd("d", -1, DateAdd("m", 1, Left(xstrKasanDate, 8) & "01")), "yyyy/mm/dd")
		Else
			'月末以外の場合
			xstrPayYoteiDate = Left(xstrKasanDate, 8) & Right("00" + cstr(xstrKSPayDate), 2)
		End If

		'支払区分により支払予定日調整
		Select Case xstrKSPayKubun
		Case 0		'土日祝祭日考慮しない
			xintAddDay = 0
		Case 1		'土日祝祭日前
			xintAddDay = -1
		Case 2		'土日祝祭日明け
			xintAddDay = 1
		End Select
		
		If xintAddDay <> 0 then

			'平日になるまで日付を調整
			xHeijituFlg = false
			Do while xHeijituFlg = false 
				
				xHeijituFlg = True
			
				'曜日判定
				Select Case Weekday(xstrPayYoteiDate)
				Case 1,7  '土日→日付をずらす
					xstrPayYoteiDate	= Format(DateAdd("d", xintAddDay, xstrPayYoteiDate), "yyyy/mm/dd")
					xHeijituFlg = false 
				Case Else 
					'祝祭日かどうか判定
					For xIdxSyukusai = 0 to xintSyukusaiDataCnt -1
						If xstrPayYoteiDate = xarrSyukusaiDataTbl(0,xIdxSyukusai) then
							'祝祭日→日付をずらす
							xstrPayYoteiDate	= Format(DateAdd("d", xintAddDay, xstrPayYoteiDate), "yyyy/mm/dd")
							xHeijituFlg = False
							Exit For
						End If
					Next				
				End Select
			Loop
		End if
		
				
		'▽▽▽▽▽▽▽ 支払予定日ループ - ここから ▽▽▽▽▽▽▽
		'算出した支払予定日 <= 支払予定日Toの間繰り返す
		Do While xstrPayYoteiDate <= apstrReqYoteiTo
			
			'算出した支払予定日 >= 支払予定日Fromの場合処理を実行
			If xstrPayYoteiDate >= apstrReqYoteiFrom Then
				
				'締日、仕入期間Fromを求める
				If xintKSShimeDay = 99 Then
					'月末の場合
					If xintKSPaySite = 0 Then
						'支払サイトが0の場合
						xstrShimeDate = Format(DateAdd("d", -1, DateAdd("m", 1, Left(xstrKasanDate, 8) & "01")), "yyyy/mm/dd")
					Else
						'支払サイトが0以外の場合
						xstrShimeDate = Format(DateAdd("m", -1 * xintKSPaySite, xstrKasanDate), "yyyy/mm/dd")
						xstrShimeDate = Format(DateAdd("d", -1, DateAdd("m", 1, Left(xstrShimeDate, 8) & "01")), "yyyy/mm/dd")
					End If
		
					'仕入期間From(前月の締日の次の日)
					xstrShiireDateFrom = Left(xstrShimeDate, 8) & "01"

				Else
					'月末以外の場合
					xstrShimeDate = Format(DateAdd("m", -1 * xintKSPaySite, xstrKasanDate), "yyyy/mm/dd")
					xstrShimeDate = Left(xstrShimeDate, 8) & Right("00" & cstr(xintKSShimeDay), 2)

					'仕入期間From(前月の締日の次の日)
					xstrShiireDateFrom = Format(DateAdd("d", 1, DateAdd("m", -1 , xstrShimeDate)), "yyyy/mm/dd")
					
				End If
				
				'S_買掛締Fから前回残高金額を取得
				If xblnGetZandakaFlg Then
					
					'S_買掛締Fデータを取得
					xSql = ""
					xSql = xSql & "SELECT IsNull(買掛締年月日, ' ')"
					xSql = xSql & "     , IsNull(前月買掛残高, 0)"
					xSql = xSql & "  FROM S_買掛締F"
					xSql = xSql & " WHERE 企業CD       =  " & apstrReqKigyoCd
					xSql = xSql & "   AND 仕入先CD     =  " & xstrKSShiireCd
					If afIsEndOfMonth(xstrShimeDate) Then
						xSql = xSql & "   AND 買掛締年月日 = '" & Left(xstrShimeDate, 8) & "99'"
					Else
						xSql = xSql & "   AND 買掛締年月日 = '" & xstrShimeDate & "'"
					End If
					'SQL実行
					Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)	
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afInsertWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr020")
							apintErrCd = 99
							Exit Function
						Case SQL_DATA_NONE,SQL_DATA_DEL
							xstrKaikakeShimeDate = ""
							xcurZandaka_Zen = 0
						Case SQL_SUCCESS
							xstrKaikakeShimeDate = Trim(CStr(xarrTempDataTbl(0, 0)))
							xcurZandaka_Zen = CCur(Trim(CStr(xarrTempDataTbl(1, 0))))
					End Select
					
					'前月買掛残高が存在しない(締日に締情報がない)場合、再度S_買掛締Fからデータ取得
					If xcurZandaka_Zen = 0 Then
						
						'S_買掛締Fデータを取得(買掛締年月日が締日に直近、但し締日を含まない)
						xSql = ""
						xSql = xSql & "SELECT IsNull(S_買掛締F.買掛締年月日, ' ')"
						xSql = xSql & "     , IsNull(S_買掛締F.当月買掛残高, 0)"
						xSql = xSql & "  FROM S_買掛締F"
						xSql = xSql & "     , (SELECT MAX(企業CD) AS 企業CD"
						xSql = xSql & "             , MAX(仕入先CD) AS 仕入先CD"
						xSql = xSql & "             , MAX(買掛締年月日) AS 買掛締年月日"
						xSql = xSql & "          FROM (SELECT 企業CD"
						xSql = xSql & "                     , 仕入先CD"
						xSql = xSql & "                     , 買掛締年月日"
						xSql = xSql & "                  FROM S_買掛締F"
						xSql = xSql & "                 WHERE 企業CD       =  " & apstrReqKigyoCd
						xSql = xSql & "                   AND 仕入先CD     =  " & xstrKSShiireCd
						If afIsEndOfMonth(xstrShimeDate) Then
							xSql = xSql & "                   AND 買掛締年月日 < '" & Left(xstrShimeDate, 8) & "99'"
						Else
							xSql = xSql & "                   AND 買掛締年月日 < '" & xstrShimeDate & "'"
						End If
						xSql = xSql & "               ) AS 買掛締"
						xSql = xSql & "       ) AS 買掛締F"
						xSql = xSql & " WHERE S_買掛締F.企業CD       = 買掛締F.企業CD"
						xSql = xSql & "   AND S_買掛締F.仕入先CD     = 買掛締F.仕入先CD"
						xSql = xSql & "   AND S_買掛締F.買掛締年月日 = 買掛締F.買掛締年月日"
						'SQL実行
						Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)	
							Case SQL_NG
								Call csOutputLogTxt(err.number, "afInsertWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr020")
								apintErrCd = 99
								Exit Function
							Case SQL_DATA_NONE,SQL_DATA_DEL
								xstrKaikakeShimeDate = ""
								xcurKaikakeZan       = 0
							Case SQL_SUCCESS
								xstrKaikakeShimeDate = Trim(CStr(xarrTempDataTbl(0, 0)))
								xcurKaikakeZan       = CCur(Trim(CStr(xarrTempDataTbl(1, 0))))
								If xstrKaikakeShimeDate <> "" Then
									If Right(xstrKaikakeShimeDate, 2) = "99" Then
										'末日を設定
										xstrKaikakeShimeDate = Format(DateAdd("d", -1 , DateAdd("m", 1, Left(xstrKaikakeShimeDate, 8) & "01")), "yyyy/mm/dd")
									End If
								End If
						End Select
						
						'S_仕入伝票HFのデータを集計
						xSql = ""
						xSql = xSql & "SELECT SUM(CASE 伝票区分 WHEN 1 THEN -伝票合計金額 ELSE 伝票合計金額 END)"
						xSql = xSql & "     , SUM(CASE 伝票区分 WHEN 1 THEN -伝票外税消費税金額 ELSE 伝票外税消費税金額 END)" 
						xSql = xSql & "  FROM S_仕入伝票HF"
						xSql = xSql & " WHERE 企業CD     =  " & apstrReqKigyoCd
						xSql = xSql & "   AND 仕入先CD   =  " & xstrKSShiireCd
						xSql = xSql & "   AND 支払区分   = 0"
						If xstrKaikakeShimeDate <> "" Then
							xSql = xSql & "   AND 精算仕入日 > '" & xstrKaikakeShimeDate & "'"
						End If
						xSql = xSql & "   AND 精算仕入日 < '" & xstrShiireDateFrom & "'"
						xSql = xSql & " GROUP BY"
						xSql = xSql & "       企業CD, 仕入先CD"
						'SQL実行
						Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)	
							Case SQL_NG
								Call csOutputLogTxt(err.number, "afInsertWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr020")
								apintErrCd = 99
								Exit Function
							Case SQL_DATA_NONE,SQL_DATA_DEL
								xcurShiireMoney    = 0
								xcurSyouhiTax = 0
							Case SQL_SUCCESS
								xcurShiireMoney    = CCur(Trim(CStr(xarrTempDataTbl(0, 0))))
								xcurSyouhiTax = CCur(Trim(CStr(xarrTempDataTbl(1, 0))))
						End Select
						
						'K_支払伝票HFのデータを集計
						xSql = ""
						xSql = xSql & "SELECT SUM(伝票合計金額)" 
						xSql = xSql & "  FROM K_支払伝票HF"
						xSql = xSql & " WHERE 企業CD   =  " & apstrReqKigyoCd
						xSql = xSql & "   AND 仕入先CD =  " & xstrKSShiireCd
						If xstrKaikakeShimeDate <> "" Then
							xSql = xSql & "   AND 支払日   > '" & xstrKaikakeShimeDate & "'"
						End If
						xSql = xSql & "   AND 支払日   < '" & xstrShiireDateFrom & "'"
						xSql = xSql & " GROUP BY"
						xSql = xSql & "       企業CD, 仕入先CD"
						'SQL実行
						Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)	
							Case SQL_NG
								Call csOutputLogTxt(err.number, "afInsertWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr020")
								apintErrCd = 99
								Exit Function
							Case SQL_DATA_NONE,SQL_DATA_DEL
								xcurPayMoney = 0
							Case SQL_SUCCESS
								xcurPayMoney = CCur(Trim(CStr(xarrTempDataTbl(0, 0))))
						End Select
						
						'前回残高金額を算出する
						xcurZandaka_Zen = xcurKaikakeZan + xcurShiireMoney + xcurSyouhiTax - xcurPayMoney

					End If	'(xcurZandaka_Zen = 0) - 【End】
					
				End If	'(xblnGetZandakaFlg) - 【End】
				
				'仕入期間内のS_仕入伝票HFのデータを集計
				xSql = ""
				xSql = xSql & "SELECT SUM(CASE 伝票区分 WHEN 1 THEN -伝票合計金額 ELSE 伝票合計金額 END)"
				xSql = xSql & "     , SUM(CASE 伝票区分 WHEN 1 THEN -伝票外税消費税金額 ELSE 伝票外税消費税金額 END)" 
				xSql = xSql & "  FROM S_仕入伝票HF"
				xSql = xSql & " WHERE 企業CD     =  " & apstrReqKigyoCd
				xSql = xSql & "   AND 仕入先CD   =  " & xstrKSShiireCd
				xSql = xSql & "   AND 支払区分   = 0"
				xSql = xSql & "   AND 精算仕入日 >= '" & xstrShiireDateFrom & "'"
				xSql = xSql & "   AND 精算仕入日 <= '" & xstrShimeDate & "'"
				xSql = xSql & " GROUP BY"
				xSql = xSql & "       企業CD, 仕入先CD"
				'SQL実行
				Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)	
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afInsertWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr020")
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE,SQL_DATA_DEL
						xcurShiireMoney    = 0
						xcurSyouhiTax = 0
					Case SQL_SUCCESS
						xcurShiireMoney    = CCur(Trim(CStr(xarrTempDataTbl(0, 0))))
						xcurSyouhiTax = CCur(Trim(CStr(xarrTempDataTbl(1, 0))))
				End Select
				
				'仕入期間内のK_支払伝票HFのデータを集計
				xSql = ""
				xSql = xSql & "SELECT SUM(伝票合計金額)" 
				xSql = xSql & "  FROM K_支払伝票HF"
				xSql = xSql & " WHERE 企業CD   =   " & apstrReqKigyoCd
				xSql = xSql & "   AND 仕入先CD =   " & xstrKSShiireCd
				xSql = xSql & "   AND 支払日   >= '" & xstrShiireDateFrom & "'"
				xSql = xSql & "   AND 支払日   <= '" & xstrShimeDate & "'"
				xSql = xSql & " GROUP BY"
				xSql = xSql & "       企業CD, 仕入先CD"
				'SQL実行
				Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)	
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afInsertWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr020")
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE,SQL_DATA_DEL
						xcurPayMoney = 0
					Case SQL_SUCCESS
						xcurPayMoney = CCur(Trim(CStr(xarrTempDataTbl(0, 0))))
				End Select
				
				'残高金額を算出
				xcurZandaka = xcurZandaka_Zen + xcurShiireMoney + xcurSyouhiTax - xcurPayMoney
				
				'SVK_支払予定照会にデータ追加
				xSql = ""
				xSql = xSql & "INSERT INTO SVK_支払予定照会"
				xSql = xSql & "     ( SESSIONID"
				xSql = xSql & "     , 作成日時"
				xSql = xSql & "     , 企業CDL"
				xSql = xSql & "     , 企業名称L"
				xSql = xSql & "     , 支払予定日FROMTO"
				xSql = xSql & "     , 支払予定日"
				xSql = xSql & "     , 支払先CD"
				xSql = xSql & "     , 支払先名"
				xSql = xSql & "     , 締日"
				xSql = xSql & "     , 支払方法"
				xSql = xSql & "     , 仕入期間"
				xSql = xSql & "     , 前期残高"
				xSql = xSql & "     , 仕入金額"
				xSql = xSql & "     , 消費税金額"
				xSql = xSql & "     , 支払金額"
				xSql = xSql & "     , 残高金額"
				xSql = xSql & "     , 仕入先CD"
				xSql = xSql & "     ) "
				xSql = xSql & "SELECT '" & Session.SessionID & "'"
				xSql = xSql & "     , '" & apstrSysDate & "'"
				If xblnDispKigyoInfo Then
					xSql = xSql & "     , M_企業仕入先.企業CD"
					xSql = xSql & "     , '" & xstrDispKigyoNm & "'"
				Else
					xSql = xSql & "     , 0"
					xSql = xSql & "     , ''"
				End If
				xSql = xSql & "     , '" & Left(apstrReqYoteiFrom, 4) & "年" & Mid(apstrReqYoteiFrom, 6, 2) & "月" & Right(apstrReqYoteiFrom, 2) & "日～" & Left(apstrReqYoteiTo, 4) & "年" & Mid(apstrReqYoteiTo, 6, 2) & "月" & Right(apstrReqYoteiTo, 2) & "日'"
				xSql = xSql & "     , '" & xstrPayYoteiDate & "'"
				xSql = xSql & "     , '" & xstrKSPayCd & "'"
				xSql = xSql & "     , '" & xstrKSShiireNm & "'"
				xSql = xSql & "     , '" & xstrShimeDate & "'"
				xSql = xSql & "     , CASE M_企業仕入先.支払方法"
				xSql = xSql & "            WHEN 0 THEN '振込'"
				xSql = xSql & "            WHEN 1 THEN '現金'"
				xSql = xSql & "            WHEN 2 THEN '小切手'"
				xSql = xSql & "            WHEN 3 THEN '手形'"
				xSql = xSql & "            WHEN 4 THEN '相殺'"
				xSql = xSql & "        END "
				xSql = xSql & "     , '" & xstrShiireDateFrom & "'"
				xSql = xSql & "     ,  " & xcurZandaka_Zen
				xSql = xSql & "     ,  " & xcurShiireMoney
				xSql = xSql & "     ,  " & xcurSyouhiTax
				xSql = xSql & "     ,  " & xcurPayMoney
				xSql = xSql & "     ,  " & xcurZandaka
				xSql = xSql & "     ,  " & xstrKSShiireCd
				xSql = xSql & "  FROM M_企業仕入先"
				xSql = xSql & " WHERE M_企業仕入先.企業CD   = " & apstrReqKigyoCd
				xSql = xSql & "   AND M_企業仕入先.仕入先CD = " & xstrKSShiireCd
				'SQL実行
				objConn.execute xSql
				If err <> 0 Then
					Call csOutputLogTxt(err.number, "afInsertWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkr020")
					apintErrCd = 99
					Exit Function
				End If

				'前回残高取得フラグを下ろす
				xblnGetZandakaFlg = False
				xcurZandaka_Zen = xcurZandaka
				
			End If	'(支払予定日 >= 支払予定日From) - 【End】
			
			
			'加算処理日付を１ヶ月進める
			If afIsEndOfMonth(xstrKasanDate) Then
				xstrKasanDate = Format(DateAdd("d", -1, DateAdd("m", 2, Left(xstrKasanDate, 8) & "01")), "yyyy/mm/dd")
			Else
				xstrKasanDate = Format(DateAdd("m", 1, xstrKasanDate), "yyyy/mm/dd")
			End If			
			
			'支払予定日を設定
			If xstrKSPayDate = 99 Then
				'月末の場合
				xstrPayYoteiDate = Format(DateAdd("d", -1, DateAdd("m", 1, Left(xstrKasanDate, 8) & "01")), "yyyy/mm/dd")
			Else
				'月末以外の場合
				xstrPayYoteiDate = Left(xstrKasanDate, 8) & Right("00" + cstr(xstrKSPayDate), 2)
			End If			
			
			'支払区分により支払予定日調整
			Select Case xstrKSPayKubun
			Case 0		'土日祝祭日考慮しない
				xintAddDay = 0
			Case 1		'土日祝祭日前
				xintAddDay = -1
			Case 2		'土日祝祭日明け
				xintAddDay = 1
			End Select
		
			If xintAddDay <> 0 then

				'平日になるまで日付を調整
				xHeijituFlg = false
				Do while xHeijituFlg = false 
					
					xHeijituFlg = True
				
					'曜日判定
					Select Case Weekday(xstrPayYoteiDate)
					Case 1,7  '土日→日付をずらす
						xstrPayYoteiDate	= Format(DateAdd("d", xintAddDay, xstrPayYoteiDate), "yyyy/mm/dd")
						xHeijituFlg = false 
					Case Else 
						'祝祭日かどうか判定
						For xIdxSyukusai = 0 to xintSyukusaiDataCnt -1
							If xstrPayYoteiDate = xarrSyukusaiDataTbl(0,xIdxSyukusai) then
								'祝祭日→日付をずらす
								xstrPayYoteiDate	= Format(DateAdd("d", xintAddDay, xstrPayYoteiDate), "yyyy/mm/dd")
								xHeijituFlg = False
								Exit For
							End If
						Next				
					End Select
				Loop
			End if			
						
		Loop
		'△△△△△△△ 支払予定日ループ - ここまで △△△△△△△
		
	Next
	'▲▲▲▲▲▲▲ M_企業仕入先データ毎ループ - ここまで ▲▲▲▲▲▲▲
	
	'正常終了
	afInsertWorkData = True
End Function
%>

<%
Function afIsEndOfMonth(vstrDate)
'************************************************************************
'*  関数名      : Function afIsEndOfMonth()
'*  版数        : 001
'*  機能概要    : 指定日付が月末の日付かどうか判断
'*  引数        : vstrDate:日付(yyyy/mm/dd)
'*  戻り値      : True:月末 False:月末ではない
'*  備考        :
'*  更新履歴    : 2010/03/30 Ver 001 新規作成(ストアドから処理を移植) by 鈴木
'************************************************************************
	Dim xstrTemp
	
On Error Resume Next
	
	xstrTemp = Format(DateAdd("d", -1, DateAdd("m", 1, Left(vstrDate, 8) & "01")), "yyyy/mm/dd")
	
	afIsEndOfMonth = (xstrTemp = vstrDate)
	
	err.Clear
End Function
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名      : Function afOpenRpt()
'*  版数        : 003
'*  機能概要    : レポート表示
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2001/02/16 Ver 001 版数を001とする  by 田中
'*				: 2006/06/20 Ver 6.6.20 優先出力コード、表示順の追加、
'*				:						処理単位でのステータスアップ追加、
'*				:						WZ_操作監視履歴への出力追加 by T.Yoshimura
'*				: 2010/03/30 Ver 003 SVF化 by 鈴木
'************************************************************************
	Dim xSql
	Dim xobjSvf

On Error Resume Next
	
	afOpenRpt = False
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "  FROM SVK_支払予定照会"
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY "
	If apintReqSort = 2 Then
		xSql = xSql & " CASE IsNumeric(支払先CD) WHEN 1 THEN '0'+RIGHT('        '+支払先CD,8) ELSE '1'+支払先CD END"
		xSql = xSql & ",支払予定日"
	Else
		xSql = xSql & " 支払予定日"
		xSql = xSql & ",CASE IsNumeric(支払先CD) WHEN 1 THEN '0'+RIGHT('        '+支払先CD,8) ELSE '1'+支払先CD END"
	End If
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afOpenRpt(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gkr020")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 2
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gkr020.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'******* 進捗バー終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenRpt = True
End Function
%>	

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/03/01 Ver 001 版数を001とする  by 田中
'*              : 2006/06/20 Ver 6.6.20 優先出力コード、表示順の追加、
'*                                      処理単位でのステータスアップ追加、
'*                                      WZ_操作監視履歴への出力追加 by T.Yoshimura
'************************************************************************
	Dim xstrMsg
	
	'******* 進捗バー終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'エラー分別
	Select Case apintErrCd
		Case 1
			xstrMsg = "企業仕入先マスタに必要なデータがありませんでした"
		Case 2
			xstrMsg = "検索データはありませんでした"
		Case 3
			xstrMsg = "企業マスタに必要なデータがありませんでした"
		Case 99
			xstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
	
%>
<body onload="ajPrevOn();">
<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><% = xstrMsg %><strong></font>
		</td>
	</tr>
	</table>
</center>
</body>
</html>
<!-- Err.Number:<%= Err.Number%> Err.Description:<%= Err.Description%> -->
<%
End Sub
%>
